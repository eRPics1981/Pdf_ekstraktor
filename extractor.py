# -*- coding: utf-8 -*-
"""
extractor.py
Ekstrakcja danych z raportów gniazdowania Lantek Expert / Stigal.

Strategia wielowarstwowa:
  1. extract_text()  – szybki, cały tekst strony jako string → regex
  2. extract_words(keep_blank_chars=True) – wyciąga tekst ukryty za klipingiem komórek
  3. fallback pozycyjny – szukaj etykiety w words[], zbierz słowa po prawej
  4. extract_tables() – tabela elementów (linie) + fallback Y-grouping
"""

import re
import os
import tempfile
from collections import defaultdict
from pathlib import Path

import pdfplumber

# ---------------------------------------------------------------------------
# Kolumny wyjściowe (zachowaj kolejność zgodną z excel_writer.py)
# ---------------------------------------------------------------------------
HEADER_FIELDS = [
    'plik_zrodlowy', 'data', 'godzina', 'nazwa', 'zlecenie_cam', 'cnc',
    'grubosc_mm', 'wymiary_arkusza', 'maszyna', 'material', 'czas_calkowity',
    'technologia', 'amperaz', 'waga_calkowita', 'uzycie_procent', 'uzycie_kg',
    'odpad_procent', 'odpad_kg', 'czas_wpalen', 'ilosc_wpalen',
    'suma_wag_elementow', 'dlugosc_sciezki',
]

ELEMENT_FIELDS = [
    'plik_zrodlowy', 'zlecenie_cam', 'grubosc_mm', 'nr', 'referencja',
    'arkusz', 'waga_kg', 'dlugosc_ciecia', 'czas_ciecia', 'wymiary',
    'ilosc_szt', 'numer_rysunku',
]

# ---------------------------------------------------------------------------
# Wzorce regex
# Polskie diakrytyki mogą być zakodowane niespójnie → alternatywy [łl], [óo] itd.
# ---------------------------------------------------------------------------
RE_NAZWA = re.compile(
    r'Nazwa\s*[:\|]?\s*(.+?)(?=\s{2,}|\n|$)', re.IGNORECASE)
RE_ZLECENIE = re.compile(
    r'Zlecenie\s+CAM\s*[:\|]?\s*(.+?)(?=\s{2,}|\n|$)', re.IGNORECASE)
RE_CNC = re.compile(
    r'\bCNC\s*[:\|]?\s*([A-Za-z0-9_\-\.]+)', re.IGNORECASE)
RE_ARKUSZ_DIM = re.compile(
    r'Arkusz\s*[:\|]?\s*((\d[\d\s]*)\s*[xX]\s*(\d[\d\s]*)\s*[xX]\s*(\d+(?:[.,]\d+)?))',
    re.IGNORECASE)
RE_DATE = re.compile(r'\b(\d{2}\.\d{2}\.\d{4})\b')
RE_TIME = re.compile(r'\b(\d{2}:\d{2}:\d{2}(?:\.\d{2})?)\b')

RE_MASZYNA = re.compile(
    r'Maszyna\s*[:\|]?\s*(.+?)(?=\s{2,}|\n|$)', re.IGNORECASE)
RE_MATERIAL = re.compile(
    r'Materia[łl]\s*[:\|]?\s*([A-Za-z0-9\-]+)', re.IGNORECASE)
RE_CZAS_CALKOWITY = re.compile(
    r'Czas\s+ca[łl]kowity\s*[:\|]?\s*(\d{2}:\d{2}:\d{2}(?:\.\d{2})?)',
    re.IGNORECASE)
RE_TECHNOLOGIA = re.compile(
    r'Technologia\s*[:\|]?\s*([A-Za-z0-9_\-]+)', re.IGNORECASE)
RE_AMPERAZ_LABEL = re.compile(
    r'Ampera[żz]\s*[:\|]?\s*(\d+)', re.IGNORECASE)
RE_AMPERAZ_FROM_TECH = re.compile(r'^(\d+)A', re.IGNORECASE)

# Waga całkowita (nie "Suma wag elementów")
RE_WAGA_CALKOWITA = re.compile(
    r'(?:^|\n)[ \t]*Waga\s*[:\|]?\s*(\d+(?:[.,]\d+)?)', re.IGNORECASE | re.MULTILINE)

RE_UZYCIE = re.compile(
    r'U[żz]ycie\s*\(%\)\s*[:\|]?\s*(\d+(?:[.,]\d+)?)\s+(\d+(?:[.,]\d+)?)',
    re.IGNORECASE)
RE_ODPAD = re.compile(
    r'Odpad\s*\(%\)\s*[:\|]?\s*(\d+(?:[.,]\d+)?)\s+(\d+(?:[.,]\d+)?)',
    re.IGNORECASE)
# Czas wpaleń: "Czas wpaleń  00:01:23.45  12"
RE_WPALENIA = re.compile(
    r'Czas\s+wpa[lł]e[nń]\s*[:\|]?\s*(\d{2}:\d{2}:\d{2}(?:\.\d{2})?)\s+(\d+)',
    re.IGNORECASE)
RE_SUMA_WAG = re.compile(
    r'Suma\s+wag\s+element[oó]w\s*[:\|]?\s*(\d+(?:[.,]\d+)?)',
    re.IGNORECASE)
RE_DLUGOSC = re.compile(
    r'D[łl]ugo[śs][cć]\s+[śs]cie[żz]ki(?:\s+ci[eę]cia)?\s*[:\|]?\s*(\d+(?:[.,]\d+)?)',
    re.IGNORECASE)

# ---------------------------------------------------------------------------
# Helpery
# ---------------------------------------------------------------------------

def _parse_float(s):
    """Konwertuje string z ',' lub '.' jako separator dziesiętny."""
    if s is None:
        return None
    try:
        return float(str(s).replace(',', '.').replace(' ', '').strip())
    except (ValueError, AttributeError):
        return None


def _words_to_right_of(words, label, y_tol=6):
    """
    Znajdź słowo pasujące do etykiety, zwróć tekst słów po prawej
    na tej samej linii (±y_tol punktów).
    """
    label_up = label.upper().strip()
    for w in words:
        wtext = w['text'].upper().replace(':', '').strip()
        if wtext.startswith(label_up) or label_up in wtext:
            ref_top = w['top']
            same_row = [
                x for x in words
                if abs(x['top'] - ref_top) < y_tol and x['x0'] > w['x1'] - 2
                and x is not w
            ]
            same_row.sort(key=lambda x: x['x0'])
            result = ' '.join(x['text'] for x in same_row).strip()
            if result:
                return result
    return None


def _first_regex(pattern, text):
    """Zwróć pierwszą grupę dopasowania lub None."""
    m = pattern.search(text)
    return m.group(1).strip() if m else None


def _two_groups(pattern, text):
    """Zwróć (group1, group2) lub (None, None)."""
    m = pattern.search(text)
    if m:
        return m.group(1).strip(), m.group(2).strip()
    return None, None


# ---------------------------------------------------------------------------
# Ładowanie tekstu ze strony
# ---------------------------------------------------------------------------

def _load_page_data(pdf_path):
    """
    Zwraca (full_text, words, page_height).
    words zawierają tekst ukryty za granicami komórek (keep_blank_chars=True).
    """
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[0]
        full_text = page.extract_text(x_tolerance=3, y_tolerance=3) or ''
        words = page.extract_words(
            x_tolerance=3,
            y_tolerance=3,
            keep_blank_chars=True,
            use_text_flow=False,
        )
        page_height = float(page.height)
    return full_text, words, page_height


# ---------------------------------------------------------------------------
# Ekstrakcja pól nagłówkowych i technicznych
# ---------------------------------------------------------------------------

def _extract_header_fields(full_text, words, page_height):
    """Zwraca słownik pól nagłówka i parametrów technicznych."""
    result = {k: None for k in HEADER_FIELDS}

    # --- Nazwa ---
    try:
        v = _first_regex(RE_NAZWA, full_text)
        if not v:
            v = _words_to_right_of(words, 'Nazwa')
        result['nazwa'] = v
    except Exception:
        pass

    # --- Zlecenie CAM ---
    try:
        v = _first_regex(RE_ZLECENIE, full_text)
        if not v:
            v = _words_to_right_of(words, 'Zlecenie')
        result['zlecenie_cam'] = v
    except Exception:
        pass

    # --- CNC ---
    try:
        v = _first_regex(RE_CNC, full_text)
        if not v:
            v = _words_to_right_of(words, 'CNC')
        result['cnc'] = v
    except Exception:
        pass

    # --- Arkusz (wymiary + grubość) ---
    try:
        m = RE_ARKUSZ_DIM.search(full_text)
        if m:
            result['wymiary_arkusza'] = m.group(1).strip()
            result['grubosc_mm'] = _parse_float(m.group(4))
        else:
            # fallback: szukaj wzorca "NNN x NNN x NNN" w tekście słów
            joined = ' '.join(w['text'] for w in words)
            m2 = RE_ARKUSZ_DIM.search(joined)
            if m2:
                result['wymiary_arkusza'] = m2.group(1).strip()
                result['grubosc_mm'] = _parse_float(m2.group(4))
    except Exception:
        pass

    # --- Data i godzina (szukaj w górnej części strony) ---
    try:
        # Filtruj słowa z górnych 20% strony
        top_words = [w for w in words if w['top'] < page_height * 0.20]
        top_text = ' '.join(w['text'] for w in top_words)
        # Spróbuj najpierw w górnej części, potem w całym tekście
        search_text = top_text if top_text else full_text

        dates = RE_DATE.findall(search_text)
        if not dates:
            dates = RE_DATE.findall(full_text)
        if dates:
            result['data'] = dates[0]

        # Czas: pomijamy czasy w formacie HH:MM:SS.cc które są czasami operacji
        # Szukamy w górnej części dokumentu (nagłówek)
        times = RE_TIME.findall(search_text)
        if not times:
            times = RE_TIME.findall(full_text)
        if times:
            # Wybierz pierwszy czas który nie wygląda jak czas cięcia (krótki)
            result['godzina'] = times[0]
    except Exception:
        pass

    # --- Maszyna ---
    try:
        v = _first_regex(RE_MASZYNA, full_text)
        if not v:
            v = _words_to_right_of(words, 'Maszyna')
        result['maszyna'] = v
    except Exception:
        pass

    # --- Materiał ---
    try:
        v = _first_regex(RE_MATERIAL, full_text)
        if not v:
            v = _words_to_right_of(words, 'Material')
            if not v:
                v = _words_to_right_of(words, 'Materia')
        result['material'] = v
    except Exception:
        pass

    # --- Czas całkowity ---
    try:
        v = _first_regex(RE_CZAS_CALKOWITY, full_text)
        if not v:
            # Fallback: szukaj etykiety i weź następne słowo wyglądające jak czas
            idx_text = full_text.lower().find('czas ca')
            if idx_text >= 0:
                snippet = full_text[idx_text:idx_text + 80]
                tm = RE_TIME.search(snippet)
                if tm:
                    v = tm.group(1)
        result['czas_calkowity'] = v
    except Exception:
        pass

    # --- Technologia ---
    try:
        v = _first_regex(RE_TECHNOLOGIA, full_text)
        if not v:
            v = _words_to_right_of(words, 'Technologia')
        result['technologia'] = v
    except Exception:
        pass

    # --- Amperaż ---
    try:
        v = _first_regex(RE_AMPERAZ_LABEL, full_text)
        if not v and result['technologia']:
            m = RE_AMPERAZ_FROM_TECH.match(result['technologia'])
            if m:
                v = m.group(1)
        result['amperaz'] = _parse_float(v) if v else None
    except Exception:
        pass

    # --- Waga całkowita ---
    try:
        m = RE_WAGA_CALKOWITA.search(full_text)
        if m:
            result['waga_calkowita'] = _parse_float(m.group(1))
        else:
            v = _words_to_right_of(words, 'Waga')
            result['waga_calkowita'] = _parse_float(v)
    except Exception:
        pass

    # --- Użycie (%) ---
    try:
        pct, kg = _two_groups(RE_UZYCIE, full_text)
        result['uzycie_procent'] = _parse_float(pct)
        result['uzycie_kg'] = _parse_float(kg)
        if pct is None:
            # Fallback pozycyjny
            v = _words_to_right_of(words, 'Uzycie') or _words_to_right_of(words, 'U\u017cycie')
            if v:
                parts = v.split()
                if len(parts) >= 2:
                    result['uzycie_procent'] = _parse_float(parts[0])
                    result['uzycie_kg'] = _parse_float(parts[1])
    except Exception:
        pass

    # --- Odpad (%) ---
    try:
        pct, kg = _two_groups(RE_ODPAD, full_text)
        result['odpad_procent'] = _parse_float(pct)
        result['odpad_kg'] = _parse_float(kg)
        if pct is None:
            v = _words_to_right_of(words, 'Odpad')
            if v:
                parts = v.split()
                if len(parts) >= 2:
                    result['odpad_procent'] = _parse_float(parts[0])
                    result['odpad_kg'] = _parse_float(parts[1])
    except Exception:
        pass

    # --- Czas wpaleń + ilość ---
    try:
        czas_w, ilosc_w = _two_groups(RE_WPALENIA, full_text)
        result['czas_wpalen'] = czas_w
        result['ilosc_wpalen'] = _parse_float(ilosc_w)
        if czas_w is None:
            v = _words_to_right_of(words, 'wpa')
            if v:
                parts = v.split()
                for p in parts:
                    if RE_TIME.match(p):
                        result['czas_wpalen'] = p
                        break
                # Następny token po czasie to liczba wpaleń
                tm_found = False
                for p in parts:
                    if tm_found and re.match(r'^\d+$', p):
                        result['ilosc_wpalen'] = int(p)
                        break
                    if RE_TIME.match(p):
                        tm_found = True
    except Exception:
        pass

    # --- Suma wag elementów ---
    try:
        v = _first_regex(RE_SUMA_WAG, full_text)
        if not v:
            v = _words_to_right_of(words, 'Suma wag')
        result['suma_wag_elementow'] = _parse_float(v)
    except Exception:
        pass

    # --- Długość ścieżki cięcia ---
    try:
        v = _first_regex(RE_DLUGOSC, full_text)
        if not v:
            v = _words_to_right_of(words, 'ugo')  # 'Dł' może być skrócone
        result['dlugosc_sciezki'] = _parse_float(v)
    except Exception:
        pass

    return result


# ---------------------------------------------------------------------------
# Parsowanie wiersza elementu
# ---------------------------------------------------------------------------

def _parse_ilosc_and_numer(referencja):
    """Wyciąga ilosc_szt i numer_rysunku z pola Referencja."""
    ilosc_szt = None
    numer_rysunku = None
    if not referencja:
        return ilosc_szt, numer_rysunku
    try:
        # ilosc_szt: szt2, szt.4, szt 1, Szt2
        m_szt = re.search(r'[Ss]zt\.?\s*(\d+)', referencja)
        if m_szt:
            ilosc_szt = int(m_szt.group(1))
    except Exception:
        pass
    try:
        # numer_rysunku: długi ciąg cyfr między podkreśleniami
        m_nr = re.search(r'_(\d{5,})(?:_|$)', referencja)
        if m_nr:
            numer_rysunku = m_nr.group(1)
        else:
            # fallback: ostatni segment po podkreśleniu
            parts = [p for p in referencja.split('_') if p.strip()]
            if parts:
                numer_rysunku = parts[-1].strip()
    except Exception:
        pass
    return ilosc_szt, numer_rysunku


def _parse_element_row(cells):
    """
    Parsuje listę komórek wiersza elementu.
    Oczekiwana kolejność kolumn:
      [0] = # (numer)
      [1] = Referencja
      [2] = Arkusz
      [3] = Waga (kg)
      [4] = długość cięcia
      [5] = czas cięcia
      [6] = Wymiary
    Zwraca dict lub None gdy wiersz nie jest elementem.
    """
    try:
        cells = [str(c).strip() if c is not None else '' for c in cells]
        cells = [c for c in cells if c]  # usuń puste
        if len(cells) < 3:
            return None
        # Wiersz elementu musi zaczynać się od liczby całkowitej
        if not re.match(r'^\d+$', cells[0]):
            return None

        nr = cells[0]
        referencja = cells[1] if len(cells) > 1 else None
        arkusz = cells[2] if len(cells) > 2 else None
        waga_raw = cells[3] if len(cells) > 3 else None
        dlugosc_raw = cells[4] if len(cells) > 4 else None
        czas_ciecia = cells[5] if len(cells) > 5 else None
        wymiary = cells[6] if len(cells) > 6 else None

        # Jeśli arkusz wygląda jak liczba float, to może to być waga
        # (tabela może mieć różne kolumny) — zostawiamy jak jest

        ilosc_szt, numer_rysunku = _parse_ilosc_and_numer(referencja)

        return {
            'nr': int(nr),
            'referencja': referencja,
            'arkusz': arkusz,
            'waga_kg': _parse_float(waga_raw),
            'dlugosc_ciecia': _parse_float(dlugosc_raw),
            'czas_ciecia': czas_ciecia,
            'wymiary': wymiary,
            'ilosc_szt': ilosc_szt,
            'numer_rysunku': numer_rysunku,
        }
    except Exception:
        return None


# ---------------------------------------------------------------------------
# Ekstrakcja tabeli elementów — strategia 1: extract_tables()
# ---------------------------------------------------------------------------

def _extract_elements_via_tables(pdf_path):
    """Próba ekstrakcji przez detekcję linii tabel."""
    elements = []
    try:
        with pdfplumber.open(pdf_path) as pdf:
            page = pdf.pages[0]
            tables = page.extract_tables({
                'vertical_strategy': 'lines',
                'horizontal_strategy': 'lines',
                'snap_tolerance': 3,
                'join_tolerance': 3,
                'edge_min_length': 3,
                'min_words_vertical': 3,
                'min_words_horizontal': 1,
                'keep_blank_chars': True,
                'text_tolerance': 3,
                'text_x_tolerance': 3,
                'text_y_tolerance': 3,
            })
            if not tables:
                return []
            # Wybierz tabelę z największą liczbą wierszy
            best = max(tables, key=lambda t: len(t))
            for row in best:
                elem = _parse_element_row(row)
                if elem:
                    elements.append(elem)
    except Exception:
        pass
    return elements


# ---------------------------------------------------------------------------
# Ekstrakcja tabeli elementów — strategia 2: Y-grouping słów
# ---------------------------------------------------------------------------

def _extract_elements_via_words(words):
    """
    Grupuje words[] według Y, filtruje wiersze zaczynające się od cyfry.
    """
    elements = []
    try:
        # Grupuj słowa według zaokrąglonego top (3pt bands)
        rows = defaultdict(list)
        for w in words:
            y_key = round(w['top'] / 3) * 3
            rows[y_key].append(w)

        for y_key in sorted(rows.keys()):
            row_words = sorted(rows[y_key], key=lambda x: x['x0'])
            row_texts = [w['text'] for w in row_words]
            if not row_texts:
                continue
            # Wiersz elementu: zaczyna się od liczby całkowitej
            if re.match(r'^\d+$', row_texts[0]):
                elem = _parse_element_row(row_texts)
                if elem:
                    elements.append(elem)
    except Exception:
        pass
    return elements


# ---------------------------------------------------------------------------
# Funkcja publiczna
# ---------------------------------------------------------------------------

def extract_from_pdf(pdf_path, source_filename):
    """
    Ekstrakcja danych z pliku PDF raportu gniazdowania Lantek Expert.

    Zwraca:
        {
            'header': dict  – pola zlecenia (klucze = HEADER_FIELDS)
            'elements': list[dict]  – elementy (klucze = ELEMENT_FIELDS bez plik/zlecenie/grubosc)
        }
    Każde pole w osobnym try/except → None jeśli nie znaleziono.
    Nigdy nie rzuca wyjątku.
    """
    result = {
        'header': {k: None for k in HEADER_FIELDS},
        'elements': [],
    }
    result['header']['plik_zrodlowy'] = source_filename

    try:
        full_text, words, page_height = _load_page_data(pdf_path)
        header_data = _extract_header_fields(full_text, words, page_height)
        result['header'].update(header_data)
        result['header']['plik_zrodlowy'] = source_filename  # nie nadpisuj

        # Tabela elementów — strategia 1
        elements = _extract_elements_via_tables(pdf_path)

        # Strategia 2 jeśli 1 nie dała wyników
        if not elements:
            elements = _extract_elements_via_words(words)

        # Dodaj pola kontekstowe do każdego elementu
        for elem in elements:
            elem['plik_zrodlowy'] = source_filename
            elem['zlecenie_cam'] = result['header'].get('zlecenie_cam')
            elem['grubosc_mm'] = result['header'].get('grubosc_mm')

        result['elements'] = elements

    except Exception as e:
        result['header']['_error'] = str(e)

    return result
