# -*- coding: utf-8 -*-
"""
excel_writer.py
Zapis i doklejanie danych do pliku Excel (openpyxl).

Zasada: NIE nadpisuj istniejących danych — tylko append().
Jeśli plik nie istnieje → utwórz z nagłówkami.
Jeśli plik istnieje → załaduj i doklejaj wiersze.
"""

from pathlib import Path
from openpyxl import Workbook, load_workbook

EXCEL_PATH = Path('data') / 'wyniki.xlsx'

ZLECENIA_COLUMNS = [
    'plik_zrodlowy', 'data', 'godzina', 'nazwa', 'zlecenie_cam', 'cnc',
    'grubosc_mm', 'wymiary_arkusza', 'maszyna', 'material', 'czas_calkowity',
    'technologia', 'amperaz', 'waga_calkowita', 'uzycie_procent', 'uzycie_kg',
    'odpad_procent', 'odpad_kg', 'czas_wpalen', 'ilosc_wpalen',
    'suma_wag_elementow', 'dlugosc_sciezki',
]

ELEMENTY_COLUMNS = [
    'plik_zrodlowy', 'zlecenie_cam', 'grubosc_mm', 'nr', 'referencja',
    'arkusz', 'waga_kg', 'dlugosc_ciecia', 'czas_ciecia', 'wymiary',
    'ilosc_szt', 'numer_rysunku',
]


def get_or_create_workbook():
    """
    Ładuje istniejący plik Excel lub tworzy nowy z nagłówkami.
    Tworzy folder data/ jeśli nie istnieje.
    """
    EXCEL_PATH.parent.mkdir(parents=True, exist_ok=True)

    if EXCEL_PATH.exists():
        wb = load_workbook(EXCEL_PATH)
    else:
        wb = Workbook()
        # Usuń domyślny arkusz "Sheet"
        default_sheet = wb.active
        if default_sheet is not None:
            wb.remove(default_sheet)

    # Upewnij się, że oba arkusze istnieją z poprawnymi nagłówkami
    for sheet_name, columns in [
        ('Zlecenia', ZLECENIA_COLUMNS),
        ('Elementy', ELEMENTY_COLUMNS),
    ]:
        if sheet_name not in wb.sheetnames:
            ws = wb.create_sheet(sheet_name)
            ws.append(columns)  # nagłówki tylko przy tworzeniu arkusza

    return wb


def append_result(extracted):
    """
    Dokłada dane jednego PDF do pliku Excel.

    Args:
        extracted (dict): wynik extract_from_pdf() z kluczami 'header' i 'elements'

    Returns:
        tuple[bool, str]: (sukces, komunikat dla użytkownika)
    """
    try:
        wb = get_or_create_workbook()

        # --- Arkusz Zlecenia (1 wiersz) ---
        ws_zlecenia = wb['Zlecenia']
        header_data = extracted.get('header', {})
        row_zlecenia = [header_data.get(col) for col in ZLECENIA_COLUMNS]
        ws_zlecenia.append(row_zlecenia)

        # --- Arkusz Elementy (N wierszy) ---
        ws_elementy = wb['Elementy']
        elements = extracted.get('elements', [])
        for elem in elements:
            row_elem = [elem.get(col) for col in ELEMENTY_COLUMNS]
            ws_elementy.append(row_elem)

        wb.save(EXCEL_PATH)

        n_elem = len(elements)
        return True, (
            f"Zapisano: 1 zlecenie, {n_elem} element{'ów' if n_elem != 1 else ''}  →  {EXCEL_PATH}"
        )

    except PermissionError:
        return False, (
            'Blad: plik wyniki.xlsx jest otwarty w Excelu.\n'
            'Zamknij go i sprobuj ponownie.'
        )
    except Exception as e:
        return False, f'Blad zapisu do Excel: {e}'


def get_excel_path():
    """Zwraca sciezke do pliku wynikowego."""
    return EXCEL_PATH
