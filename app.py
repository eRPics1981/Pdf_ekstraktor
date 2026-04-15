# -*- coding: utf-8 -*-
"""
app.py
Streamlit — ekstraktor danych z raportów gniazdowania CNC (Lantek Expert / Stigal).

Uruchomienie:
    streamlit run app.py
    lub dwuklik na uruchom.bat (Windows)
"""

import os
import tempfile

import pandas as pd
import streamlit as st

# Ustawienia strony muszą byc PIERWSZYM wywolaniem st.*
st.set_page_config(
    page_title='PDF Nesting Extractor – Regsonik',
    page_icon='🔩',
    layout='wide',
    initial_sidebar_state='collapsed',
)

from extractor import extract_from_pdf           # noqa: E402
from excel_writer import append_result, get_excel_path  # noqa: E402

# ---------------------------------------------------------------------------
# Session state – inicjalizacja przed pierwszym uzyciem widgetów
# ---------------------------------------------------------------------------
if 'extracted' not in st.session_state:
    st.session_state.extracted = None
if 'pdf_bytes' not in st.session_state:
    st.session_state.pdf_bytes = None
if 'filename' not in st.session_state:
    st.session_state.filename = None
if 'save_message' not in st.session_state:
    st.session_state.save_message = None   # None | (bool, str)
if 'clear_counter' not in st.session_state:
    st.session_state.clear_counter = 0


# ---------------------------------------------------------------------------
# Pomocnicze – miniatura PDF przez PyMuPDF (bez Popplera)
# ---------------------------------------------------------------------------

def render_pdf_thumbnail(pdf_bytes, dpi=120):
    """Renderuje stronę 1 PDF jako bytes PNG. Zwraca None przy błędzie."""
    try:
        import fitz  # PyMuPDF
        doc = fitz.open(stream=pdf_bytes, filetype='pdf')
        page = doc[0]
        zoom = dpi / 72.0
        mat = fitz.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        img_bytes = pix.tobytes('png')
        doc.close()
        return img_bytes
    except Exception:
        return None


def _format_val(v):
    """Formatuje wartość do wyswietlenia; None → '—'."""
    if v is None:
        return '—'
    return str(v)


# ---------------------------------------------------------------------------
# Główny layout
# ---------------------------------------------------------------------------

st.title('🔩 Ekstraktor raportów gniazdowania CNC')
st.caption('Lantek Expert / Stigal | przeciagnij PDF → zweryfikuj dane → zapisz do Excela')

col_left, col_right = st.columns([2, 3])

# ════════════════════════════════════════════════════════════════════════════
# LEWA KOLUMNA – upload + podgląd
# ════════════════════════════════════════════════════════════════════════════
with col_left:
    uploaded = st.file_uploader(
        'Przeciagnij lub wybierz plik PDF',
        type=['pdf'],
        key=f'pdf_uploader_{st.session_state.clear_counter}',
        help='Raport gniazdowania z Lantek Expert (jeden plik na raz)',
    )

    # Ekstrakcja gdy nowy plik
    if uploaded is not None:
        pdf_bytes = uploaded.read()
        if uploaded.name != st.session_state.filename:
            st.session_state.filename = uploaded.name
            st.session_state.pdf_bytes = pdf_bytes
            st.session_state.save_message = None

            # Zapisz do pliku tymczasowego (pdfplumber wymaga sciezki)
            tmp_path = None
            try:
                with tempfile.NamedTemporaryFile(
                    delete=False, suffix='.pdf'
                ) as tmp:
                    tmp.write(pdf_bytes)
                    tmp_path = tmp.name

                with st.spinner('Ekstrakcja danych z PDF...'):
                    st.session_state.extracted = extract_from_pdf(
                        tmp_path, uploaded.name
                    )
            finally:
                if tmp_path and os.path.exists(tmp_path):
                    os.unlink(tmp_path)

    # Miniatura PDF
    if st.session_state.pdf_bytes:
        img = render_pdf_thumbnail(st.session_state.pdf_bytes)
        if img:
            st.image(
                img,
                caption=st.session_state.filename or 'Podgląd PDF',
                use_container_width=True,
            )
        else:
            st.info('Podgląd niedostępny (zainstaluj PyMuPDF).')

    st.divider()

    # Przyciski Zapisz / Wyczysc
    btn_save, btn_clear = st.columns(2)

    with btn_save:
        save_disabled = st.session_state.extracted is None
        if st.button(
            '💾 Zapisz do Excela',
            disabled=save_disabled,
            type='primary',
            use_container_width=True,
        ):
            ok, msg = append_result(st.session_state.extracted)
            st.session_state.save_message = (ok, msg)

    with btn_clear:
        if st.button('🗑 Wyczysc', use_container_width=True):
            st.session_state.extracted = None
            st.session_state.pdf_bytes = None
            st.session_state.filename = None
            st.session_state.save_message = None
            st.session_state.clear_counter += 1
            st.rerun()

    # Komunikat po zapisie
    if st.session_state.save_message:
        ok, msg = st.session_state.save_message
        if ok:
            st.success(msg)
            excel_path = get_excel_path()
            if excel_path.exists():
                st.caption(f'Plik: `{excel_path.resolve()}`')
        else:
            st.error(msg)


# ════════════════════════════════════════════════════════════════════════════
# PRAWA KOLUMNA – wyekstrahowane dane
# ════════════════════════════════════════════════════════════════════════════
with col_right:
    if st.session_state.extracted is None:
        st.info('Wgraj plik PDF z lewej strony, aby zobaczyc wyekstrahowane dane.')
        st.stop()

    data = st.session_state.extracted
    hdr = data.get('header', {})
    elements = data.get('elements', [])

    # Błąd ekstrakcji?
    if hdr.get('_error'):
        st.error(f'Błąd ekstrakcji: {hdr["_error"]}')

    # ── Dane zlecenia ──────────────────────────────────────────────────────
    st.subheader('Dane zlecenia')

    c1, c2 = st.columns(2)
    with c1:
        st.metric('Nazwa', _format_val(hdr.get('nazwa')))
        st.metric('Zlecenie CAM', _format_val(hdr.get('zlecenie_cam')))
        st.metric('CNC', _format_val(hdr.get('cnc')))
        st.metric('Materiał', _format_val(hdr.get('material')))
        st.metric('Grubość (mm)', _format_val(hdr.get('grubosc_mm')))
        st.metric('Wymiary arkusza', _format_val(hdr.get('wymiary_arkusza')))
    with c2:
        st.metric('Data', _format_val(hdr.get('data')))
        st.metric('Godzina', _format_val(hdr.get('godzina')))
        st.metric('Maszyna', _format_val(hdr.get('maszyna')))
        st.metric('Technologia', _format_val(hdr.get('technologia')))
        st.metric('Amperaż', _format_val(hdr.get('amperaz')))
        st.metric('Czas całkowity', _format_val(hdr.get('czas_calkowity')))

    c3, c4 = st.columns(2)
    with c3:
        st.metric('Waga arkusza (kg)', _format_val(hdr.get('waga_calkowita')))
        st.metric('Użycie (%)', _format_val(hdr.get('uzycie_procent')))
        st.metric('Użycie (kg)', _format_val(hdr.get('uzycie_kg')))
        st.metric('Suma wag elementów (kg)', _format_val(hdr.get('suma_wag_elementow')))
    with c4:
        st.metric('Odpad (%)', _format_val(hdr.get('odpad_procent')))
        st.metric('Odpad (kg)', _format_val(hdr.get('odpad_kg')))
        st.metric('Czas wpaleń', _format_val(hdr.get('czas_wpalen')))
        st.metric('Ilość wpaleń', _format_val(hdr.get('ilosc_wpalen')))
        st.metric('Długość ścieżki (m)', _format_val(hdr.get('dlugosc_sciezki')))

    st.divider()

    # ── Tabela elementów ──────────────────────────────────────────────────
    st.subheader('Elementy')

    if not elements:
        st.warning(
            'Nie znaleziono elementów w tabeli.\n\n'
            'Możliwe przyczyny: brak linii tabeli w PDF, niestandartowy układ, '
            'lub tabela elementów jest na kolejnej stronie.'
        )
    else:
        df = pd.DataFrame(elements)

        # Kolumny do wyswietlenia (bez kontekstowych plik/zlecenie/grubosc)
        display_cols = [
            'nr', 'referencja', 'arkusz', 'waga_kg',
            'dlugosc_ciecia', 'czas_ciecia', 'wymiary',
            'ilosc_szt', 'numer_rysunku',
        ]
        display_cols = [c for c in display_cols if c in df.columns]

        # Sortuj po nr rosnąco
        if 'nr' in df.columns:
            df['nr'] = pd.to_numeric(df['nr'], errors='coerce')
            df = df.sort_values('nr', ignore_index=True)

        # ── Podsumowanie ──
        n_elem = len(df)
        total_waga = (
            pd.to_numeric(df['waga_kg'], errors='coerce').sum()
            if 'waga_kg' in df.columns else 0.0
        )

        s1, s2, s3 = st.columns(3)
        s1.metric('Liczba elementów', n_elem)
        s2.metric('Suma wag (kg)', f'{total_waga:.3f}' if total_waga else '—')

        # Łączny czas cięcia – konwertuj HH:MM:SS.cc → sekundy, zsumuj, zwróć HH:MM:SS
        total_seconds = 0.0
        if 'czas_ciecia' in df.columns:
            for val in df['czas_ciecia'].dropna():
                try:
                    parts = str(val).replace(',', '.').split(':')
                    if len(parts) == 3:
                        h, m, s = parts
                        total_seconds += int(h) * 3600 + int(m) * 60 + float(s)
                except Exception:
                    pass
        if total_seconds > 0:
            h = int(total_seconds // 3600)
            m = int((total_seconds % 3600) // 60)
            s = total_seconds % 60
            s3.metric('Łączny czas cięcia', f'{h:02d}:{m:02d}:{s:05.2f}')
        else:
            s3.metric('Łączny czas cięcia', '—')

        # Tabela
        st.dataframe(
            df[display_cols].rename(columns={
                'nr': '#',
                'referencja': 'Referencja',
                'arkusz': 'Arkusz',
                'waga_kg': 'Waga (kg)',
                'dlugosc_ciecia': 'Dl. cięcia (m)',
                'czas_ciecia': 'Czas cięcia',
                'wymiary': 'Wymiary',
                'ilosc_szt': 'Szt.',
                'numer_rysunku': 'Nr rysunku',
            }),
            use_container_width=True,
            hide_index=True,
        )
