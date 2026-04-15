# PDF Nesting Extractor – Regsonik

Aplikacja webowa (Streamlit) do ekstrakcji danych z raportów gniazdowania maszyny **Stigal / Lantek Expert**.

---

## Wymagania systemowe

- **Python 3.10+** (pobierz z [python.org](https://www.python.org/downloads/))
- Windows 10 / 11 (działa offline, bez internetu po instalacji)
- Przeglądarka (Chrome, Edge, Firefox)

---

## Instalacja

Otwórz wiersz polecenia (`cmd`) w folderze projektu i uruchom:

```bat
pip install -r requirements.txt
```

Instalacja zajmuje kilka minut (ok. 200 MB paczek).

---

## Uruchomienie

### Opcja 1 – dwuklik (Windows)
Dwuklik na plik **`uruchom.bat`**. Aplikacja otworzy się automatycznie w przeglądarce pod adresem `http://localhost:8501`.

### Opcja 2 – wiersz polecenia
```bat
streamlit run app.py
```

---

## Jak używać

1. **Przeciągnij** plik PDF raportu gniazdowania do obszaru uploadu (lewa kolumna) **lub** kliknij „Browse files"
2. Aplikacja **automatycznie** wyciąga dane i wyświetla je po prawej stronie
3. **Zweryfikuj** wyekstrahowane dane (sprawdź miniaturę PDF i tabele)
4. Kliknij **💾 Zapisz do Excela** – dane zostaną doklejone do pliku `data/wyniki.xlsx`
5. Kliknij **🗑 Wyczyść** aby przygotować formularz na kolejny plik

---

## Ekstrakcja danych

### Nagłówek zlecenia
| Pole | Opis | Przykład |
|------|------|---------|
| `nazwa` | Nazwa zlecenia / pracy | `T30(-40) 26/2026-O.[24-03-2026]-nr1` |
| `zlecenie_cam` | Nr zlecenia CAM | `T30_30-03-2026-P12082------wdp-ok` |
| `cnc` | Identyfikator programu CNC | `T30_31-03` |
| `grubosc_mm` | Grubość materiału (z wymiaru arkusza) | `30` |
| `wymiary_arkusza` | Pełny wymiar arkusza | `6000 x 2010 x 30` |
| `data` | Data raportu | `14.04.2026` |
| `godzina` | Godzina raportu | `13:35:19.00` |

### Parametry techniczne
| Pole | Opis | Przykład |
|------|------|---------|
| `maszyna` | Nazwa maszyny CNC | `Stigal / Plasma 420HQC` |
| `material` | Gatunek materiału | `S355` |
| `technologia` | Nazwa technologii cięcia | `200A_O2-AIR_DOKLADNIE` |
| `amperaz` | Amperaż cięcia | `200` |
| `czas_calkowity` | Całkowity czas programu | `01:05:07.82` |
| `waga_calkowita` | Waga całego arkusza (kg) | `2153.55` |
| `uzycie_procent` | Użycie materiału (%) | `41.066` |
| `uzycie_kg` | Użycie materiału (kg) | `884.377` |
| `odpad_procent` | Odpad (%) | `58.934` |
| `odpad_kg` | Odpad (kg) | `1269.173` |
| `czas_wpalen` | Czas wszystkich wpaleń | `00:01:23.45` |
| `ilosc_wpalen` | Liczba wpaleń | `12` |
| `suma_wag_elementow` | Suma wag elementów (kg) | `761.267` |
| `dlugosc_sciezki` | Długość ścieżki cięcia (m) | `50.643` |

### Tabela elementów
Każdy element (część) z tabeli w dolnej sekcji raportu:

| Pole | Opis | Przykład |
|------|------|---------|
| `nr` | Numer kolejny elementu | `1` |
| `referencja` | Nazwa pliku / identyfikator części | `T30 szt2_200004792_P3` |
| `arkusz` | Numer arkusza gniazdowania | `1` |
| `waga_kg` | Waga elementu (kg) | `9.24` |
| `dlugosc_ciecia` | Długość cięcia elementu (m) | `0.79` |
| `czas_ciecia` | Czas cięcia elementu | `00:00:48.10` |
| `wymiary` | Wymiary gabarytowe (mm) | `175 x 220` |
| `ilosc_szt` | Ilość sztuk (wyciągana z nazwy `szt2`) | `2` |
| `numer_rysunku` | Numer rysunku (wyciągany z nazwy) | `200004792` |

---

## Plik wynikowy Excel

Plik `data/wyniki.xlsx` zawiera dwa arkusze:

- **Zlecenia** – jeden wiersz = jeden plik PDF
- **Elementy** – wszystkie elementy ze wszystkich przetworzonych PDF-ów

Plik tworzony jest automatycznie przy pierwszym zapisie. Kolejne zapisy **doklejają** nowe wiersze (nie nadpisują).

---

## Rozwiązywanie problemów

| Problem | Rozwiązanie |
|---------|-------------|
| `Błąd: plik wyniki.xlsx jest otwarty w Excelu` | Zamknij plik Excel i spróbuj ponownie |
| Podgląd PDF niedostępny | Upewnij się, że zainstalowano `PyMuPDF` (`pip install PyMuPDF`) |
| Dane nie zostały wyciągnięte (pokazuje `—`) | Sprawdź czy plik to raport Lantek Expert; aplikacja loguje błąd pod tabelą |
| Port 8501 zajęty | Edytuj `uruchom.bat` i zmień `--server.port 8501` na inny numer |

---

## Struktura projektu

```
pdf-extractor-regsonik/
├── app.py              # Interfejs Streamlit
├── extractor.py        # Logika ekstrakcji z PDF
├── excel_writer.py     # Zapis do Excel
├── requirements.txt    # Zależności Python
├── uruchom.bat         # Launcher Windows
├── README.md
└── data/
    └── wyniki.xlsx     # Plik wynikowy (tworzony automatycznie)
```
