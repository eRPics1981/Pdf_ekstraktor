@echo off
cd /d "%~dp0"
echo Uruchamianie aplikacji PDF Nesting Extractor...
echo.
echo Jesli aplikacja nie otworzy sie automatycznie, przejdz do:
echo   http://localhost:8501
echo.
python -m streamlit run app.py --server.port 8501 --server.headless false
pause
