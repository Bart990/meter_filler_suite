@echo off
setlocal

if not exist .venv (
    py -3.8 -m venv .venv
)

call .venv\Scripts\activate.bat
python -m pip install --upgrade pip
pip install -r requirements.txt

pyinstaller ^
  --noconfirm ^
  --clean ^
  --windowed ^
  --onedir ^
  --name MeterFillerSuite ^
  --additional-hooks-dir hooks ^
  --add-data "config;config" ^
  main.py

endlocal
