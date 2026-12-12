@echo off
REM ============================================================
REM  BANAN Office - budowanie prawdziwych plikow .exe na Windows
REM  Uruchom ten plik na komputerze z Windows i Pythonem 3.
REM  Powstana: dist\BANAN-Word.exe, dist\BANAN-Excel.exe,
REM            dist\BANAN-PowerPoint.exe
REM ============================================================
cd /d %~dp0
python -m pip install --upgrade pip
python -m pip install -r requirements.txt pyinstaller
python -m PyInstaller --onefile --windowed --name BANAN-Word banan_word.py
python -m PyInstaller --onefile --windowed --name BANAN-Excel banan_excel.py
python -m PyInstaller --onefile --windowed --name BANAN-PowerPoint banan_powerpoint.py
echo.
echo Gotowe! Pliki .exe sa w folderze dist\
pause
