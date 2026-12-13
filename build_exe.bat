@echo off
REM ============================================================
REM  BANAN Office - budowanie prawdziwych plikow .exe na Windows
REM  Uruchom ten plik na komputerze z Windows i Pythonem 3.11.
REM  Powstana: dist\BANAN-Word.exe, dist\BANAN-Excel.exe,
REM            dist\BANAN-PowerPoint.exe, dist\BANAN-Office-Setup.exe
REM  UWAGA: bez --strip i bez Cython - strip na Windows psuje
REM  python DLL (Failed to load Python DLL).
REM ============================================================
cd /d %~dp0
python -m pip install --upgrade "pip==24.3.1"
python -m pip install -r requirements.txt "pyinstaller==6.11.1"
python -m PyInstaller --onefile --windowed --noconfirm --clean --icon icon-word.ico --name BANAN-Word banan_word.py
python -m PyInstaller --onefile --windowed --noconfirm --clean --icon icon-excel.ico --name BANAN-Excel banan_excel.py
python -m PyInstaller --onefile --windowed --noconfirm --clean --icon icon-powerpoint.ico --name BANAN-PowerPoint banan_powerpoint.py
python -m PyInstaller --onefile --windowed --noconfirm --clean --icon icon-word.ico --name BANAN-Office-Setup banan_setup.py
echo.
echo Test uruchamiania...
dist\BANAN-Word.exe --self-test
dist\BANAN-Excel.exe --self-test
dist\BANAN-PowerPoint.exe --self-test
dist\BANAN-Office-Setup.exe --self-test
echo.
echo Gotowe! Pliki .exe sa w folderze dist\
pause
