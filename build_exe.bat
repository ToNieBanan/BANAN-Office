@echo off
REM ============================================================
REM  BANAN Office - budowanie prawdziwych plikow .exe na Windows
REM  Uruchom ten plik na komputerze z Windows i Pythonem 3.
REM  Powstana: dist\BANAN-Word.exe, dist\BANAN-Excel.exe,
REM            dist\BANAN-PowerPoint.exe, dist\BANAN-Office-Setup.exe
REM  Kod jest najpierw kompilowany do postaci natywnej (Cython),
REM  zeby nie dalo sie go latwo wyciagnac z plikow .exe.
REM ============================================================
cd /d %~dp0
python -m pip install --upgrade pip
python -m pip install -r requirements.txt pyinstaller cython setuptools
python compile_code.py
python -m PyInstaller --onefile --windowed --strip --optimize 2 --paths obf --hidden-import banan_office --icon icon-word.ico --name BANAN-Word obf\banan_word.py
python -m PyInstaller --onefile --windowed --strip --optimize 2 --paths obf --hidden-import banan_office --icon icon-excel.ico --name BANAN-Excel obf\banan_excel.py
python -m PyInstaller --onefile --windowed --strip --optimize 2 --paths obf --hidden-import banan_office --icon icon-powerpoint.ico --name BANAN-PowerPoint obf\banan_powerpoint.py
python -m PyInstaller --onefile --windowed --strip --optimize 2 --paths obf --hidden-import banan_setup --icon icon-word.ico --name BANAN-Office-Setup obf\banan_setup_main.py
echo.
echo Gotowe! Pliki .exe sa w folderze dist\
pause
