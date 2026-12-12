# BANAN Office

Trzy osobne aplikacje biurowe wyglądające jak prawdziwy Microsoft Office
(jasny motyw, wstążka File/Home/Insert..., grupy Clipboard/Font/Paragraph).
Pliki mają prawdziwe końcówki i otwierają się w Microsoft Office oraz LibreOffice.

| Aplikacja | Pliki | Opcje |
|---|---|---|
| **BANAN Word** | `.docx`, eksport `.pdf` | formatowanie, style, nagłówki, listy, tabele, obrazki, kształty, nagłówek/stopka, numer strony, znak wodny, kolumny, przypisy, spis treści, sprawdzanie pisowni, tłumaczenie PL↔EN, znajdź i zamień, koperty i etykiety |
| **BANAN Excel** | `.xlsx` | siatka komórek, formuły PL/EN (`SUMA`, `ŚREDNIA`, `JEŻELI`, `LICZ.JEŻELI`, `SUMA.JEŻELI`, `ZAOKR`, `DZIŚ`), formatowanie, formatowanie warunkowe, filtry, sortowanie, zamrażanie wiersza, wiele arkuszy (dodawanie/usuwanie/zmiana nazwy), wykresy słupkowy/liniowy/kołowy, tabela przestawna |
| **BANAN PowerPoint** | `.pptx`, eksport slajdów do `.png` | slajdy i układy, motywy Design, **Designer** (po dodaniu grafiki i napisu pokazuje propozycje układów: obrazek po lewej/prawej/na górze/na cały slajd — klikasz i masz gotowy slajd), tabele, wykresy, przejścia (Fade/Slide/Push/Wipe), animacje tekstu, widok sortowania slajdów, pokaz na pełnym ekranie, notatki |


## Pobieranie .exe (Windows)

Gotowe pliki buduje automatycznie GitHub Actions na Windowsie i publikuje w
[Releases](../../releases). Masz dwie opcje:

- **Cały Office naraz:** pobierz **`BANAN-Office-Setup.exe`** — instalator
  pokaże warunki korzystania do zaakceptowania, pozwoli wybrać programy
  i folder, a potem sam pobierze i zainstaluje wybrane aplikacje
  (na Windowsie doda też skróty na pulpicie).
- **Tylko jeden program:** pobierz pojedynczy `BANAN-Word.exe`,
  `BANAN-Excel.exe` albo `BANAN-PowerPoint.exe` — każdy działa sam,
  bez instalatora.

## Uruchomienie z kodu (Python 3)

```bash
pip install -r requirements.txt
python banan_word.py
python banan_excel.py
python banan_powerpoint.py
python banan_setup.py   # instalator
```

## Budowanie .exe samemu na Windows

Uruchom **`build_exe.bat`** (wymaga Pythona 3). Powstaną trzy pliki w `dist\`.

## Testy

```bash
python test_office.py
python test_setup.py    # testy instalatora
```

Tworzy `test.docx`, `test.xlsx`, `test.pptx` i sprawdza treść, formatowanie,
formuły, arkusze, Designer oraz eksporty PDF/PNG.

## Prawa autorskie i licencja

© 2026 **ToNieBanan**. Wszelkie prawa zastrzeżone — szczegóły w pliku
[LICENSE](LICENSE).

Każdy może **pobrać i używać** gotowych plików `.exe` z Releases za darmo.
Natomiast **bez zgody autora nie wolno** kopiować ani rozpowszechniać kodu
i programów, dekompilować ani rozpakowywać plików `.exe`, obchodzić
zabezpieczeń kodu ani udostępniać zmienionych wersji. Pliki `.exe` są
budowane z kodu skompilowanego do postaci natywnej, żeby kodu źródłowego
nie dało się łatwo wyciągnąć z programu.
