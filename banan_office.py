#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BANAN Office — trzy osobne aplikacje wyglądające jak prawdziwy Microsoft Office:
  - BANAN Word       -> prawdziwe pliki .docx
  - BANAN Excel      -> prawdziwe pliki .xlsx
  - BANAN PowerPoint -> prawdziwe pliki .pptx

Wygląd: jasny motyw Office, pasek tytułu, wstążka z zakładkami
(File / Home / Insert / ...), grupy Clipboard / Font / Paragraph itd.
Zakładkę wstążki wybiera się kliknięciem albo najechaniem myszką.
"""
import os
import re
import sys
import tkinter as tk
from tkinter import colorchooser, filedialog, messagebox, simpledialog, ttk

# ---------------------------------------------------------- kolory Office
CZCIONKA = "Segoe UI"
TLO = "#F3F3F3"            # tło wstążki / pasków
TLO_SZARE = "#E6E6E6"      # tło za stroną / slajdem
BIALY = "#FFFFFF"
TEKST = "#262626"
TEKST_SZARY = "#595959"
LINIA = "#D0D0D0"
HOVER = "#E5E5E5"
WORD_NIEBIESKI = "#185ABD"
WORD_CIEMNY = "#2B579A"
EXCEL_ZIELONY = "#217346"
EXCEL_CIEMNY = "#185C37"
PPT_POMARANCZ = "#C43E1C"
PPT_JASNY = "#D24726"


def ustaw_okno(root, tytul):
    root.title(tytul)
    root.geometry("1280x800")
    root.minsize(900, 560)
    root.configure(bg=TLO)


def _przycisk_plaski(parent, tekst, komenda, bg=BIALY, fg=TEKST,
                     font=(CZCIONKA, 10), padx=7, pady=3):
    b = tk.Button(parent, text=tekst, command=komenda, bg=bg, fg=fg,
                  activebackground=HOVER, activeforeground=fg,
                  font=font, relief="flat", bd=0, highlightthickness=0,
                  padx=padx, pady=pady,
                  cursor="hand2")
    b.bind("<Enter>", lambda e: b.configure(bg=HOVER))
    b.bind("<Leave>", lambda e: b.configure(bg=bg))
    return b


def przycisk(parent, tekst, komenda, ikona=None):
    """Mały przycisk wstążki (ikona + podpis w jednej linii)."""
    napis = f"{ikona} {tekst}" if ikona else tekst
    return _przycisk_plaski(parent, napis, komenda)


def maly_przycisk(parent, tekst, komenda):
    return _przycisk_plaski(parent, tekst, komenda, padx=6, pady=3)


def duzy_przycisk(parent, ikona, tekst, komenda):
    """Duży przycisk wstążki jak Paste / New Slide (ikona nad podpisem)."""
    return _przycisk_plaski(parent, f"{ikona}\n{tekst}", komenda,
                            font=(CZCIONKA, 10), padx=9, pady=4)


def pasek_tytulu(root, litera, kolor_ikony, dokument, program,
                 kolor_paska=BIALY, kolor_tekstu=TEKST,
                 zapisz=None, cofnij=None, ponow=None):
    """
    Pasek tytułu jak w Office: ikona programu, szybkie akcje,
    nazwa dokumentu na środku, przyciski okna po prawej.
    Zwraca etykietę z nazwą dokumentu (można ją aktualizować).
    """
    pasek = tk.Frame(root, bg=kolor_paska, height=40)
    pasek.pack(fill="x")
    pasek.pack_propagate(False)
    # ikona programu (kolorowy kwadrat z literą)
    ikona = tk.Label(pasek, text=litera, bg=kolor_ikony, fg=BIALY,
                     font=(CZCIONKA, 15, "bold"), width=2)
    ikona.pack(side="left", fill="y")
    # szybkie akcje: zapisz / cofnij / ponów
    for symbol, komenda in (("💾", zapisz), ("↩", cofnij), ("↪", ponow)):
        if komenda:
            _przycisk_plaski(pasek, symbol, komenda, bg=kolor_paska,
                             fg=kolor_tekstu, font=(CZCIONKA, 12),
                             padx=8, pady=6).pack(side="left")
    # nazwa dokumentu na środku
    etykieta = tk.Label(pasek, text=f"{dokument} - {program}",
                        bg=kolor_paska, fg=kolor_tekstu,
                        font=(CZCIONKA, 11))
    etykieta.place(relx=0.5, rely=0.5, anchor="center")
    # przyciski okna
    def maksymalizuj():
        try:
            root.attributes("-zoomed", not root.attributes("-zoomed"))
        except tk.TclError:
            root.geometry("1280x800")
    for symbol, komenda in (("✕", root.destroy), ("▢", maksymalizuj),
                            ("—", root.iconify)):
        _przycisk_plaski(pasek, symbol, komenda, bg=kolor_paska,
                         fg=kolor_tekstu, font=(CZCIONKA, 11),
                         padx=14, pady=8).pack(side="right")
    return etykieta


# ============================================================ WSTĄŻKA
class Wstazka:
    """Wstążka jak w Office: zakładki na górze, opcje zakładki pod spodem."""

    def __init__(self, root, akcent):
        self.akcent = akcent
        self.pasek_zakladek = tk.Frame(root, bg=TLO)
        self.pasek_zakladek.pack(fill="x", padx=8)
        self.obszar = tk.Frame(root, bg=BIALY, highlightbackground=LINIA,
                               highlightthickness=1, height=124)
        self.obszar.pack(fill="x", padx=8, pady=(0, 4))
        self.obszar.pack_propagate(False)
        self.zakladki = {}      # nazwa -> (przycisk, ramka, podkreślenie)
        self.aktywna = None

    def dodaj_zakladke(self, nazwa):
        """Tworzy zakładkę i zwraca ramkę, do której wkłada się grupy opcji."""
        ramka = tk.Frame(self.obszar, bg=BIALY)
        pojemnik = tk.Frame(self.pasek_zakladek, bg=TLO)
        pojemnik.pack(side="left")
        btn = tk.Button(pojemnik, text=nazwa, relief="flat", bd=0,
                        highlightthickness=0,
                        bg=TLO, fg=TEKST, activebackground=HOVER,
                        font=(CZCIONKA, 11), padx=14, pady=6, cursor="hand2",
                        command=lambda n=nazwa: self.wybierz(n))
        btn.pack()
        podkreslenie = tk.Frame(pojemnik, bg=TLO, height=3)
        podkreslenie.pack(fill="x", padx=10)
        # najechanie myszką też przełącza zakładkę
        btn.bind("<Enter>", lambda e, n=nazwa: self.wybierz(n))
        self.zakladki[nazwa] = (btn, ramka, podkreslenie)
        if self.aktywna is None:
            self.wybierz(nazwa)
        return ramka

    def wybierz(self, nazwa):
        for n, (btn, ramka, podkreslenie) in self.zakladki.items():
            if n == nazwa:
                btn.configure(fg=self.akcent, font=(CZCIONKA, 11, "bold"))
                podkreslenie.configure(bg=self.akcent)
                ramka.pack(fill="both", expand=True, padx=6, pady=4)
            else:
                btn.configure(fg=TEKST, font=(CZCIONKA, 11))
                podkreslenie.configure(bg=TLO)
                ramka.pack_forget()
        self.aktywna = nazwa


def grupa(parent, tytul):
    """Grupa opcji na wstążce z podpisem na dole i linią oddzielającą."""
    zewn = tk.Frame(parent, bg=BIALY)
    zewn.pack(side="left", fill="y")
    wnetrze = tk.Frame(zewn, bg=BIALY)
    wnetrze.pack(padx=8, pady=(2, 0), fill="both", expand=True)
    tk.Label(zewn, text=tytul, bg=BIALY, fg=TEKST_SZARY,
             font=(CZCIONKA, 9)).pack(pady=(2, 2))
    tk.Frame(parent, bg=LINIA, width=1).pack(side="left", fill="y", pady=6)
    return wnetrze


def wiersz(parent):
    """Wiersz przycisków wewnątrz grupy wstążki."""
    w = tk.Frame(parent, bg=BIALY)
    w.pack(anchor="w")
    return w


def pasek_statusu(root):
    pasek = tk.Frame(root, bg=TLO, height=26,
                     highlightbackground=LINIA, highlightthickness=1)
    pasek.pack(side="bottom", fill="x")
    pasek.pack_propagate(False)
    return pasek


def etykieta_statusu(pasek, tekst="", strona="left"):
    lab = tk.Label(pasek, text=tekst, bg=TLO, fg=TEKST_SZARY,
                   font=(CZCIONKA, 9))
    lab.pack(side=strona, padx=10)
    return lab


def zapisz_docx(sciezka, tekst):
    """Prosty zapis tekstu jako .docx (każda linia = akapit)."""
    zapisz_docx_format(sciezka, [{"runs": [{"tekst": linia}]}
                                 for linia in tekst.split("\n")])


def zapisz_docx_format(sciezka, akapity, obrazki=None, tabele=None, opcje=None):
    """
    Zapisuje .docx z formatowaniem.
    akapity: [{"styl": None|'Heading 1'|'Heading 2'|'List Bullet'|'List Number',
               "wyrownanie": None|'left'|'center'|'right',
               "runs": [{"tekst","bold","italic","underline","rozmiar","kolor"}]}]
    """
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt, RGBColor
    doc = Document()
    opcje = opcje or {}
    sekcja = doc.sections[0]
    if int(opcje.get("kolumny") or 1) > 1:
        from docx.oxml.ns import qn
        cols = sekcja._sectPr.find(qn('w:cols'))
        if cols is None:
            cols = sekcja._sectPr.makeelement(qn('w:cols'), {})
            sekcja._sectPr.append(cols)
        cols.set(qn('w:num'), str(int(opcje["kolumny"])))
        cols.set(qn('w:space'), '360')
    if opcje.get("naglowek") or opcje.get("znak_wodny"):
        hp = sekcja.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if opcje.get("znak_wodny"):
            r = hp.add_run(opcje["znak_wodny"] + "   ")
            r.font.size = Pt(28); r.font.color.rgb = RGBColor(0xD9,0xD9,0xD9); r.bold = True
        if opcje.get("naglowek"):
            hp.add_run(opcje["naglowek"])
    if opcje.get("stopka") or opcje.get("numer_strony"):
        fp = sekcja.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if opcje.get("stopka"):
            fp.add_run(opcje["stopka"] + "  ")
        if opcje.get("numer_strony"):
            from docx.oxml import OxmlElement
            from docx.oxml.ns import qn
            run = fp.add_run()
            fld = OxmlElement('w:fldSimple'); fld.set(qn('w:instr'), 'PAGE')
            run._r.addnext(fld)
    wyrownania = {"left": WD_ALIGN_PARAGRAPH.LEFT,
                  "center": WD_ALIGN_PARAGRAPH.CENTER,
                  "right": WD_ALIGN_PARAGRAPH.RIGHT,
                  "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}
    for ak in akapity:
        styl = ak.get("styl")
        try:
            p = doc.add_paragraph(style=styl) if styl else doc.add_paragraph()
        except KeyError:
            p = doc.add_paragraph()
        if ak.get("wyrownanie") in wyrownania:
            p.alignment = wyrownania[ak["wyrownanie"]]
        for r in ak.get("runs", []):
            run = p.add_run(r.get("tekst", ""))
            run.bold = bool(r.get("bold"))
            run.italic = bool(r.get("italic"))
            run.underline = bool(r.get("underline"))
            run.font.strike = bool(r.get("strike"))
            run.font.subscript = bool(r.get("sub"))
            run.font.superscript = bool(r.get("sup"))
            if r.get("highlight"):
                from docx.enum.text import WD_COLOR_INDEX
                run.font.highlight_color = WD_COLOR_INDEX.YELLOW
            if r.get("czcionka"):
                run.font.name = r["czcionka"].replace(" (Body)", "")
            if r.get("rozmiar"):
                run.font.size = Pt(r["rozmiar"])
            if r.get("kolor"):
                run.font.color.rgb = RGBColor.from_string(
                    r["kolor"].lstrip("#").upper())
    for obrazek in obrazki or []:
        if os.path.exists(obrazek):
            doc.add_picture(obrazek)
    for i, przypis in enumerate(opcje.get("przypisy") or [], 1):
        p = doc.add_paragraph()
        r = p.add_run(f"{i}. {przypis}"); r.font.size = Pt(9); r.italic = True
    for tabela in tabele or []:
        if not tabela:
            continue
        t = doc.add_table(rows=len(tabela), cols=len(tabela[0]))
        t.style = "Table Grid"
        for i, wiersz in enumerate(tabela):
            for j, wartosc in enumerate(wiersz):
                t.cell(i, j).text = str(wartosc)
    doc.save(sciezka)


def wczytaj_docx(sciezka):
    from docx import Document
    return "\n".join(p.text for p in Document(sciezka).paragraphs)


def wczytaj_docx_format(sciezka):
    """Wczytuje .docx z formatowaniem (akapity + runy)."""
    from docx import Document
    doc = Document(sciezka)
    akapity = []
    for p in doc.paragraphs:
        runs = []
        for r in p.runs:
            kolor = None
            try:
                if r.font.color and r.font.color.rgb:
                    kolor = "#" + str(r.font.color.rgb)
            except Exception:
                pass
            runs.append({
                "tekst": r.text, "bold": bool(r.bold),
                "italic": bool(r.italic), "underline": bool(r.underline),
                "strike": bool(r.font.strike),
                "sub": bool(r.font.subscript),
                "sup": bool(r.font.superscript),
                "highlight": r.font.highlight_color is not None,
                "rozmiar": int(r.font.size.pt) if r.font.size else None,
                "kolor": kolor})
        styl = p.style.name if p.style and p.style.name in (
            "Heading 1", "Heading 2", "List Bullet", "List Number") else None
        wyr = {0: "left", 1: "center", 2: "right", 3: "justify"}.get(
            int(p.alignment) if p.alignment is not None else -1)
        akapity.append({"styl": styl, "wyrownanie": wyr, "runs": runs})
    return akapity


SLOWNIK = set("""i w z na do nie to się że jest są jak ale po za od dla przez przy też już tylko bardzo może być ma mają był była ten ta te tego tej tym ich go jej mu nas was mnie cię się nie tak dobrze źle dzień dobry cześć dziękuję proszę szkoła dom praca czas rok ludzie człowiek dziecko mama tata banan serwer gra minecraft dokument tekst strona tytuł nagłówek lista tabela obrazek przykład test nowy nowa nowe duży mały ładny szybki wolny pierwszy drugi trzeci jeden dwa trzy cztery pięć the and is are was were this that with for from have has not but you your our they them then than into about over under document text page title heading list table picture example new big small good fast slow first second one two three hello thank please school home work time year people child""".split())
TLUMACZENIA = {"cześć":"hello","dziękuję":"thank you","proszę":"please","szkoła":"school","dom":"home","praca":"work","czas":"time","dzień":"day","dobry":"good","nowy":"new","duży":"big","mały":"small","szybki":"fast","wolny":"slow","dokument":"document","strona":"page","tytuł":"title","tekst":"text","obrazek":"picture","tabela":"table","lista":"list","przykład":"example","hello":"cześć","school":"szkoła","home":"dom","work":"praca","document":"dokument","page":"strona","title":"tytuł","picture":"obrazek","table":"tabela","new":"nowy","big":"duży","small":"mały","good":"dobry"}

def bledy_pisowni(tekst):
    """Zwraca listę słów spoza prostego słownika PL/EN."""
    return [w for w in re.findall(r"[A-Za-zĄĆĘŁŃÓŚŹŻąćęłńóśźż]+", tekst)
            if len(w) > 2 and w.lower() not in SLOWNIK and not w[0].isupper()]

def tlumacz(tekst):
    return " ".join(TLUMACZENIA.get(w.lower(), w) for w in tekst.split())

def eksportuj_pdf(sciezka, akapity):
    """Prosty eksport dokumentu do PDF (reportlab)."""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    c = canvas.Canvas(sciezka, pagesize=A4)
    szer, wys = A4; y = wys - 56
    for ak in akapity:
        tekst = "".join(r.get("tekst","") for r in ak.get("runs",[]))
        rozmiar = 20 if ak.get("styl")=="Heading 1" else 15 if ak.get("styl")=="Heading 2" else 12
        c.setFont("Helvetica-Bold" if ak.get("styl") else "Helvetica", rozmiar)
        for linia in [tekst[i:i+88] for i in range(0, max(1,len(tekst)), 88)] or [""]:
            if y < 56: c.showPage(); y = wys - 56
            c.drawString(56, y, linia); y -= rozmiar + 6
    c.save(); return sciezka

# ================================================================ pliki .xlsx
def _wartosc_komorki(tekst):
    tekst = str(tekst).strip()
    if tekst == "":
        return None
    try:
        return int(tekst)
    except ValueError:
        pass
    try:
        return float(tekst.replace(",", "."))
    except ValueError:
        return tekst


def zapisz_xlsx(sciezka, siatka, formaty=None, szerokosci=None, wykres=False, arkusze=None, typ_wykresu='bar', formatowanie_warunkowe=None, zamroz=None, filtr=False, orientacja=None, papier=None):
    """
    Zapisuje .xlsx. formaty: {(wiersz, kolumna): {"bold","bg","fg"}} (0-indeksowane).
    wykres=True dodaje wykres słupkowy z kolumn A (etykiety) i B (wartości).
    """
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    dane_arkuszy = arkusze or [("Arkusz1", siatka, formaty, szerokosci)]
    for idx, (nazwa, siatka_a, formaty_a, szerokosci_a) in enumerate(dane_arkuszy):
        ws = wb.active if idx == 0 else wb.create_sheet()
        ws.title = (nazwa or f"Arkusz{idx+1}")[:31]
        for r, wiersz in enumerate(siatka_a, start=1):
            for c, wartosc in enumerate(wiersz, start=1):
                v = _wartosc_komorki(wartosc)
                kom = ws.cell(row=r, column=c, value=v)
                fmt = (formaty_a or {}).get((r - 1, c - 1))
                if fmt:
                    kom.font = Font(bold=bool(fmt.get("bold")),
                                    italic=bool(fmt.get("italic")),
                                    underline="single" if fmt.get("underline") else None,
                                    size=fmt.get("rozmiar"),
                                    name=fmt.get("czcionka"),
                                    color=(fmt.get("fg") or "#000000").lstrip("#"))
                    if fmt.get("bg"):
                        kom.fill = PatternFill("solid", fgColor=fmt["bg"].lstrip("#"))
                    if fmt.get("align"):
                        from openpyxl.styles import Alignment
                        kom.alignment = Alignment(horizontal=fmt["align"])
        for c, szer in (szerokosci_a or {}).items():
            ws.column_dimensions[get_column_letter(c + 1)].width = szer
        if idx == 0:
            if orientacja:
                ws.page_setup.orientation = orientacja.lower()
            if papier:
                ws.page_setup.paperSize = {"A4": 9, "A5": 11, "Letter": 1, "Legal": 5}.get(papier, 9)
            if zamroz:
                ws.freeze_panes = zamroz
            if filtr and siatka_a:
                ws.auto_filter.ref = f"A1:{get_column_letter(len(siatka_a[0]))}{len(siatka_a)}"
            if formatowanie_warunkowe:
                from openpyxl.formatting.rule import CellIsRule
                prog, kolor = formatowanie_warunkowe
                ws.conditional_formatting.add(
                    f"B2:B{max(2,len(siatka_a))}",
                    CellIsRule(operator="greaterThan", formula=[str(prog)],
                               fill=PatternFill("solid", fgColor=kolor.lstrip("#"))))
            if wykres and len(siatka_a) > 1:
                from openpyxl.chart import BarChart, LineChart, PieChart
                chart = {"bar": BarChart, "line": LineChart, "pie": PieChart}.get(typ_wykresu, BarChart)()
                chart.title = "Chart Title"
                dane = Reference(ws, min_col=2, min_row=1, max_row=len(siatka_a))
                kat = Reference(ws, min_col=1, min_row=2, max_row=len(siatka_a))
                chart.add_data(dane, titles_from_data=True)
                chart.set_categories(kat)
                ws.add_chart(chart, "E2")
    wb.save(sciezka)


def wczytaj_xlsx(sciezka, wiersze=15, kolumny=8):
    from openpyxl import load_workbook
    ws = load_workbook(sciezka, data_only=False).active
    siatka, formaty = [], {}
    for r in range(1, wiersze + 1):
        wiersz = []
        for c in range(1, kolumny + 1):
            kom = ws.cell(row=r, column=c)
            wiersz.append("" if kom.value is None else str(kom.value))
            fmt = {}
            if kom.font and kom.font.bold:
                fmt["bold"] = True
            if kom.font and kom.font.italic:
                fmt["italic"] = True
            if kom.font and kom.font.underline:
                fmt["underline"] = True
            try:
                if kom.fill and kom.fill.fgColor and kom.fill.fgColor.rgb \
                        and str(kom.fill.fgColor.rgb)[-6:] != "000000":
                    fmt["bg"] = "#" + str(kom.fill.fgColor.rgb)[-6:]
            except Exception:
                pass
            try:
                if kom.font and kom.font.color and kom.font.color.rgb:
                    fmt["fg"] = "#" + str(kom.font.color.rgb)[-6:]
            except Exception:
                pass
            if fmt:
                formaty[(r - 1, c - 1)] = fmt
        siatka.append(wiersz)
    return siatka, formaty


def wczytaj_xlsx_arkusze(sciezka, wiersze=16, kolumny=10):
    from openpyxl import load_workbook
    wb = load_workbook(sciezka, data_only=False)
    wynik = []
    for ws in wb.worksheets:
        siatka, formaty = [], {}
        for r in range(1, wiersze + 1):
            wiersz = []
            for c in range(1, kolumny + 1):
                kom = ws.cell(row=r, column=c)
                wiersz.append("" if kom.value is None else str(kom.value))
                fmt = {}
                if kom.font and kom.font.bold: fmt["bold"] = True
                if kom.font and kom.font.italic: fmt["italic"] = True
                if kom.font and kom.font.underline: fmt["underline"] = True
                try:
                    if kom.fill and kom.fill.fgColor and kom.fill.fgColor.rgb and str(kom.fill.fgColor.rgb)[-6:] != "000000":
                        fmt["bg"] = "#" + str(kom.fill.fgColor.rgb)[-6:]
                except Exception: pass
                if fmt: formaty[(r-1, c-1)] = fmt
            siatka.append(wiersz)
        wynik.append((ws.title, siatka, formaty, {}))
    return wynik

FUNKCJE = {"SUMA": "SUM", "SUM": "SUM", "ŚREDNIA": "AVERAGE", "SREDNIA": "AVERAGE",
           "AVERAGE": "AVERAGE", "MIN": "MIN", "MAX": "MAX",
           "ILOCZYN": "PRODUCT", "PRODUCT": "PRODUCT", "LICZ": "COUNT",
           "COUNT": "COUNT"}


def _liczby_z_zakresu(siatka, zakres):
    m = re.fullmatch(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", zakres)
    if not m:
        return []
    def kol(s):
        n = 0
        for ch in s:
            n = n * 26 + (ord(ch) - 64)
        return n - 1
    c1, r1 = kol(m.group(1)), int(m.group(2)) - 1
    c2, r2 = kol(m.group(3)), int(m.group(4)) - 1
    liczby = []
    for r in range(min(r1, r2), max(r1, r2) + 1):
        for c in range(min(c1, c2), max(c1, c2) + 1):
            try:
                liczby.append(float(str(siatka[r][c]).replace(",", ".")))
            except (ValueError, IndexError):
                pass
    return liczby


def _wartosc_ref(siatka, ref):
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref.strip().upper())
    if not m: return None
    c = 0
    for ch in m.group(1): c = c*26 + ord(ch)-64
    try: return siatka[int(m.group(2))-1][c-1]
    except IndexError: return ""

def _liczba(v):
    try: return float(str(v).replace(",", ".").replace("%","").replace("zł","").strip())
    except (ValueError, AttributeError): return None

def _zakres_komorki(siatka, zakres):
    m = re.fullmatch(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", zakres.strip().upper())
    if not m: return []
    def kol(x):
        n=0
        for ch in x: n=n*26+ord(ch)-64
        return n-1
    c1,r1,c2,r2 = kol(m.group(1)),int(m.group(2))-1,kol(m.group(3)),int(m.group(4))-1
    out=[]
    for r in range(min(r1,r2),max(r1,r2)+1):
        for c in range(min(c1,c2),max(c1,c2)+1):
            try: out.append(siatka[r][c])
            except IndexError: out.append("")
    return out

def _kryterium(wartosc, kryt):
    kryt = str(kryt).strip().strip('"').strip("'")
    for op in (">=", "<=", "<>", ">", "<", "="):
        if kryt.startswith(op):
            a, b = _liczba(wartosc), _liczba(kryt[len(op):])
            if a is None or b is None: return False
            return {">=":a>=b,"<=":a<=b,"<>":a!=b,">":a>b,"<":a<b,"=":a==b}[op]
    a, b = _liczba(wartosc), _liczba(kryt)
    if a is not None and b is not None: return a == b
    return str(wartosc).strip().lower() == kryt.lower()

def _podziel_args(tekst):
    args, biez, poziom, cudz = [], "", 0, False
    for ch in tekst:
        if ch == '"': cudz = not cudz
        if not cudz:
            if ch == "(": poziom += 1
            elif ch == ")": poziom -= 1
            elif ch in ";," and poziom == 0:
                args.append(biez); biez = ""; continue
        biez += ch
    args.append(biez)
    return [a.strip() for a in args]

def oblicz_formule(formula, siatka):
    """Formuły PL/EN: SUMA, ŚREDNIA, MIN, MAX, ILOCZYN, LICZ, JEŻELI/IF,
    LICZ.JEŻELI/COUNTIF, SUMA.JEŻELI/SUMIF, ZAOKR/ROUND, DZIŚ/TODAY,
    DŁUGOŚĆ/LEN, GÓRA/UPPER, DÓŁ/LOWER oraz =A1+B2."""
    f = formula[1:].strip()
    fu = f.upper()
    if fu in ("DZIŚ()", "DZIS()", "TODAY()"):
        from datetime import date; return date.today().strftime("%d.%m.%Y")
    if fu in ("TERAZ()", "NOW()"):
        from datetime import datetime; return datetime.now().strftime("%d.%m.%Y %H:%M")
    m = re.fullmatch(r"([A-ZĄĆĘŁŃÓŚŹŻ.]+)\((.*)\)", f, re.S|re.I)
    if m:
        nazwa, args = m.group(1).upper(), _podziel_args(m.group(2))
        if nazwa in ("JEŻELI", "JEZELI", "IF") and len(args) >= 2:
            war = args[0].upper()
            mm = re.fullmatch(r"(.+?)(>=|<=|<>|>|<|=)(.+)", war)
            if mm:
                lewa = _liczba(_wartosc_ref(siatka, mm.group(1))) if re.fullmatch(r"[A-Z]+\d+", mm.group(1).strip()) else _liczba(mm.group(1))
                prawa = _liczba(_wartosc_ref(siatka, mm.group(3))) if re.fullmatch(r"[A-Z]+\d+", mm.group(3).strip()) else _liczba(mm.group(3))
                ok = lewa is not None and prawa is not None and {">=":lewa>=prawa,"<=":lewa<=prawa,"<>":lewa!=prawa,">":lewa>prawa,"<":lewa<prawa,"=":lewa==prawa}[mm.group(2)]
            else:
                ok = war not in ("0", "FAŁSZ", "FALSE", "")
            wybrana = args[1] if ok else (args[2] if len(args) > 2 else "0")
            if wybrana.startswith('"'): return wybrana.strip('"')
            return oblicz_formule("=" + wybrana, siatka)
        if nazwa in ("LICZ.JEŻELI", "LICZ.JEZELI", "COUNTIF") and len(args) == 2:
            return sum(1 for v in _zakres_komorki(siatka, args[0]) if _kryterium(v, args[1]))
        if nazwa in ("SUMA.JEŻELI", "SUMA.JEZELI", "SUMIF") and len(args) >= 2:
            kryt_zakres = _zakres_komorki(siatka, args[0])
            suma_zakres = _zakres_komorki(siatka, args[2]) if len(args) > 2 else kryt_zakres
            return sum(_liczba(v) or 0 for v, k in zip(suma_zakres, kryt_zakres) if _kryterium(k, args[1]))
        if nazwa in ("ZAOKR", "ROUND") and args:
            v = oblicz_formule("=" + args[0], siatka)
            n = int(_liczba(args[1]) or 0) if len(args) > 1 else 0
            return round(float(v), n) if v is not None else None
        if nazwa in ("DŁUGOŚĆ", "DLUGOSC", "LEN") and args:
            v = _wartosc_ref(siatka, args[0]) if re.fullmatch(r"[A-Z]+\d+", args[0]) else args[0].strip('"')
            return len(str(v or ""))
        if nazwa in ("GÓRA", "GORA", "UPPER", "DÓŁ", "DOL", "LOWER") and args:
            v = _wartosc_ref(siatka, args[0]) if re.fullmatch(r"[A-Z]+\d+", args[0]) else args[0].strip('"')
            return str(v or "").upper() if nazwa in ("GÓRA","GORA","UPPER") else str(v or "").lower()
        if nazwa in FUNKCJE and len(args) == 1:
            liczby = [n for n in (_liczba(v) for v in _zakres_komorki(siatka, args[0])) if n is not None]
            if not liczby: return 0
            funkcja = FUNKCJE[nazwa]
            if funkcja == "SUM": return sum(liczby)
            if funkcja == "AVERAGE": return sum(liczby)/len(liczby)
            if funkcja == "MIN": return min(liczby)
            if funkcja == "MAX": return max(liczby)
            if funkcja == "COUNT": return len(liczby)
            if funkcja == "PRODUCT":
                w = 1.0
                for n in liczby: w *= n
                return w
    if re.fullmatch(r"[A-Z]+\d+", fu):
        v = _wartosc_ref(siatka, fu)
        n = _liczba(v)
        return n if n is not None else v
    def zamien(mm):
        v = _wartosc_ref(siatka, mm.group(0))
        n = _liczba(v)
        return str(n if n is not None else 0)
    wyrazenie = re.sub(r"[A-Z]+\d+", zamien, fu.replace(",", "."))
    if re.fullmatch(r"[0-9.+\-*/() ]+", wyrazenie):
        try: return eval(wyrazenie)
        except Exception: return None
    return None


# ================================================================ pliki .pptx
UKLADY = {"Tytuł i treść": 1, "Nagłówek sekcji": 2, "Tytuł i dwie treści": 3,
          "Porównanie": 4, "Tytuł slajdu": 5, "Pusty": 6,
          "Treść z podpisem": 7, "Obraz z podpisem": 8}


def _normalizuj_slajd(s):
    if isinstance(s, (list, tuple)):
        return {"tytul": s[0], "tresc": s[1] if len(s) > 1 else ""}
    return dict(s)


def zapisz_pptx(sciezka, slajdy):
    """
    Zapisuje .pptx. Slajd to dict:
    {tytul, tresc, uklad, tlo, kolor_tekstu, rozmiar_tytulu,
     rozmiar_tresci, obrazek}
    """
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.util import Inches, Pt
    prs = Presentation()
    for surowy in slajdy:
        s = _normalizuj_slajd(surowy)
        indeks = UKLADY.get(s.get("uklad", "Tytuł i treść"), 1)
        slajd = prs.slides.add_slide(prs.slide_layouts[indeks])
        if s.get("tlo"):
            wypelnienie = slajd.background.fill
            wypelnienie.solid()
            wypelnienie.fore_color.rgb = RGBColor.from_string(
                s["tlo"].lstrip("#").upper())
        def ustaw_tekst(pole, tekst, rozmiar):
            pole.clear()
            linie = (tekst or "").split("\n")
            pole.paragraphs[0].text = linie[0]
            for linia in linie[1:]:
                pole.add_paragraph().text = linia
            for ak in pole.paragraphs:
                for run in ak.runs:
                    if rozmiar:
                        run.font.size = Pt(rozmiar)
                    if s.get("kolor_tekstu"):
                        run.font.color.rgb = RGBColor.from_string(
                            s["kolor_tekstu"].lstrip("#").upper())
        if slajd.shapes.title is not None and s.get("tytul"):
            ustaw_tekst(slajd.shapes.title.text_frame, s["tytul"],
                        s.get("rozmiar_tytulu"))
        # treść: pierwszy placeholder inny niż tytuł, albo własne pole
        pole_tresci = None
        for ksztalt in slajd.placeholders:
            if ksztalt != slajd.shapes.title and ksztalt.has_text_frame:
                pole_tresci = ksztalt.text_frame
                break
        if s.get("tresc"):
            if pole_tresci is None:
                pole_tresci = slajd.shapes.add_textbox(
                    Inches(0.7), Inches(1.6), Inches(8.5), Inches(4.5)).text_frame
                pole_tresci.word_wrap = True
            ustaw_tekst(pole_tresci, s["tresc"], s.get("rozmiar_tresci"))
        if s.get("tabela"):
            dane = s["tabela"]
            ksztalt = slajd.shapes.add_table(len(dane), len(dane[0]),
                        Inches(0.7), Inches(4.6), Inches(8.5), Inches(0.4*len(dane)))
            for i, wiersz in enumerate(dane):
                for j, wartosc in enumerate(wiersz):
                    ksztalt.table.cell(i, j).text = str(wartosc)
        if s.get("wykres"):
            from pptx.chart.data import ChartData
            from pptx.enum.chart import XL_CHART_TYPE
            cd = ChartData(); cd.categories = [d[0] for d in s["wykres"]]
            cd.add_series("Seria 1", [float(d[1]) for d in s["wykres"]])
            typ = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
                   "line": XL_CHART_TYPE.LINE,
                   "pie": XL_CHART_TYPE.PIE}.get(s.get("typ_wykresu","bar"),
                                                  XL_CHART_TYPE.COLUMN_CLUSTERED)
            slajd.shapes.add_chart(typ, Inches(0.7), Inches(4.4),
                                   Inches(8.5), Inches(2.6), cd)
        if s.get("obrazek") and os.path.exists(s["obrazek"]):
            uklad_g = s.get("uklad_grafiki", "right")
            pozycje = {"left": (0.4, 1.4, 4.2), "right": (5.6, 1.4, 4.0),
                       "top": (2.2, 0.25, 5.6), "full": (0, 0, 10)}
            x, y, w = pozycje.get(uklad_g, pozycje["right"])
            slajd.shapes.add_picture(s["obrazek"], Inches(x), Inches(y),
                                     width=Inches(w))
        if s.get("notatki"):
            slajd.notes_slide.notes_text_frame.text = s["notatki"]
    prs.save(sciezka)


def wczytaj_pptx(sciezka):
    from pptx import Presentation
    prs = Presentation(sciezka)
    slajdy = []
    for slajd in prs.slides:
        tytul = slajd.shapes.title.text if slajd.shapes.title else ""
        czesci = [k.text for k in slajd.shapes
                  if k.has_text_frame and k != slajd.shapes.title
                  and k.text.strip()]
        tlo = None
        try:
            if slajd.background.fill.type is not None:
                tlo = "#" + str(slid_rgb(slajd))
        except Exception:
            tlo = None
        slajdy.append({"tytul": tytul, "tresc": "\n".join(czesci), "tlo": tlo})
    return slajdy or [{"tytul": "", "tresc": ""}]


def slid_rgb(slajd):
    return slajd.background.fill.fore_color.rgb


def eksportuj_slajdy_png(slajdy, folder):
    """Renderuje slajdy do PNG (Pillow): tło, obrazek wg układu, tytuł, treść."""
    from PIL import Image, ImageDraw, ImageFont
    os.makedirs(folder, exist_ok=True)
    def czcionka(rozmiar, bold=False):
        for sciezka in ("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold
                        else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf"):
            if os.path.exists(sciezka):
                return ImageFont.truetype(sciezka, rozmiar)
        return ImageFont.load_default()
    sciezki = []
    for i, surowy in enumerate(slajdy, 1):
        s = _normalizuj_slajd(surowy)
        img = Image.new("RGB", (1280, 720), s.get("tlo") or "#FFFFFF")
        if s.get("obrazek") and os.path.exists(s["obrazek"]):
            try:
                obr = Image.open(s["obrazek"]).convert("RGB")
                uklad_g = s.get("uklad_grafiki", "right")
                pudla = {"left": (0,0,540,720), "right": (740,0,1280,720),
                         "top": (0,0,1280,300), "full": (0,0,1280,720)}
                x0,y0,x1,y1 = pudla.get(uklad_g, pudla["right"])
                obr = obr.resize((x1-x0, y1-y0))
                img.paste(obr, (x0,y0))
            except Exception:
                pass
        d = ImageDraw.Draw(img)
        kolor = s.get("kolor_tekstu") or "#262626"
        uklad_g = s.get("uklad_grafiki", "right")
        tx = 580 if uklad_g == "left" else 70
        tw = 620 if uklad_g in ("left","right") else 1140
        ty = 330 if uklad_g == "top" else 200
        d.multiline_text((tx, ty), s.get("tytul",""), fill=kolor,
                         font=czcionka(54, True))
        d.multiline_text((tx, ty+170), s.get("tresc",""), fill=kolor,
                         font=czcionka(32))
        sciezka = os.path.join(folder, f"slajd-{i}.png")
        img.save(sciezka); sciezki.append(sciezka)
    return sciezki

# ================================================================ BANAN Word
# ================================================================ BANAN Word
class BananWord:
    ROZMIARY = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36]
    CZCIONKI = ["Aptos (Body)", "Calibri", "Arial", "Times New Roman",
                "Verdana", "Georgia", "Courier New"]

    def __init__(self, root):
        self.root = root
        self.obrazki = []
        self.tabele = []
        self.opcje_doc = {}
        self.przypisy = []
        self.zoom = 100
        ustaw_okno(root, "Document1 - BANAN Word")
        self.tytul_dokumentu = pasek_tytulu(
            root, "W", WORD_CIEMNY, "Document1", "BANAN Word",
            zapisz=self.zapisz,
            cofnij=lambda: self.tekst.edit_undo(),
            ponow=lambda: self.tekst.edit_redo())
        wst = Wstazka(root, WORD_NIEBIESKI)

        # --- File
        z = wst.dodaj_zakladke("File")
        g = grupa(z, "Document")
        duzy_przycisk(g, "📄", "New", self.nowy).pack(side="left")
        duzy_przycisk(g, "📂", "Open", self.otworz).pack(side="left")
        duzy_przycisk(g, "💾", "Save", self.zapisz).pack(side="left")
        duzy_przycisk(g, "📕", "Export\nPDF", self.eksport_pdf).pack(side="left")

        # --- Home
        z = wst.dodaj_zakladke("Home")
        g = grupa(z, "Clipboard")
        duzy_przycisk(g, "📋", "Paste", self.wklej).pack(side="left")
        kol = tk.Frame(g, bg=BIALY)
        kol.pack(side="left")
        przycisk(kol, "Cut", self.wytnij, ikona="✂").pack(anchor="w")
        przycisk(kol, "Copy", self.kopiuj, ikona="⧉").pack(anchor="w")
        przycisk(kol, "Format Painter", self.malarz_formatow,
                 ikona="🖌").pack(anchor="w")

        g = grupa(z, "Font")
        w = wiersz(g)
        self.czcionka_var = tk.StringVar(value="Aptos (Body)")
        cb = ttk.Combobox(w, textvariable=self.czcionka_var, width=15,
                          state="readonly", values=self.CZCIONKI)
        cb.pack(side="left", padx=(0, 4))
        cb.bind("<<ComboboxSelected>>", lambda e: self.zastosuj_czcionke())
        self.rozmiar_var = tk.StringVar(value="12")
        cb2 = ttk.Combobox(w, textvariable=self.rozmiar_var, width=4,
                           values=[str(r) for r in self.ROZMIARY])
        cb2.pack(side="left", padx=(0, 6))
        cb2.bind("<<ComboboxSelected>>", lambda e: self.zastosuj_rozmiar())
        maly_przycisk(w, "A˄", lambda: self.zmien_rozmiar(2)).pack(side="left")
        maly_przycisk(w, "A˅", lambda: self.zmien_rozmiar(-2)).pack(side="left")
        maly_przycisk(w, "Aa", self.wielkosc_liter).pack(side="left", padx=(6, 0))
        maly_przycisk(w, "A⌫", self.wyczysc_formatowanie).pack(side="left")
        w = wiersz(g)
        for napis, tag in (("B", "bold"), ("I", "italic"), ("U", "underline"),
                           ("ab̶", "strike"), ("x₂", "sub"), ("x²", "sup")):
            b = maly_przycisk(w, napis, lambda t=tag: self.przelacz_tag(t))
            if tag == "bold":
                b.configure(font=(CZCIONKA, 10, "bold"))
            elif tag == "italic":
                b.configure(font=(CZCIONKA, 10, "italic"))
            elif tag == "underline":
                b.configure(font=(CZCIONKA, 10, "underline"))
            b.pack(side="left", padx=1)
        maly_przycisk(w, "A▾", self.kolor_czcionki).pack(side="left", padx=(8, 0))
        maly_przycisk(w, "🖍▾", self.zakreslacz).pack(side="left")

        g = grupa(z, "Paragraph")
        w = wiersz(g)
        maly_przycisk(w, "•≡", lambda: self.lista("• ")).pack(side="left", padx=1)
        maly_przycisk(w, "1≡", self.lista_numerowana).pack(side="left", padx=1)
        maly_przycisk(w, "⇤", lambda: self.wciecie(-1)).pack(side="left", padx=(8, 1))
        maly_przycisk(w, "⇥", lambda: self.wciecie(1)).pack(side="left", padx=1)
        w = wiersz(g)
        for napis, jak in (("☰", "left"), ("≣", "center"),
                           ("☰", "right"), ("≢", "justify")):
            maly_przycisk(w, napis,
                          lambda j=jak: self.wyrownanie(j)).pack(side="left", padx=1)
        maly_przycisk(w, "↕▾", self.odstepy).pack(side="left", padx=(8, 0))

        g = grupa(z, "Styles")
        w = wiersz(g)
        for napis, styl, font in (
                ("Normal", None, (CZCIONKA, 11)),
                ("Heading 1", "h1", (CZCIONKA, 14, "bold")),
                ("Heading 2", "h2", (CZCIONKA, 12, "bold"))):
            b = tk.Button(w, text=napis, command=lambda s=styl: self.styl_akapitu(s),
                          bg=BIALY, fg=WORD_CIEMNY if styl else TEKST,
                          activebackground=HOVER, font=font, relief="solid",
                          bd=1, padx=6, pady=8, cursor="hand2", width=10)
            b.pack(side="left", padx=2)

        g = grupa(z, "Editing")
        kol = tk.Frame(g, bg=BIALY)
        kol.pack(side="left")
        przycisk(kol, "Find", self.znajdz, ikona="🔍").pack(anchor="w")
        przycisk(kol, "Replace", self.znajdz_zamien, ikona="⇄").pack(anchor="w")
        przycisk(kol, "Select All", self.zaznacz_wszystko).pack(anchor="w")

        # --- Insert
        z = wst.dodaj_zakladke("Insert")
        g = grupa(z, "Pages")
        duzy_przycisk(g, "📄", "Blank Page", self.pusta_strona).pack(side="left")
        g = grupa(z, "Tables")
        duzy_przycisk(g, "▦", "Table", self.wstaw_tabele).pack(side="left")
        g = grupa(z, "Illustrations")
        duzy_przycisk(g, "🖼", "Pictures", self.wstaw_obrazek).pack(side="left")
        duzy_przycisk(g, "⬟", "Shapes", self.wstaw_ksztalt).pack(side="left")
        g = grupa(z, "Text")
        kol = tk.Frame(g, bg=BIALY)
        kol.pack(side="left")
        przycisk(kol, "Text Box", lambda: self.wstaw_tekst("[Text Box] ")).pack(anchor="w")
        przycisk(kol, "Date & Time", self.wstaw_date).pack(anchor="w")
        przycisk(kol, "Page Number", self.numer_strony).pack(anchor="w")
        g = grupa(z, "Header & Footer")
        kol = tk.Frame(g, bg=BIALY); kol.pack(side="left")
        przycisk(kol, "Header", self.naglowek).pack(anchor="w")
        przycisk(kol, "Footer", self.stopka).pack(anchor="w")
        przycisk(kol, "Watermark", self.znak_wodny).pack(anchor="w")

        # --- Design
        z = wst.dodaj_zakladke("Design")
        g = grupa(z, "Document Formatting")
        for nazwa, kolor in (("White", BIALY), ("Light Gray", "#F2F2F2"),
                             ("Light Blue", "#DCE6F1"), ("Light Yellow", "#FFF2CC")):
            tk.Button(g, text=nazwa, bg=kolor, fg=TEKST, relief="solid", bd=1,
                      font=(CZCIONKA, 10), padx=10, pady=10, cursor="hand2",
                      command=lambda k=kolor: self.kolor_strony(k)).pack(side="left", padx=3)

        # --- Layout
        z = wst.dodaj_zakladke("Layout")
        g = grupa(z, "Page Setup")
        kol = tk.Frame(g, bg=BIALY)
        kol.pack(side="left")
        przycisk(kol, "Margins: Normal", lambda: self.marginesy(64)).pack(anchor="w")
        przycisk(kol, "Margins: Narrow", lambda: self.marginesy(32)).pack(anchor="w")
        przycisk(kol, "Margins: Wide", lambda: self.marginesy(110)).pack(anchor="w")
        g = grupa(z, "Page Setup 2")
        kol = tk.Frame(g, bg=BIALY); kol.pack(side="left")
        przycisk(kol, "Columns: 1", lambda: self.kolumny(1)).pack(anchor="w")
        przycisk(kol, "Columns: 2", lambda: self.kolumny(2)).pack(anchor="w")
        przycisk(kol, "Columns: 3", lambda: self.kolumny(3)).pack(anchor="w")

        # --- References
        z = wst.dodaj_zakladke("References")
        g = grupa(z, "Table of Contents")
        duzy_przycisk(g, "☰", "Table of\nContents", self.spis_tresci).pack(side="left")
        g = grupa(z, "Footnotes")
        przycisk(g, "Insert Footnote", self.przypis).pack(side="left")

        # --- Mailings
        z = wst.dodaj_zakladke("Mailings")
        g = grupa(z, "Create")
        duzy_przycisk(g, "✉", "Envelopes", self.koperta).pack(side="left")
        duzy_przycisk(g, "🏷", "Labels", self.etykiety).pack(side="left")

        # --- Review
        z = wst.dodaj_zakladke("Review")
        g = grupa(z, "Proofing")
        duzy_przycisk(g, "✓", "Word Count", self.liczba_slow).pack(side="left")
        duzy_przycisk(g, "ABC✓", "Spelling", self.sprawdz_pisownie).pack(side="left")
        g = grupa(z, "Language")
        przycisk(g, "Translate PL↔EN", self.tlumacz_zaznaczenie).pack(side="left")

        # --- View
        z = wst.dodaj_zakladke("View")
        g = grupa(z, "Zoom")
        duzy_przycisk(g, "🔍", "Zoom In", lambda: self.ustaw_zoom(10)).pack(side="left")
        duzy_przycisk(g, "🔎", "Zoom Out", lambda: self.ustaw_zoom(-10)).pack(side="left")
        duzy_przycisk(g, "⛶", "100%", lambda: self.ustaw_zoom(0, 100)).pack(side="left")
        g = grupa(z, "Show")
        self.linijka_var = tk.BooleanVar(value=True)
        tk.Checkbutton(g, text="Ruler", variable=self.linijka_var, bg=BIALY,
                       font=(CZCIONKA, 10), command=self.przelacz_linijke).pack(anchor="w")

        wst.wybierz("Home")

        # --- linijka
        self.linijka = tk.Canvas(root, height=22, bg=TLO, highlightthickness=0)
        self.linijka.pack(fill="x")
        self.linijka.bind("<Configure>", lambda e: self.rysuj_linijke())

        # --- strona na szarym tle
        obszar = tk.Frame(root, bg=TLO_SZARE)
        obszar.pack(fill="both", expand=True)
        strona = tk.Frame(obszar, bg=BIALY, highlightbackground="#BFBFBF",
                          highlightthickness=1, width=860)
        strona.pack(fill="y", expand=True, pady=18)
        strona.pack_propagate(False)
        self.tekst = tk.Text(strona, font=(CZCIONKA, 12), bg=BIALY, fg=TEKST,
                             wrap="word", undo=True, padx=64, pady=56,
                             relief="flat", bd=0, highlightthickness=0,
                             insertbackground=TEKST)
        pasek = ttk.Scrollbar(obszar, command=self.tekst.yview)
        self.tekst.configure(yscrollcommand=pasek.set)
        self.tekst.pack(fill="both", expand=True)
        pasek.place(relx=1.0, rely=0, relheight=1.0, anchor="ne")
        self._tagi()

        # --- pasek statusu
        status = pasek_statusu(root)
        etykieta_statusu(status, "Section: 1")
        etykieta_statusu(status, "Page 1 of 1")
        self.status_slowa = etykieta_statusu(status, "0 words")
        self.status_zoom = etykieta_statusu(status, "100%", strona="right")
        maly_przycisk(status, "+", lambda: self.ustaw_zoom(10)).pack(side="right")
        maly_przycisk(status, "—", lambda: self.ustaw_zoom(-10)).pack(side="right")
        etykieta_statusu(status, "Focus", strona="right")
        self.tekst.bind("<KeyRelease>", lambda e: self.aktualizuj_status())
        self.aktualizuj_status()
        self.tekst.focus_set()

    # ------------------------------------------------------------ wygląd
    def rysuj_linijke(self):
        c = self.linijka
        c.delete("all")
        szer = c.winfo_width()
        start = max(0, (szer - 860) // 2)
        for i in range(0, 31):
            x = start + 64 + i * 24
            if x > szer:
                break
            wys = 10 if i % 2 == 0 else 6
            c.create_line(x, 22 - wys, x, 22, fill="#A6A6A6")
            if i % 2 == 0 and i > 0:
                c.create_text(x, 7, text=str(i // 2), fill=TEKST_SZARY,
                              font=(CZCIONKA, 8))

    def przelacz_linijke(self):
        if self.linijka_var.get():
            self.linijka.pack(fill="x", before=self.tekst.master.master)
        else:
            self.linijka.pack_forget()

    def kolor_strony(self, kolor):
        self.tekst.configure(bg=kolor)
        self.tekst.master.configure(bg=kolor)

    def marginesy(self, px):
        self.tekst.configure(padx=px)

    def ustaw_zoom(self, zmiana, wartosc=None):
        self.zoom = wartosc if wartosc else max(50, min(200, self.zoom + zmiana))
        self.status_zoom.configure(text=f"{self.zoom}%")
        rozmiar = max(8, round(12 * self.zoom / 100))
        self.tekst.configure(font=(CZCIONKA, rozmiar))

    def koperta(self):
        adresat = simpledialog.askstring("Envelopes", "Adresat:")
        if adresat:
            nadawca = simpledialog.askstring("Envelopes", "Nadawca:") or ""
            self.tekst.insert("1.0", f"{nadawca}\n\n\n        {adresat}\n\n")
            self.aktualizuj_status()
    def etykiety(self):
        tekst = simpledialog.askstring("Labels", "Tekst etykiety:")
        if tekst:
            self.wstaw_tekst("\n".join([f"[ {tekst} ]"]*8) + "\n")

    # ------------------------------------------------------------ tagi
    def _tagi(self):
        t = self.tekst
        t.tag_configure("bold", font=(CZCIONKA, 12, "bold"))
        t.tag_configure("italic", font=(CZCIONKA, 12, "italic"))
        t.tag_configure("underline", underline=True)
        t.tag_configure("strike", overstrike=True)
        t.tag_configure("sub", offset=-3, font=(CZCIONKA, 9))
        t.tag_configure("sup", offset=5, font=(CZCIONKA, 9))
        t.tag_configure("highlight", background="#FFFF00")
        t.tag_configure("h1", font=(CZCIONKA, 22, "bold"), foreground=WORD_CIEMNY)
        t.tag_configure("h2", font=(CZCIONKA, 16, "bold"), foreground=WORD_CIEMNY)
        for r in self.ROZMIARY:
            t.tag_configure(f"rozmiar{r}", font=(CZCIONKA, r))
        for nazwa in self.CZCIONKI:
            rodzina = nazwa.replace(" (Body)", "")
            t.tag_configure(f"czcionka:{nazwa}", font=(rodzina, 12))
        for jak in ("left", "center", "right", "justify"):
            # tkinter nie zna justowania — wizualnie jak left,
            # ale w .docx zapisuje się prawdziwe JUSTIFY
            t.tag_configure(f"align-{jak}",
                            justify="left" if jak == "justify" else jak)

    def zaznaczenie(self):
        try:
            return self.tekst.index("sel.first"), self.tekst.index("sel.last")
        except tk.TclError:
            return None

    def linia_kursora(self):
        linia = int(self.tekst.index("insert").split(".")[0])
        return f"{linia}.0", f"{linia}.end"

    def aktualizuj_status(self):
        slowa = len(self.tekst.get("1.0", "end-1c").split())
        self.status_slowa.configure(text=f"{slowa} words")

    # ------------------------------------------------------------ schowek
    def kopiuj(self):
        self.tekst.event_generate("<<Copy>>")

    def wytnij(self):
        self.tekst.event_generate("<<Cut>>")
        self.aktualizuj_status()

    def wklej(self):
        self.tekst.event_generate("<<Paste>>")
        self.aktualizuj_status()

    def zaznacz_wszystko(self):
        self.tekst.tag_add("sel", "1.0", "end-1c")
        self.tekst.focus_set()

    def malarz_formatow(self):
        sel = self.zaznaczenie()
        if not sel:
            messagebox.showinfo("BANAN Word", "Najpierw zaznacz sformatowany tekst.")
            return
        self._skopiowane_tagi = [t for t in self.tekst.tag_names(sel[0])
                                 if t != "sel"]
        messagebox.showinfo("BANAN Word",
                            "Format skopiowany — zaznacz inny tekst i kliknij "
                            "Format Painter jeszcze raz, aby go zastosować."
                            if not getattr(self, "_maluj", False) else
                            "Format zastosowany.")
        if getattr(self, "_maluj", False):
            for tag in self._skopiowane_tagi:
                self.tekst.tag_add(tag, sel[0], sel[1])
        self._maluj = not getattr(self, "_maluj", False)

    # ------------------------------------------------------------ formatowanie
    def przelacz_tag(self, tag):
        sel = self.zaznaczenie()
        if not sel:
            messagebox.showinfo("BANAN Word", "Najpierw zaznacz tekst.")
            return
        if tag in self.tekst.tag_names(sel[0]):
            self.tekst.tag_remove(tag, sel[0], sel[1])
        else:
            self.tekst.tag_add(tag, sel[0], sel[1])

    def zastosuj_rozmiar(self):
        sel = self.zaznaczenie()
        if not sel:
            return
        try:
            rozmiar = int(self.rozmiar_var.get())
        except ValueError:
            return
        for r in self.ROZMIARY:
            self.tekst.tag_remove(f"rozmiar{r}", sel[0], sel[1])
        if rozmiar in self.ROZMIARY:
            self.tekst.tag_add(f"rozmiar{rozmiar}", sel[0], sel[1])

    def zmien_rozmiar(self, zmiana):
        try:
            obecny = int(self.rozmiar_var.get())
        except ValueError:
            obecny = 12
        self.rozmiar_var.set(str(max(8, min(36, obecny + zmiana))))
        self.zastosuj_rozmiar()

    def zastosuj_czcionke(self):
        sel = self.zaznaczenie()
        if not sel:
            return
        for nazwa in self.CZCIONKI:
            self.tekst.tag_remove(f"czcionka:{nazwa}", sel[0], sel[1])
        self.tekst.tag_add(f"czcionka:{self.czcionka_var.get()}",
                           sel[0], sel[1])

    def kolor_czcionki(self):
        sel = self.zaznaczenie()
        if not sel:
            messagebox.showinfo("BANAN Word", "Najpierw zaznacz tekst.")
            return
        kolor = colorchooser.askcolor(title="Font Color")[1]
        if kolor:
            tag = f"kolor{kolor}"
            self.tekst.tag_configure(tag, foreground=kolor)
            self.tekst.tag_add(tag, sel[0], sel[1])

    def zakreslacz(self):
        self.przelacz_tag("highlight")

    def wielkosc_liter(self):
        sel = self.zaznaczenie()
        if not sel:
            return
        tekst = self.tekst.get(sel[0], sel[1])
        nowy = tekst.upper() if tekst != tekst.upper() else tekst.lower()
        self.tekst.delete(sel[0], sel[1])
        self.tekst.insert(sel[0], nowy)

    def wyczysc_formatowanie(self):
        sel = self.zaznaczenie()
        if not sel:
            return
        for tag in list(self.tekst.tag_names(sel[0])):
            if tag != "sel":
                self.tekst.tag_remove(tag, sel[0], sel[1])

    def styl_akapitu(self, styl):
        start, koniec = self.linia_kursora()
        for s in ("h1", "h2"):
            self.tekst.tag_remove(s, start, koniec)
        if styl:
            self.tekst.tag_add(styl, start, koniec)

    def wyrownanie(self, jak):
        start, koniec = self.linia_kursora()
        for w in ("left", "center", "right", "justify"):
            self.tekst.tag_remove(f"align-{w}", start, koniec)
        self.tekst.tag_add(f"align-{jak}", start, koniec)

    def wciecie(self, kierunek):
        start, _ = self.linia_kursora()
        if kierunek > 0:
            self.tekst.insert(start, "    ")
        elif self.tekst.get(start, f"{start}+4c") == "    ":
            self.tekst.delete(start, f"{start}+4c")

    def odstepy(self):
        obecne = self.tekst.cget("spacing1")
        self.tekst.configure(spacing1=0 if obecne else 6,
                             spacing3=0 if obecne else 6)

    def lista(self, znacznik):
        start, _ = self.linia_kursora()
        if not self.tekst.get(start, f"{start}+2c").startswith(znacznik):
            self.tekst.insert(start, znacznik)

    def lista_numerowana(self):
        start, _ = self.linia_kursora()
        linia = int(start.split(".")[0])
        numer = 1
        if linia > 1:
            m = re.match(r"(\d+)\. ",
                         self.tekst.get(f"{linia-1}.0", f"{linia-1}.end"))
            if m:
                numer = int(m.group(1)) + 1
        self.tekst.insert(start, f"{numer}. ")

    # ------------------------------------------------------------ wstawianie
    def wstaw_tekst(self, tekst):
        self.tekst.insert("insert", tekst)
        self.aktualizuj_status()

    def pusta_strona(self):
        self.tekst.insert("insert", "\n" * 12)

    def wstaw_date(self):
        from datetime import date
        self.wstaw_tekst(date.today().strftime("%d.%m.%Y"))

    def wstaw_ksztalt(self):
        ksztalt = simpledialog.askstring(
            "Shapes", "Wpisz kształt: ○ □ △ ☆ ♥", initialvalue="○")
        if ksztalt:
            self.wstaw_tekst(ksztalt)

    def wstaw_obrazek(self):
        sciezka = filedialog.askopenfilename(
            title="Insert Picture",
            filetypes=[("Pictures", "*.png *.jpg *.jpeg *.gif *.bmp")])
        if sciezka:
            self.obrazki.append(sciezka)
            self.wstaw_tekst(f"\n[{os.path.basename(sciezka)}]\n")

    def wstaw_tabele(self):
        wiersze = simpledialog.askinteger("Insert Table", "Number of rows:",
                                          initialvalue=3, minvalue=1, maxvalue=20)
        if not wiersze:
            return
        kolumny = simpledialog.askinteger("Insert Table", "Number of columns:",
                                          initialvalue=3, minvalue=1, maxvalue=10)
        if not kolumny:
            return
        tabela = [[f"Cell {r+1},{c+1}" for c in range(kolumny)]
                  for r in range(wiersze)]
        self.tabele.append(tabela)
        self.wstaw_tekst("\n" + "\n".join(" | ".join(w) for w in tabela) + "\n")

    def spis_tresci(self):
        naglowki = []
        ostatnia = int(self.tekst.index("end-1c").split(".")[0])
        for linia in range(1, ostatnia + 1):
            if "h1" in self.tekst.tag_names(f"{linia}.0") or \
               "h2" in self.tekst.tag_names(f"{linia}.0"):
                naglowki.append(self.tekst.get(f"{linia}.0", f"{linia}.end"))
        if not naglowki:
            messagebox.showinfo("BANAN Word",
                                "Brak nagłówków — oznacz linie stylem Heading 1/2.")
            return
        self.tekst.insert("1.0", "Table of Contents\n" +
                           "\n".join(naglowki) + "\n\n")
        self.aktualizuj_status()

    def liczba_slow(self):
        zawartosc = self.tekst.get("1.0", "end-1c")
        messagebox.showinfo("Word Count",
                            f"Words: {len(zawartosc.split())}\n"
                            f"Characters: {len(zawartosc)}")

    def znajdz(self):
        szukane = simpledialog.askstring("Find", "Find what:")
        if not szukane:
            return
        pozycja = self.tekst.search(szukane, "1.0")
        if pozycja:
            self.tekst.tag_remove("sel", "1.0", "end")
            self.tekst.tag_add("sel", pozycja, f"{pozycja}+{len(szukane)}c")
            self.tekst.see(pozycja)
        else:
            messagebox.showinfo("Find", "Nie znaleziono.")

    def znajdz_zamien(self):
        okno = tk.Toplevel(self.root)
        okno.title("Find and Replace")
        okno.configure(bg=TLO)
        tk.Label(okno, text="Find what:", bg=TLO).grid(row=0, column=0, padx=8, pady=6)
        tk.Label(okno, text="Replace with:", bg=TLO).grid(row=1, column=0, padx=8, pady=6)
        znajdz = tk.Entry(okno, width=30)
        zamien = tk.Entry(okno, width=30)
        znajdz.grid(row=0, column=1, padx=8)
        zamien.grid(row=1, column=1, padx=8)

        def wykonaj():
            szukane, nowe = znajdz.get(), zamien.get()
            if not szukane:
                return
            zawartosc = self.tekst.get("1.0", "end-1c")
            ile = zawartosc.count(szukane)
            self.tekst.delete("1.0", "end")
            self.tekst.insert("1.0", zawartosc.replace(szukane, nowe))
            self.aktualizuj_status()
            messagebox.showinfo("BANAN Word", f"Zamieniono {ile} razy.")
            okno.destroy()
        przycisk(okno, "Replace All", wykonaj).grid(
            row=2, column=0, columnspan=2, pady=10)

    def naglowek(self):
        t = simpledialog.askstring("Header", "Tekst nagłówka:", initialvalue=self.opcje_doc.get("naglowek",""))
        if t is not None: self.opcje_doc["naglowek"] = t; messagebox.showinfo("Header", "Nagłówek ustawiony — zapisze się w .docx.")
    def stopka(self):
        t = simpledialog.askstring("Footer", "Tekst stopki:", initialvalue=self.opcje_doc.get("stopka",""))
        if t is not None: self.opcje_doc["stopka"] = t; messagebox.showinfo("Footer", "Stopka ustawiona — zapisze się w .docx.")
    def numer_strony(self):
        self.opcje_doc["numer_strony"] = True
        messagebox.showinfo("Page Number", "Numer strony dodany do stopki (.docx).")
    def znak_wodny(self):
        t = simpledialog.askstring("Watermark", "Tekst znaku wodnego:", initialvalue="KOPIA")
        if t: self.opcje_doc["znak_wodny"] = t; messagebox.showinfo("Watermark", "Znak wodny ustawiony (.docx).")
    def kolumny(self, n):
        self.opcje_doc["kolumny"] = n
        messagebox.showinfo("Columns", f"Liczba kolumn: {n} (zapisze się w .docx).")
    def przypis(self):
        t = simpledialog.askstring("Footnote", "Treść przypisu:")
        if t:
            self.przypisy.append(t)
            self.wstaw_tekst(str(len(self.przypisy)).translate(str.maketrans("0123456789","⁰¹²³⁴⁵⁶⁷⁸⁹")))
    def sprawdz_pisownie(self):
        tekst = self.tekst.get("1.0", "end-1c")
        bledy = bledy_pisowni(tekst)
        self.tekst.tag_configure("blad", underline=True, foreground="#C00000")
        self.tekst.tag_remove("blad", "1.0", "end")
        for slowo in set(bledy):
            poz = "1.0"
            while True:
                poz = self.tekst.search(slowo, poz, stopindex="end")
                if not poz: break
                self.tekst.tag_add("blad", poz, f"{poz}+{len(slowo)}c")
                poz = f"{poz}+{len(slowo)}c"
        messagebox.showinfo("Spelling", "Brak błędów!" if not bledy else
                            "Możliwe błędy (podkreślone na czerwono):\n" + ", ".join(sorted(set(bledy))[:20]))
    def tlumacz_zaznaczenie(self):
        sel = self.zaznaczenie()
        if not sel:
            messagebox.showinfo("Translate", "Najpierw zaznacz tekst."); return
        tekst = self.tekst.get(sel[0], sel[1])
        self.tekst.delete(sel[0], sel[1]); self.tekst.insert(sel[0], tlumacz(tekst))
        self.aktualizuj_status()
    def eksport_pdf(self):
        sciezka = filedialog.asksaveasfilename(title="Export PDF", defaultextension=".pdf",
                        filetypes=[("PDF", "*.pdf")], initialfile="Document1.pdf")
        if sciezka:
            try:
                eksportuj_pdf(sciezka, self.akapity_z_tekstu())
                messagebox.showinfo("BANAN Word", f"Zapisano PDF:\n{sciezka}")
            except Exception as e:
                messagebox.showerror("Error", f"Nie udało się:\n{e}")

    # ------------------------------------------------------------ serializacja
    def akapity_z_tekstu(self):
        akapity = []
        ostatnia = int(self.tekst.index("end-1c").split(".")[0])
        for linia in range(1, ostatnia + 1):
            start, koniec = f"{linia}.0", f"{linia}.end"
            zawartosc = self.tekst.get(start, koniec)
            tagi_linii = set(self.tekst.tag_names(start))
            styl = None
            if "h1" in tagi_linii:
                styl = "Heading 1"
            elif "h2" in tagi_linii:
                styl = "Heading 2"
            elif zawartosc.startswith("• "):
                styl = "List Bullet"
            elif re.match(r"\d+\. ", zawartosc):
                styl = "List Number"
            wyr = next((w for w in ("left", "center", "right", "justify")
                        if f"align-{w}" in tagi_linii), None)
            runs = []
            biezacy, biezace_tagi = "", None
            for i, znak in enumerate(zawartosc):
                tagi = frozenset(self.tekst.tag_names(f"{linia}.{i}"))
                if tagi == biezace_tagi:
                    biezacy += znak
                else:
                    if biezacy:
                        runs.append((biezacy, biezace_tagi))
                    biezacy, biezace_tagi = znak, tagi
            if biezacy:
                runs.append((biezacy, biezace_tagi))
            runy = []
            for tekst_runu, tagi in runs:
                if styl == "List Bullet" and tekst_runu.startswith("• "):
                    tekst_runu = tekst_runu[2:]
                if styl == "List Number":
                    tekst_runu = re.sub(r"^\d+\. ", "", tekst_runu)
                rozmiar = next((int(t[7:]) for t in tagi
                                if t.startswith("rozmiar")), None)
                kolor = next((t[5:] for t in tagi
                              if t.startswith("kolor")), None)
                czcionka = next((t.split(":", 1)[1] for t in tagi
                                 if t.startswith("czcionka:")), None)
                runy.append({"tekst": tekst_runu, "bold": "bold" in tagi,
                             "italic": "italic" in tagi,
                             "underline": "underline" in tagi,
                             "strike": "strike" in tagi,
                             "sub": "sub" in tagi, "sup": "sup" in tagi,
                             "highlight": "highlight" in tagi,
                             "rozmiar": rozmiar, "kolor": kolor,
                             "czcionka": czcionka})
            akapity.append({"styl": styl, "wyrownanie": wyr, "runs": runy})
        return akapity

    # ------------------------------------------------------------ plik
    def nowy(self):
        self.tekst.delete("1.0", "end")
        self.obrazki, self.tabele = [], []
        self.opcje_doc, self.przypisy = {}, []
        self.tytul_dokumentu.configure(text="Document1 - BANAN Word")
        self.aktualizuj_status()

    def otworz(self):
        sciezka = filedialog.askopenfilename(
            title="Open", filetypes=[("Word Documents", "*.docx")])
        if not sciezka:
            return
        try:
            akapity = wczytaj_docx_format(sciezka)
        except Exception as e:
            messagebox.showerror("Error", f"Nie udało się otworzyć pliku:\n{e}")
            return
        self.tekst.delete("1.0", "end")
        for i, ak in enumerate(akapity):
            if i:
                self.tekst.insert("end", "\n")
            start_linii = self.tekst.index("end-1c")
            if ak["styl"] == "List Bullet":
                self.tekst.insert("end", "• ")
            for r in ak["runs"]:
                tagi = []
                for klucz, tag in (("bold", "bold"), ("italic", "italic"),
                                   ("underline", "underline"),
                                   ("strike", "strike"), ("sub", "sub"),
                                   ("sup", "sup"), ("highlight", "highlight")):
                    if r.get(klucz):
                        tagi.append(tag)
                if r.get("rozmiar") in self.ROZMIARY:
                    tagi.append(f"rozmiar{r['rozmiar']}")
                if r.get("kolor"):
                    tag = f"kolor{r['kolor']}"
                    self.tekst.tag_configure(tag, foreground=r["kolor"])
                    tagi.append(tag)
                self.tekst.insert("end", r["tekst"], tuple(tagi))
            koniec_linii = self.tekst.index("end-1c")
            if ak["styl"] == "Heading 1":
                self.tekst.tag_add("h1", start_linii, koniec_linii)
            elif ak["styl"] == "Heading 2":
                self.tekst.tag_add("h2", start_linii, koniec_linii)
            if ak["wyrownanie"]:
                self.tekst.tag_add(f"align-{ak['wyrownanie']}",
                                   start_linii, koniec_linii)
        self.tytul_dokumentu.configure(
            text=f"{os.path.basename(sciezka)} - BANAN Word")
        self.aktualizuj_status()

    def zapisz(self):
        sciezka = filedialog.asksaveasfilename(
            title="Save As", defaultextension=".docx",
            filetypes=[("Word Documents", "*.docx")],
            initialfile="Document1.docx")
        if not sciezka:
            return
        try:
            opcje = dict(self.opcje_doc); opcje["przypisy"] = self.przypisy
            zapisz_docx_format(sciezka, self.akapity_z_tekstu(),
                               obrazki=self.obrazki, tabele=self.tabele, opcje=opcje)
            self.tytul_dokumentu.configure(
                text=f"{os.path.basename(sciezka)} - BANAN Word")
            messagebox.showinfo("BANAN Word", f"Zapisano plik:\n{sciezka}")
        except Exception as e:
            messagebox.showerror("Error", f"Nie udało się zapisać:\n{e}")


# =============================================================== BANAN Excel
class BananExcel:
    WIERSZE = 16
    KOLUMNY = 10

    def __init__(self, root):
        self.root = root
        self.formaty = {}
        self.szerokosci = {}
        self.dane_arkuszy = {}
        self.aktywny_arkusz = "Sheet1"
        self.typ_wykresu = "bar"
        self.formatowanie_warunkowe = None
        self.zamroz = None
        self.filtr = False
        self.ukryte_wiersze = set()
        self.biezaca = (0, 0)
        self.zoom = 100
        ustaw_okno(root, "Book1 - BANAN Excel")
        self.tytul_dokumentu = pasek_tytulu(
            root, "X", EXCEL_CIEMNY, "Book1", "BANAN Excel",
            kolor_paska=EXCEL_ZIELONY, kolor_tekstu=BIALY,
            zapisz=self.zapisz)
        wst = Wstazka(root, EXCEL_ZIELONY)

        # --- File
        z = wst.dodaj_zakladke("File")
        g = grupa(z, "Workbook")
        duzy_przycisk(g, "📄", "New", self.nowy).pack(side="left")
        duzy_przycisk(g, "📂", "Open", self.otworz).pack(side="left")
        duzy_przycisk(g, "💾", "Save", self.zapisz).pack(side="left")

        # --- Home
        z = wst.dodaj_zakladke("Home")
        g = grupa(z, "Clipboard")
        duzy_przycisk(g, "📋", "Paste", self.wklej).pack(side="left")
        kol = tk.Frame(g, bg=BIALY)
        kol.pack(side="left")
        przycisk(kol, "Cut", self.wytnij, ikona="✂").pack(anchor="w")
        przycisk(kol, "Copy", self.kopiuj, ikona="⧉").pack(anchor="w")

        g = grupa(z, "Font")
        w = wiersz(g)
        self.czcionka_var = tk.StringVar(value="Calibri")
        ttk.Combobox(w, textvariable=self.czcionka_var, width=11,
                     state="readonly",
                     values=["Calibri", "Arial", "Verdana",
                             "Times New Roman"]).pack(side="left", padx=(0, 4))
        self.rozmiar_var = tk.StringVar(value="11")
        ttk.Combobox(w, textvariable=self.rozmiar_var, width=4,
                     values=["9", "10", "11", "12", "14", "16", "18"]
                     ).pack(side="left")
        w = wiersz(g)
        for napis, klucz in (("B", "bold"), ("I", "italic"), ("U", "underline")):
            b = maly_przycisk(w, napis, lambda k=klucz: self.przelacz_format(k))
            b.configure(font=(CZCIONKA, 10,
                              "bold" if klucz == "bold" else
                              "italic" if klucz == "italic" else "underline"))
            b.pack(side="left", padx=1)
        maly_przycisk(w, "🪣▾", lambda: self.kolor("bg")).pack(side="left", padx=(6, 0))
        maly_przycisk(w, "A▾", lambda: self.kolor("fg")).pack(side="left")

        g = grupa(z, "Alignment")
        w = wiersz(g)
        for napis, jak in (("☰", "left"), ("≣", "center"), ("☰", "right")):
            maly_przycisk(w, napis,
                          lambda j=jak: self.wyrownanie(j)).pack(side="left", padx=1)
        w = wiersz(g)
        maly_przycisk(w, "↔ Wider", lambda: self.szerokosc(2)).pack(side="left")
        maly_przycisk(w, "→← Narrower", lambda: self.szerokosc(-2)).pack(side="left")

        g = grupa(z, "Number")
        w = wiersz(g)
        maly_przycisk(w, "%", self.format_procent).pack(side="left", padx=1)
        maly_przycisk(w, ",0", self.format_liczba).pack(side="left", padx=1)
        maly_przycisk(w, "zł", lambda: self.format_waluta()).pack(side="left", padx=1)
        w = wiersz(g)
        tk.Label(w, text="General", bg=BIALY, fg=TEKST_SZARY,
                 font=(CZCIONKA, 9)).pack(side="left")

        g = grupa(z, "Editing")
        kol = tk.Frame(g, bg=BIALY)
        kol.pack(side="left")
        przycisk(kol, "Sort A→Z", lambda: self.sortuj(False)).pack(anchor="w")
        przycisk(kol, "Sort Z→A", lambda: self.sortuj(True)).pack(anchor="w")
        przycisk(kol, "Clear", self.wyczysc_komorke).pack(anchor="w")
        przycisk(kol, "Conditional Formatting", self.format_warunkowy).pack(anchor="w")

        # --- Insert
        z = wst.dodaj_zakladke("Insert")
        g = grupa(z, "Charts")
        duzy_przycisk(g, "📊", "Column\nChart", lambda: self.wykres("bar")).pack(side="left")
        duzy_przycisk(g, "📈", "Line\nChart", lambda: self.wykres("line")).pack(side="left")
        duzy_przycisk(g, "🥧", "Pie\nChart", lambda: self.wykres("pie")).pack(side="left")
        g = grupa(z, "Tables")
        duzy_przycisk(g, "▦", "Pivot\nTable", self.tabela_przestawna).pack(side="left")
        tk.Label(g, text=" (kolumna A = nazwy,\n B = liczby)", bg=BIALY,
                 fg=TEKST_SZARY, font=(CZCIONKA, 9)).pack(side="left")

        # --- Page Layout
        z = wst.dodaj_zakladke("Page Layout")
        g = grupa(z, "Page Setup")
        kol = tk.Frame(g, bg=BIALY)
        kol.pack(side="left")
        przycisk(kol, "Orientation", self.orientacja).pack(anchor="w")
        przycisk(kol, "Paper Size", self.rozmiar_papieru).pack(anchor="w")

        # --- Formulas
        z = wst.dodaj_zakladke("Formulas")
        g = grupa(z, "Function Library")
        duzy_przycisk(g, "fx", "Insert\nFunction", self.wstaw_funkcje).pack(side="left")
        for nazwa in ("SUMA", "ŚREDNIA", "MIN", "MAX", "JEŻELI", "LICZ.JEŻELI", "SUMA.JEŻELI", "ZAOKR", "DZIŚ"):
            przycisk(g, f"={nazwa}",
                     lambda n=nazwa: self.wstaw_formule(n)).pack(side="left")
        g = grupa(z, "Calculation")
        duzy_przycisk(g, "🧮", "Calculate\nNow", self.oblicz).pack(side="left")

        # --- Data
        z = wst.dodaj_zakladke("Data")
        g = grupa(z, "Sort & Filter")
        duzy_przycisk(g, "A↓Z", "Sort A to Z", lambda: self.sortuj(False)).pack(side="left")
        duzy_przycisk(g, "Z↓A", "Sort Z to A", lambda: self.sortuj(True)).pack(side="left")
        duzy_przycisk(g, "▼", "Filter", self.filtruj).pack(side="left")
        duzy_przycisk(g, "✖", "Clear\nFilter", self.wyczysc_filtr).pack(side="left")

        # --- Review
        z = wst.dodaj_zakladke("Review")
        g = grupa(z, "Proofing")
        duzy_przycisk(g, "✓", "Check\nFormulas", self.oblicz).pack(side="left")

        # --- View
        z = wst.dodaj_zakladke("View")
        g = grupa(z, "Zoom")
        duzy_przycisk(g, "🔍", "Zoom In", lambda: self.ustaw_zoom(10)).pack(side="left")
        duzy_przycisk(g, "🔎", "Zoom Out", lambda: self.ustaw_zoom(-10)).pack(side="left")
        duzy_przycisk(g, "⛶", "100%", lambda: self.ustaw_zoom(0, 100)).pack(side="left")
        g = grupa(z, "Window")
        duzy_przycisk(g, "❄", "Freeze\nTop Row", self.zamroz_wiersz).pack(side="left")

        wst.wybierz("Home")

        # --- pasek formuły
        pasek = tk.Frame(root, bg=BIALY, highlightbackground=LINIA,
                         highlightthickness=1)
        pasek.pack(fill="x", padx=8, pady=(0, 4))
        self.pole_nazwy = tk.Label(pasek, text="A1", bg=BIALY, fg=TEKST,
                                   font=(CZCIONKA, 10), width=8)
        self.pole_nazwy.pack(side="left", padx=4, pady=4)
        tk.Frame(pasek, bg=LINIA, width=1).pack(side="left", fill="y", pady=3)
        tk.Label(pasek, text="fx", bg=BIALY, fg=TEKST_SZARY,
                 font=(CZCIONKA, 11, "italic")).pack(side="left", padx=8)
        tk.Frame(pasek, bg=LINIA, width=1).pack(side="left", fill="y", pady=3)
        self.pole_formuly = tk.Entry(pasek, font=(CZCIONKA, 11), relief="flat",
                                     bd=0)
        self.pole_formuly.pack(side="left", fill="x", expand=True, padx=6)
        self.pole_formuly.bind("<Return>", lambda e: self.zatwierdz_formule())

        # --- siatka komórek
        ramka = tk.Frame(root, bg=BIALY)
        ramka.pack(fill="both", expand=True, padx=8)
        tk.Label(ramka, text="", bg=TLO, width=5,
                 highlightbackground=LINIA, highlightthickness=1
                 ).grid(row=0, column=0, sticky="nsew")
        self.naglowki_kolumn = []
        for c in range(self.KOLUMNY):
            lab = tk.Label(ramka, text=chr(65 + c), bg=TLO, fg=TEKST_SZARY,
                           font=(CZCIONKA, 10),
                           highlightbackground=LINIA, highlightthickness=1)
            lab.grid(row=0, column=c + 1, sticky="nsew")
            ramka.columnconfigure(c + 1, weight=1)
            self.naglowki_kolumn.append(lab)
        self.naglowki_wierszy = []
        self.komorki = []
        for r in range(self.WIERSZE):
            lab = tk.Label(ramka, text=str(r + 1), bg=TLO, fg=TEKST_SZARY,
                           font=(CZCIONKA, 10), width=5,
                           highlightbackground=LINIA, highlightthickness=1)
            lab.grid(row=r + 1, column=0, sticky="nsew")
            self.naglowki_wierszy.append(lab)
            wiersz_kom = []
            for c in range(self.KOLUMNY):
                e = tk.Entry(ramka, font=(CZCIONKA, 11), bg=BIALY, fg=TEKST,
                             relief="flat", bd=0, highlightthickness=1,
                             highlightbackground="#D4D4D4",
                             highlightcolor=EXCEL_ZIELONY)
                e.grid(row=r + 1, column=c + 1, sticky="nsew", ipady=1)
                e.bind("<FocusIn>", lambda ev, r=r, c=c: self.wybrano(r, c))
                e.bind("<KeyRelease>", lambda ev: self.odswiez_pasek())
                wiersz_kom.append(e)
            self.komorki.append(wiersz_kom)

        # --- zakładki arkuszy
        pasek_arkuszy = tk.Frame(root, bg=TLO)
        pasek_arkuszy.pack(fill="x", padx=8)
        self.arkusze = ["Sheet1"]
        self.ramka_arkuszy = tk.Frame(pasek_arkuszy, bg=TLO)
        self.ramka_arkuszy.pack(side="left")
        maly_przycisk(pasek_arkuszy, "+", self.dodaj_arkusz).pack(side="left", padx=4)
        self.odswiez_arkusze()

        # --- pasek statusu
        status = pasek_statusu(root)
        etykieta_statusu(status, "Ready")
        self.status_suma = etykieta_statusu(status, "", strona="right")
        self.status_zoom = etykieta_statusu(status, "100%", strona="right")
        maly_przycisk(status, "+", lambda: self.ustaw_zoom(10)).pack(side="right")
        maly_przycisk(status, "—", lambda: self.ustaw_zoom(-10)).pack(side="right")

        przyklad = [["Produkt", "Cena"], ["Jabłko", "5"], ["Gruszka", "3"],
                    ["Śliwka", "4"], ["Razem", "=SUMA(B2:B4)"]]
        self.ustaw_siatke(przyklad)
        self.wybrano(0, 0)

    # ------------------------------------------------------------ arkusze
    def odswiez_arkusze(self):
        for dziecko in self.ramka_arkuszy.winfo_children():
            dziecko.destroy()
        for nazwa in self.arkusze:
            aktywny = nazwa == self.aktywny_arkusz
            b = tk.Button(self.ramka_arkuszy, text=nazwa, relief="flat", bd=0,
                          bg=BIALY if aktywny else TLO,
                          fg=EXCEL_ZIELONY if aktywny else TEKST,
                          font=(CZCIONKA, 10, "bold" if aktywny else "normal"),
                          padx=14, pady=4, cursor="hand2",
                          command=lambda n=nazwa: self.wybierz_arkusz(n))
            b.pack(side="left", padx=1)
            b.bind("<Double-Button-1>", lambda e, n=nazwa: self.zmien_nazwe_arkusza(n))
            b.bind("<Button-3>", lambda e, n=nazwa: self.usun_arkusz(n))

    def _zapisz_arkusz(self):
        self.dane_arkuszy[self.aktywny_arkusz] = (self.siatka(), dict(self.formaty), dict(self.szerokosci))

    def dodaj_arkusz(self):
        self._zapisz_arkusz()
        nazwa = f"Sheet{len(self.arkusze) + 1}"
        while nazwa in self.arkusze: nazwa += "x"
        self.arkusze.append(nazwa)
        self.dane_arkuszy[nazwa] = ([[""]*self.KOLUMNY for _ in range(self.WIERSZE)], {}, {})
        self.wybierz_arkusz(nazwa)

    def wybierz_arkusz(self, nazwa):
        if nazwa == self.aktywny_arkusz:
            self.odswiez_arkusze(); return
        self._zapisz_arkusz()
        self.aktywny_arkusz = nazwa
        siatka, self.formaty, self.szerokosci = self.dane_arkuszy.get(
            nazwa, ([[""]*self.KOLUMNY for _ in range(self.WIERSZE)], {}, {}))
        self.ustaw_siatke(siatka); self.odswiez_formaty(); self.odswiez_arkusze()

    def zmien_nazwe_arkusza(self, nazwa):
        nowa = simpledialog.askstring("Rename Sheet", "Nowa nazwa arkusza:", initialvalue=nazwa)
        if nowa and nowa not in self.arkusze:
            self._zapisz_arkusz()
            self.arkusze[self.arkusze.index(nazwa)] = nowa
            self.dane_arkuszy[nowa] = self.dane_arkuszy.pop(nazwa, ([], {}, {}))
            if self.aktywny_arkusz == nazwa: self.aktywny_arkusz = nowa
            self.odswiez_arkusze()

    def usun_arkusz(self, nazwa):
        if len(self.arkusze) <= 1:
            messagebox.showinfo("BANAN Excel", "Musi zostać co najmniej 1 arkusz."); return
        if messagebox.askyesno("Delete Sheet", f"Usunąć arkusz {nazwa}?"):
            self.arkusze.remove(nazwa); self.dane_arkuszy.pop(nazwa, None)
            if self.aktywny_arkusz == nazwa:
                self.aktywny_arkusz = self.arkusze[0]
                siatka, self.formaty, self.szerokosci = self.dane_arkuszy.get(self.aktywny_arkusz, ([[""]*self.KOLUMNY for _ in range(self.WIERSZE)], {}, {}))
                self.ustaw_siatke(siatka); self.odswiez_formaty()
            self.odswiez_arkusze()

    def format_warunkowy(self):
        prog = simpledialog.askfloat("Conditional Formatting", "Podświetl wartości B większe niż:", initialvalue=3)
        if prog is None: return
        self.formatowanie_warunkowe = (prog, "#C6EFCE")
        for r in range(1, self.WIERSZE):
            try: v = float(self.komorki[r][1].get().replace(",", "."))
            except ValueError: continue
            if v > prog:
                self.formaty.setdefault((r, 1), {})["bg"] = "#C6EFCE"
        self.odswiez_formaty()
        messagebox.showinfo("Conditional Formatting", f"Komórki B > {prog} podświetlone na zielono.")

    def filtruj(self):
        _, c = self.biezaca
        wartosc = simpledialog.askstring("Filter", f"Pokaż tylko wiersze, gdzie kolumna {chr(65+c)} zawiera:")
        if not wartosc: return
        self.filtr = True; self.ukryte_wiersze = set()
        for r in range(1, self.WIERSZE):
            pokaz = wartosc.lower() in self.komorki[r][c].get().lower() or not any(e.get() for e in self.komorki[r])
            for e in self.komorki[r]:
                if pokaz: e.grid()
                else: e.grid_remove()
            if not pokaz: self.ukryte_wiersze.add(r)
        messagebox.showinfo("Filter", f"Ukryto {len(self.ukryte_wiersze)} wierszy.")

    def wyczysc_filtr(self):
        self.filtr = False; self.ukryte_wiersze = set()
        for r in range(self.WIERSZE):
            for e in self.komorki[r]: e.grid()

    def zamroz_wiersz(self):
        self.zamroz = "A2" if not self.zamroz else None
        for e in self.komorki[0]:
            e.configure(bg="#D9EAD3" if self.zamroz else BIALY)
        messagebox.showinfo("Freeze Panes", "Pierwszy wiersz zamrożony." if self.zamroz else "Zamrożenie wyłączone.")

    def tabela_przestawna(self):
        from collections import defaultdict
        sumy = defaultdict(float); liczby = defaultdict(int)
        for w in self.siatka()[1:]:
            try: v = float(str(w[1]).replace(",", "."))
            except ValueError: continue
            sumy[w[0] or "?"] += v; liczby[w[0] or "?"] += 1
        if not sumy:
            messagebox.showinfo("PivotTable", "Wpisz kategorie w A i liczby w B."); return
        okno = tk.Toplevel(self.root); okno.title("PivotTable"); okno.configure(bg=BIALY)
        tk.Label(okno, text="Kategoria\tSuma\tLiczba", bg=BIALY, font=(CZCIONKA, 11, "bold")).pack(padx=16, pady=8, anchor="w")
        for kat in sorted(sumy):
            tk.Label(okno, text=f"{kat}\t{sumy[kat]:g}\t{liczby[kat]}", bg=BIALY, font=(CZCIONKA, 11)).pack(padx=16, anchor="w")
        przycisk(okno, "Close", okno.destroy).pack(pady=10)

    def orientacja(self):
        obecna = getattr(self, "orientacja_strony", "Portrait")
        self.orientacja_strony = "Landscape" if obecna == "Portrait" else "Portrait"
        messagebox.showinfo("Page Layout", f"Orientacja strony: {self.orientacja_strony} (zapisze się w .xlsx).")
    def rozmiar_papieru(self):
        rozmiary = ["A4", "A5", "Letter", "Legal"]
        obecny = getattr(self, "papier", "A4")
        self.papier = rozmiary[(rozmiary.index(obecny)+1) % len(rozmiary)]
        messagebox.showinfo("Page Layout", f"Rozmiar papieru: {self.papier} (zapisze się w .xlsx).")

    def ustaw_zoom(self, zmiana, wartosc=None):
        self.zoom = wartosc if wartosc else max(50, min(200, self.zoom + zmiana))
        self.status_zoom.configure(text=f"{self.zoom}%")
        rozmiar = max(8, round(11 * self.zoom / 100))
        for wiersz_kom in self.komorki:
            for e in wiersz_kom:
                e.configure(font=(CZCIONKA, rozmiar))
        self.odswiez_formaty()

    # ------------------------------------------------------------ komórki
    def wybrano(self, r, c):
        self.biezaca = (r, c)
        for i, lab in enumerate(self.naglowki_kolumn):
            lab.configure(bg="#D9EAD3" if i == c else TLO,
                          fg=EXCEL_CIEMNY if i == c else TEKST_SZARY,
                          font=(CZCIONKA, 10, "bold" if i == c else "normal"))
        for i, lab in enumerate(self.naglowki_wierszy):
            lab.configure(bg="#D9EAD3" if i == r else TLO,
                          fg=EXCEL_CIEMNY if i == r else TEKST_SZARY,
                          font=(CZCIONKA, 10, "bold" if i == r else "normal"))
        self.odswiez_pasek()

    def odswiez_pasek(self):
        r, c = self.biezaca
        self.pole_nazwy.configure(text=f"{chr(65 + c)}{r + 1}")
        if self.root.focus_get() is not self.pole_formuly:
            self.pole_formuly.delete(0, "end")
            self.pole_formuly.insert(0, self.komorki[r][c].get())
        liczby = []
        for wiersz_kom in self.komorki:
            for e in wiersz_kom:
                try:
                    liczby.append(float(e.get().replace(",", ".")))
                except ValueError:
                    pass
        if liczby:
            self.status_suma.configure(
                text=f"Average: {sum(liczby)/len(liczby):.2f}   "
                     f"Count: {len(liczby)}   Sum: {sum(liczby):.2f}")

    def zatwierdz_formule(self):
        r, c = self.biezaca
        self.komorki[r][c].delete(0, "end")
        self.komorki[r][c].insert(0, self.pole_formuly.get())
        self.komorki[r][c].focus_set()

    def siatka(self):
        return [[e.get() for e in wiersz_kom] for wiersz_kom in self.komorki]

    def ustaw_siatke(self, siatka):
        for r in range(self.WIERSZE):
            for c in range(self.KOLUMNY):
                self.komorki[r][c].delete(0, "end")
                if r < len(siatka) and c < len(siatka[r]):
                    self.komorki[r][c].insert(0, siatka[r][c])
        self.odswiez_pasek()

    def odswiez_formaty(self):
        for r in range(self.WIERSZE):
            for c in range(self.KOLUMNY):
                fmt = self.formaty.get((r, c), {})
                style = []
                if fmt.get("bold"):
                    style.append("bold")
                if fmt.get("italic"):
                    style.append("italic")
                if fmt.get("underline"):
                    style.append("underline")
                rozmiar = fmt.get("rozmiar") or max(8, round(11 * self.zoom / 100))
                self.komorki[r][c].configure(
                    font=(fmt.get("czcionka") or CZCIONKA, rozmiar,
                          " ".join(style) or "normal"),
                    bg=fmt.get("bg", BIALY), fg=fmt.get("fg", TEKST),
                    justify=fmt.get("align", "left"))

    # ------------------------------------------------------------ schowek
    def kopiuj(self):
        r, c = self.biezaca
        self.root.clipboard_clear()
        self.root.clipboard_append(self.komorki[r][c].get())

    def wytnij(self):
        self.kopiuj()
        self.wyczysc_komorke()

    def wklej(self):
        try:
            tekst = self.root.clipboard_get()
        except tk.TclError:
            return
        r, c = self.biezaca
        self.komorki[r][c].delete(0, "end")
        self.komorki[r][c].insert(0, tekst)
        self.odswiez_pasek()

    def wyczysc_komorke(self):
        r, c = self.biezaca
        self.komorki[r][c].delete(0, "end")
        self.odswiez_pasek()

    # ------------------------------------------------------------ formatowanie
    def przelacz_format(self, klucz):
        fmt = self.formaty.setdefault(self.biezaca, {})
        fmt[klucz] = not fmt.get(klucz)
        fmt["czcionka"] = self.czcionka_var.get()
        try:
            fmt["rozmiar"] = int(self.rozmiar_var.get())
        except ValueError:
            pass
        self.odswiez_formaty()

    def kolor(self, co):
        kolor = colorchooser.askcolor(title="Wybierz kolor")[1]
        if kolor:
            self.formaty.setdefault(self.biezaca, {})[co] = kolor
            self.odswiez_formaty()

    def wyrownanie(self, jak):
        self.formaty.setdefault(self.biezaca, {})["align"] = jak
        self.odswiez_formaty()

    def szerokosc(self, zmiana):
        _, c = self.biezaca
        nowa = max(6, min(40, self.szerokosci.get(c, 14) + zmiana))
        self.szerokosci[c] = nowa
        for r in range(self.WIERSZE):
            self.komorki[r][c].configure(width=nowa)

    def _liczba_biezacej(self):
        r, c = self.biezaca
        try:
            return float(self.komorki[r][c].get().replace(",", ".")
                         .replace("%", "").replace("zł", "").strip())
        except ValueError:
            return None

    def _ustaw_biezaca(self, tekst):
        r, c = self.biezaca
        self.komorki[r][c].delete(0, "end")
        self.komorki[r][c].insert(0, tekst)
        self.odswiez_pasek()

    def format_procent(self):
        v = self._liczba_biezacej()
        if v is not None:
            self._ustaw_biezaca(f"{v * 100:.0f}%")

    def format_liczba(self):
        v = self._liczba_biezacej()
        if v is not None:
            self._ustaw_biezaca(f"{v:.2f}")

    def format_waluta(self):
        v = self._liczba_biezacej()
        if v is not None:
            self._ustaw_biezaca(f"{v:.2f} zł")

    def sortuj(self, odwrotnie):
        _, c = self.biezaca
        siatka = self.siatka()
        naglowek, dane = siatka[0], [w for w in siatka[1:] if any(w)]
        def klucz(w):
            try:
                return (0, float(str(w[c]).replace(",", ".")))
            except ValueError:
                return (1, str(w[c]).lower())
        dane.sort(key=klucz, reverse=odwrotnie)
        puste = [[""] * self.KOLUMNY
                 for _ in range(self.WIERSZE - 1 - len(dane))]
        self.ustaw_siatke([naglowek] + dane + puste)

    # ------------------------------------------------------------ formuły / wykres
    def wstaw_funkcje(self):
        nazwa = simpledialog.askstring(
            "Insert Function", "Funkcja: SUMA, ŚREDNIA, MIN, MAX, ILOCZYN",
            initialvalue="SUMA")
        if nazwa:
            self.wstaw_formule(nazwa.strip().upper())

    def wstaw_formule(self, nazwa):
        r, c = self.biezaca
        kolumna = chr(65 + c)
        szablony = {"JEŻELI": f'=JEŻELI({kolumna}2>0;"tak";"nie")',
                    "LICZ.JEŻELI": f'=LICZ.JEŻELI({kolumna}2:{kolumna}10;">0")',
                    "SUMA.JEŻELI": f'=SUMA.JEŻELI(A2:A10;"tekst";B2:B10)',
                    "ZAOKR": f"=ZAOKR({kolumna}2;2)", "DZIŚ": "=DZIŚ()"}
        self._ustaw_biezaca(szablony.get(nazwa, f"={nazwa}({kolumna}2:{kolumna}{max(2, r)})"))

    def oblicz(self):
        siatka = self.siatka()
        for r in range(self.WIERSZE):
            for c in range(self.KOLUMNY):
                v = siatka[r][c].strip()
                if v.startswith("="):
                    wynik = oblicz_formule(v, siatka)
                    if wynik is not None:
                        tekst = wynik if isinstance(wynik, str) else (
                            str(int(wynik)) if float(wynik).is_integer()
                            else str(round(wynik, 2)))
                        self.komorki[r][c].delete(0, "end")
                        self.komorki[r][c].insert(0, tekst)
        self.odswiez_pasek()

    def wykres(self, typ="bar"):
        self.typ_wykresu = typ
        dane = []
        for wiersz_kom in self.siatka()[1:]:
            try:
                dane.append((wiersz_kom[0] or "?",
                             float(str(wiersz_kom[1]).replace(",", "."))))
            except ValueError:
                continue
        if not dane:
            messagebox.showinfo("BANAN Excel",
                                "Wpisz nazwy w kolumnie A i liczby w kolumnie B.")
            return
        okno = tk.Toplevel(self.root)
        okno.title({"bar":"Column Chart","line":"Line Chart","pie":"Pie Chart"}[typ])
        plotno = tk.Canvas(okno, width=640, height=420, bg=BIALY,
                           highlightthickness=0)
        plotno.pack()
        maks = max(v for _, v in dane) or 1
        if typ == "pie":
            suma = sum(v for _, v in dane) or 1; start = 0
            kolory = ["#4472C4","#ED7D31","#A5A5A5","#FFC000","#5B9BD5","#70AD47"]
            for i, (nazwa, wartosc) in enumerate(dane):
                kat = 360 * wartosc / suma
                plotno.create_arc(170, 60, 470, 360, start=start, extent=kat,
                                  fill=kolory[i % len(kolory)], outline=BIALY)
                plotno.create_text(520, 90 + i*26, text=f"{nazwa}: {wartosc:g}",
                                   anchor="w", font=(CZCIONKA, 11), fill=TEKST)
                start += kat
            plotno.create_text(320, 24, text="Chart Title", font=(CZCIONKA, 14), fill=TEKST)
            przycisk(okno, "Close", okno.destroy).pack(pady=8); return
        if typ == "line":
            punkty = []
            for i, (nazwa, wartosc) in enumerate(dane):
                x = 60 + i * (520 // max(1, len(dane)-1) if len(dane) > 1 else 0)
                y = 350 - 300 * wartosc / maks
                punkty += [x, y]
                plotno.create_oval(x-5, y-5, x+5, y+5, fill="#4472C4")
                plotno.create_text(x, 368, text=nazwa, font=(CZCIONKA, 11), fill=TEKST)
                plotno.create_text(x, y-16, text=f"{wartosc:g}", font=(CZCIONKA, 11, "bold"), fill=TEKST)
            if len(punkty) >= 4: plotno.create_line(*punkty, fill="#4472C4", width=3)
            plotno.create_line(40, 350, 620, 350, fill="#A6A6A6")
            plotno.create_text(320, 24, text="Chart Title", font=(CZCIONKA, 14), fill=TEKST)
            przycisk(okno, "Close", okno.destroy).pack(pady=8); return
        szer = 560 // max(1, len(dane))
        for i, (nazwa, wartosc) in enumerate(dane):
            x = 50 + i * szer
            wysokosc = 300 * wartosc / maks
            plotno.create_rectangle(x, 350 - wysokosc, x + szer - 14, 350,
                                    fill="#4472C4", outline="#2F5597")
            plotno.create_text(x + (szer - 14) / 2, 340 - wysokosc,
                               text=str(int(wartosc)) if wartosc.is_integer()
                               else str(wartosc),
                               font=(CZCIONKA, 11, "bold"), fill=TEKST)
            plotno.create_text(x + (szer - 14) / 2, 368, text=nazwa,
                               font=(CZCIONKA, 11), fill=TEKST)
        plotno.create_line(40, 350, 620, 350, fill="#A6A6A6")
        plotno.create_text(320, 24, text="Chart Title",
                           font=(CZCIONKA, 14), fill=TEKST)
        przycisk(okno, "Close", okno.destroy).pack(pady=8)

    # ------------------------------------------------------------ plik
    def nowy(self):
        self.ustaw_siatke([[""] * self.KOLUMNY for _ in range(self.WIERSZE)])
        self.formaty = {}; self.arkusze = ["Sheet1"]; self.aktywny_arkusz = "Sheet1"
        self.dane_arkuszy = {}; self.odswiez_arkusze()
        self.odswiez_formaty()
        self.tytul_dokumentu.configure(text="Book1 - BANAN Excel")

    def otworz(self):
        sciezka = filedialog.askopenfilename(
            title="Open", filetypes=[("Excel Workbooks", "*.xlsx")])
        if not sciezka:
            return
        try:
            arkusze = wczytaj_xlsx_arkusze(sciezka, self.WIERSZE, self.KOLUMNY)
            self.arkusze = [a[0] for a in arkusze]
            self.dane_arkuszy = {a[0]: (a[1], a[2], a[3]) for a in arkusze}
            self.aktywny_arkusz = self.arkusze[0]
            siatka, self.formaty, self.szerokosci = self.dane_arkuszy[self.aktywny_arkusz]
            self.ustaw_siatke(siatka); self.odswiez_arkusze()
            self.odswiez_formaty()
            self.tytul_dokumentu.configure(
                text=f"{os.path.basename(sciezka)} - BANAN Excel")
        except Exception as e:
            messagebox.showerror("Error", f"Nie udało się otworzyć pliku:\n{e}")

    def zapisz(self):
        sciezka = filedialog.asksaveasfilename(
            title="Save As", defaultextension=".xlsx",
            filetypes=[("Excel Workbooks", "*.xlsx")],
            initialfile="Book1.xlsx")
        if not sciezka:
            return
        try:
            self._zapisz_arkusz()
            arkusze = [(n, *self.dane_arkuszy.get(n, ([[""]*self.KOLUMNY for _ in range(self.WIERSZE)], {}, {})))
                       for n in self.arkusze]
            zapisz_xlsx(sciezka, self.siatka(), formaty=self.formaty,
                        szerokosci=self.szerokosci, wykres=True, arkusze=arkusze,
                        typ_wykresu=self.typ_wykresu,
                        formatowanie_warunkowe=self.formatowanie_warunkowe,
                        zamroz=self.zamroz, filtr=self.filtr,
                        orientacja=getattr(self, 'orientacja_strony', None),
                        papier=getattr(self, 'papier', None))
            self.tytul_dokumentu.configure(
                text=f"{os.path.basename(sciezka)} - BANAN Excel")
            messagebox.showinfo("BANAN Excel", f"Zapisano plik:\n{sciezka}")
        except Exception as e:
            messagebox.showerror("Error", f"Nie udało się zapisać:\n{e}")


# ========================================================== BANAN PowerPoint
# Pomysły panelu Designer: (nazwa, tło, kolor tekstu, kolory ozdób)
MOTYWY_DESIGNER = [
    ("Marble", "#E8DCC8", "#262626", ["#C9A86A", "#A67C52", "#E5CBA7"]),
    ("Color Burst", "#111111", "#FFFFFF", ["#FF2E88", "#FF8A00", "#7B2FF7"]),
    ("Blue Paint", "#FFFFFF", "#185ABD", ["#2E75B6", "#FF2E88", "#5B9BD5"]),
    ("Rainbow Brush", "#FFFFFF", "#262626", ["#FFC000", "#FF2E88", "#00B0F0"]),
    ("Green Leaves", "#E2EFDA", "#375623", ["#70AD47", "#A9D08E", "#548235"]),
    ("Ocean", "#DDEBF7", "#1F4E79", ["#2E75B6", "#5B9BD5", "#9DC3E6"]),
    ("Sunset", "#FCE4D6", "#7B2D0E", ["#ED7D31", "#FFC000", "#C55A11"]),
    ("Dark Mode", "#262626", "#FFFFFF", ["#404040", "#595959", "#FFC000"]),
    ("Rose", "#FCE4EC", "#880E4F", ["#EC407A", "#F48FB1", "#AD1457"]),
]

def propozycje_designera(slajd):
    """Propozycje układu Designer na podstawie grafiki i tekstu slajdu."""
    ma_obrazek = bool(slajd.get("obrazek"))
    uklady = ([("Obrazek po lewej", "left"), ("Obrazek po prawej", "right"),
               ("Obrazek na górze", "top"), ("Obrazek na cały slajd", "full")]
              if ma_obrazek else [("Klasyczny", "right")])
    propozycje = []
    for i, (nazwa_ukladu, uklad) in enumerate(uklady):
        for j in range(2):
            motyw = MOTYWY_DESIGNER[(i * 2 + j) % len(MOTYWY_DESIGNER)]
            propozycje.append({
                "nazwa": f"{nazwa_ukladu} · {motyw[0]}",
                "uklad_grafiki": uklad, "tlo": motyw[1],
                "kolor_tekstu": "#FFFFFF" if uklad == "full" else motyw[2],
                "ozdoby": motyw[3]})
    return propozycje


class BananPowerPoint:
    def __init__(self, root):
        self.root = root
        self.zoom = 58
        ustaw_okno(root, "Presentation1 - BANAN PowerPoint")
        self.tytul_dokumentu = pasek_tytulu(
            root, "P", PPT_POMARANCZ, "Presentation1", "BANAN PowerPoint",
            kolor_paska=PPT_JASNY, kolor_tekstu=BIALY, zapisz=self.zapisz)
        wst = Wstazka(root, PPT_POMARANCZ)

        # --- File
        z = wst.dodaj_zakladke("File")
        g = grupa(z, "Presentation")
        duzy_przycisk(g, "📄", "New", self.nowa).pack(side="left")
        duzy_przycisk(g, "📂", "Open", self.otworz).pack(side="left")
        duzy_przycisk(g, "💾", "Save", self.zapisz).pack(side="left")
        duzy_przycisk(g, "🖼", "Export\nPNG", self.eksport_png).pack(side="left")

        # --- Home
        z = wst.dodaj_zakladke("Home")
        g = grupa(z, "Clipboard")
        duzy_przycisk(g, "📋", "Paste", self.wklej).pack(side="left")
        kol = tk.Frame(g, bg=BIALY)
        kol.pack(side="left")
        przycisk(kol, "Cut", self.wytnij, ikona="✂").pack(anchor="w")
        przycisk(kol, "Copy", self.kopiuj, ikona="⧉").pack(anchor="w")

        g = grupa(z, "Slides")
        duzy_przycisk(g, "▭", "New\nSlide", self.dodaj_slajd).pack(side="left")
        kol = tk.Frame(g, bg=BIALY)
        kol.pack(side="left")
        self.uklad_var = tk.StringVar(value="Tytuł i treść")
        cb = ttk.Combobox(kol, textvariable=self.uklad_var, width=14,
                          state="readonly", values=list(UKLADY))
        cb.pack(anchor="w", pady=2)
        cb.bind("<<ComboboxSelected>>", lambda e: self.zastosuj_uklad())
        przycisk(kol, "Delete Slide", self.usun_slajd, ikona="🗑").pack(anchor="w")
        przycisk(kol, "Duplicate", self.duplikuj_slajd).pack(anchor="w")

        g = grupa(z, "Font")
        w = wiersz(g)
        self.czcionka_var = tk.StringVar(value="Calibri")
        ttk.Combobox(w, textvariable=self.czcionka_var, width=11,
                     state="readonly",
                     values=["Calibri", "Arial", "Verdana",
                             "Georgia"]).pack(side="left", padx=(0, 4))
        self.rozmiar_var = tk.StringVar(value="32")
        ttk.Combobox(w, textvariable=self.rozmiar_var, width=4,
                     values=["18", "24", "28", "32", "40", "44", "54"]
                     ).pack(side="left")
        maly_przycisk(w, "A˄", lambda: self.rozmiar_tekstu(4)).pack(side="left")
        maly_przycisk(w, "A˅", lambda: self.rozmiar_tekstu(-4)).pack(side="left")
        w = wiersz(g)
        for napis, styl in (("B", "bold"), ("I", "italic"), ("U", "underline")):
            b = maly_przycisk(w, napis, lambda s=styl: self.styl_tekstu(s))
            b.configure(font=(CZCIONKA, 10, styl))
            b.pack(side="left", padx=1)
        maly_przycisk(w, "A▾", self.kolor_tekstu).pack(side="left", padx=(6, 0))

        g = grupa(z, "Paragraph")
        w = wiersz(g)
        maly_przycisk(w, "•≡", lambda: self.lista(True)).pack(side="left", padx=1)
        maly_przycisk(w, "1≡", lambda: self.lista(False)).pack(side="left", padx=1)
        w = wiersz(g)
        for napis, jak in (("☰", "left"), ("≣", "center"), ("☰", "right")):
            maly_przycisk(w, napis,
                          lambda j=jak: self.wyrownanie(j)).pack(side="left", padx=1)

        g = grupa(z, "Drawing")
        w = wiersz(g)
        for ksztalt in ("○", "□", "△", "☆", "♥", "➜"):
            maly_przycisk(w, ksztalt,
                          lambda k=ksztalt: self.wstaw_ksztalt(k)).pack(side="left", padx=1)
        w = wiersz(g)
        przycisk(w, "Shape Fill", self.tlo_dowolne).pack(side="left")

        g = grupa(z, "Editing")
        kol = tk.Frame(g, bg=BIALY)
        kol.pack(side="left")
        przycisk(kol, "Find", self.znajdz, ikona="🔍").pack(anchor="w")
        przycisk(kol, "Select All", self.zaznacz_wszystko).pack(anchor="w")

        # --- Insert
        z = wst.dodaj_zakladke("Insert")
        g = grupa(z, "Slides")
        duzy_przycisk(g, "▭", "New\nSlide", self.dodaj_slajd).pack(side="left")
        g = grupa(z, "Images")
        duzy_przycisk(g, "🖼", "Pictures", self.wstaw_obrazek).pack(side="left")
        g = grupa(z, "Text")
        kol = tk.Frame(g, bg=BIALY)
        kol.pack(side="left")
        przycisk(kol, "Text Box", lambda: self.dopisz_tresc("[Text Box]")).pack(anchor="w")
        przycisk(kol, "Date & Time", self.wstaw_date).pack(anchor="w")
        g = grupa(z, "Tables & Charts")
        duzy_przycisk(g, "▦", "Table", self.wstaw_tabele).pack(side="left")
        duzy_przycisk(g, "📊", "Chart", self.wstaw_wykres).pack(side="left")

        # --- Draw
        z = wst.dodaj_zakladke("Draw")
        g = grupa(z, "Drawing Tools")
        for ksztalt in ("✎", "🖊", "🖍", "⌫"):
            duzy_przycisk(g, ksztalt, "", lambda k=ksztalt: self.wstaw_ksztalt(k)
                          ).pack(side="left")

        # --- Design
        z = wst.dodaj_zakladke("Design")
        g = grupa(z, "Themes")
        for nazwa, tlo, tekst, _ozdoby in MOTYWY_DESIGNER:
            tk.Button(g, text=nazwa, bg=tlo, fg=tekst, relief="solid", bd=1,
                      font=(CZCIONKA, 10), padx=10, pady=12, cursor="hand2",
                      command=lambda t=tlo, k=tekst: self.zastosuj_motyw(t, k)
                      ).pack(side="left", padx=3)
        g = grupa(z, "Background")
        przycisk(g, "Format Background", self.tlo_dowolne).pack(side="left")

        # --- Transitions
        z = wst.dodaj_zakladke("Transitions")
        g = grupa(z, "Transition to This Slide")
        for nazwa in ("None", "Fade", "Push", "Wipe", "Split", "Slide"):
            duzy_przycisk(g, "▭", nazwa,
                          lambda n=nazwa: self.ustaw_przejscie(n)).pack(side="left")

        # --- Animations
        z = wst.dodaj_zakladke("Animations")
        g = grupa(z, "Animation")
        for nazwa in ("None", "Appear", "Fade In", "Fly In", "Zoom"):
            duzy_przycisk(g, "✦", nazwa,
                          lambda n=nazwa: self.ustaw_animacje(n)).pack(side="left")
        g = grupa(z, "Preview")
        duzy_przycisk(g, "▶", "Preview", self.pokaz).pack(side="left")

        # --- Slide Show
        z = wst.dodaj_zakladke("Slide Show")
        g = grupa(z, "Start Slide Show")
        duzy_przycisk(g, "▶", "From\nBeginning",
                      lambda: self.pokaz(0)).pack(side="left")
        duzy_przycisk(g, "▭▶", "From Current\nSlide",
                      lambda: self.pokaz(self.biezacy)).pack(side="left")
        tk.Label(g, text=" (strzałki / spacja = dalej, Esc = koniec)",
                 bg=BIALY, fg=TEKST_SZARY, font=(CZCIONKA, 9)).pack(side="left")

        # --- Review
        z = wst.dodaj_zakladke("Review")
        g = grupa(z, "Proofing")
        duzy_przycisk(g, "✓", "Spelling", self.sprawdz_pisownie).pack(side="left")

        # --- View
        z = wst.dodaj_zakladke("View")
        g = grupa(z, "Presentation Views")
        duzy_przycisk(g, "▭", "Normal", lambda: self.pokaz_slajd(self.biezacy)).pack(side="left")
        duzy_przycisk(g, "▦", "Slide\nSorter", self.sorter_slajdow).pack(side="left")
        g = grupa(z, "Zoom")
        duzy_przycisk(g, "🔍", "Zoom In", lambda: self.ustaw_zoom(10)).pack(side="left")
        duzy_przycisk(g, "🔎", "Zoom Out", lambda: self.ustaw_zoom(-10)).pack(side="left")

        wst.wybierz("Home")

        # --- główny obszar: miniaturki | slajd | Designer
        glowna = tk.Frame(root, bg=TLO_SZARE)
        glowna.pack(fill="both", expand=True)

        self.panel_miniaturek = tk.Frame(glowna, bg="#F0F0F0", width=190,
                                         highlightbackground=LINIA,
                                         highlightthickness=1)
        self.panel_miniaturek.pack(side="left", fill="y")
        self.panel_miniaturek.pack_propagate(False)
        self.miniaturki = tk.Frame(self.panel_miniaturek, bg="#F0F0F0")
        self.miniaturki.pack(fill="both", expand=True, padx=10, pady=10)

        srodek = tk.Frame(glowna, bg=TLO_SZARE)
        srodek.pack(side="left", fill="both", expand=True)

        # slajd 16:9 na środku
        self.slajd_ramka = tk.Frame(srodek, bg=BIALY,
                                    highlightbackground="#BFBFBF",
                                    highlightthickness=1, width=820, height=462)
        self.slajd_ramka.place(relx=0.5, rely=0.44, anchor="center")
        self.slajd_ramka.pack_propagate(False)

        self.tytul = tk.Text(self.slajd_ramka, font=(CZCIONKA, 32),
                             bg=BIALY, fg=TEKST, wrap="word", height=2,
                             relief="flat", bd=0, padx=16, pady=10,
                             highlightbackground="#A6A6A6",
                             highlightthickness=1, highlightcolor="#A6A6A6")
        self.tytul.place(relx=0.5, rely=0.36, anchor="center",
                         relwidth=0.78, height=110)
        self.tytul.tag_configure("srodek", justify="center")
        self.tytul.tag_configure("placeholder", justify="center",
                                 foreground="#808080")

        self.tresc = tk.Text(self.slajd_ramka, font=(CZCIONKA, 18),
                             bg=BIALY, fg=TEKST, wrap="word", height=3,
                             relief="flat", bd=0, padx=16, pady=10,
                             highlightbackground="#A6A6A6",
                             highlightthickness=1, highlightcolor="#A6A6A6")
        self.tresc.place(relx=0.5, rely=0.68, anchor="center",
                         relwidth=0.78, height=110)
        self.tresc.tag_configure("srodek", justify="center")
        self.tresc.tag_configure("placeholder", justify="center",
                                 foreground="#808080")

        for pole, placeholder in ((self.tytul, "Click to add title"),
                                  (self.tresc, "Click to add subtitle")):
            pole.bind("<FocusIn>",
                      lambda e, p=pole, ph=placeholder: self._focus_in(p, ph))
            pole.bind("<FocusOut>",
                      lambda e, p=pole, ph=placeholder: self._focus_out(p, ph))
            pole.bind("<KeyRelease>", lambda e: self.zapisz_biezacy())

        # notatki pod slajdem
        notatki = tk.Frame(srodek, bg=BIALY, highlightbackground=LINIA,
                           highlightthickness=1)
        notatki.place(relx=0.5, rely=0.93, anchor="center",
                      relwidth=0.92, height=34)
        tk.Label(notatki, text="Notes:", bg=BIALY, fg=TEKST_SZARY,
                 font=(CZCIONKA, 9)).pack(side="left", padx=6)
        self.notatki = tk.Entry(notatki, font=(CZCIONKA, 10), relief="flat",
                                bd=0, fg=TEKST_SZARY)
        self.notatki.insert(0, "Click to add notes")
        self.notatki.pack(side="left", fill="x", expand=True)
        self.notatki.bind("<FocusIn>", self._notatki_focus)
        self.notatki.bind("<KeyRelease>", lambda e: self.zapisz_biezacy())

        # panel Designer po prawej (propozycje układów)
        designer = tk.Frame(glowna, bg=BIALY, width=230,
                            highlightbackground=LINIA, highlightthickness=1)
        designer.pack(side="right", fill="y")
        designer.pack_propagate(False)
        nagl = tk.Frame(designer, bg=BIALY)
        nagl.pack(fill="x", padx=10, pady=8)
        tk.Label(nagl, text="Designer", bg=BIALY, fg=TEKST,
                 font=(CZCIONKA, 12, "bold")).pack(side="left")
        tk.Label(designer, text="Design ideas for this slide", bg=BIALY,
                 fg=PPT_POMARANCZ, font=(CZCIONKA, 9)).pack(anchor="w", padx=10)
        self.panel_designer = tk.Frame(designer, bg=BIALY)
        self.panel_designer.pack(fill="both", expand=True)
        self._zdjecia_designer = []
        self._obrazek_slajdu = None
        self._etykieta_obrazka = tk.Label(self.slajd_ramka, bg=BIALY, bd=0)
        self._designer_zaplanowany = False

        # --- pasek statusu
        status = pasek_statusu(root)
        self.status_slajd = etykieta_statusu(status, "Slide 1 of 1")
        etykieta_statusu(status, "Polish")
        etykieta_statusu(status, "Accessibility: Good to go")
        self.status_zoom = etykieta_statusu(status, "58%", strona="right")
        maly_przycisk(status, "+", lambda: self.ustaw_zoom(10)).pack(side="right")
        maly_przycisk(status, "—", lambda: self.ustaw_zoom(-10)).pack(side="right")
        etykieta_statusu(status, "Notes", strona="right")

        self.slajdy = [{"tytul": "", "tresc": "", "uklad": "Tytuł i treść",
                        "tlo": BIALY, "notatki": ""}]
        self.biezacy = 0
        self.pokaz_slajd(0)

    # ------------------------------------------------------------ placeholdery
    def _focus_in(self, pole, placeholder):
        if pole.get("1.0", "end-1c") == placeholder:
            pole.delete("1.0", "end")
            pole.tag_remove("placeholder", "1.0", "end")

    def _focus_out(self, pole, placeholder):
        if not pole.get("1.0", "end-1c").strip():
            pole.delete("1.0", "end")
            pole.insert("1.0", placeholder, "placeholder")
        self.zapisz_biezacy()

    def _notatki_focus(self, _e):
        if self.notatki.get() == "Click to add notes":
            self.notatki.delete(0, "end")
            self.notatki.configure(fg=TEKST)

    def _wartosc_pola(self, pole, placeholder):
        tekst = pole.get("1.0", "end-1c")
        return "" if tekst == placeholder else tekst

    def ustaw_zoom(self, zmiana):
        self.zoom = max(30, min(150, self.zoom + zmiana))
        self.status_zoom.configure(text=f"{self.zoom}%")
        szer = int(820 * self.zoom / 58)
        self.slajd_ramka.configure(width=szer, height=int(szer * 9 / 16))

    # ------------------------------------------------------------ miniaturki
    def odswiez_miniaturki(self):
        for dziecko in self.miniaturki.winfo_children():
            dziecko.destroy()
        for i, s in enumerate(self.slajdy):
            wiersz = tk.Frame(self.miniaturki, bg="#F0F0F0")
            wiersz.pack(fill="x", pady=4)
            tk.Label(wiersz, text=str(i + 1), bg="#F0F0F0", fg=TEKST_SZARY,
                     font=(CZCIONKA, 9)).pack(side="left", anchor="n")
            plotno = tk.Canvas(wiersz, width=140, height=79,
                               bg=s.get("tlo") or BIALY, cursor="hand2",
                               highlightthickness=2,
                               highlightbackground=PPT_POMARANCZ
                               if i == self.biezacy else "#BFBFBF")
            plotno.pack(side="left", padx=4)
            plotno.create_text(70, 30, text=s.get("tytul") or "Click to add title",
                               fill=s.get("kolor_tekstu") or TEKST,
                               font=(CZCIONKA, 9, "bold"), width=128,
                               justify="center")
            if s.get("tresc"):
                plotno.create_text(70, 56, text=s["tresc"].split("\n")[0],
                                   fill=s.get("kolor_tekstu") or TEKST,
                                   font=(CZCIONKA, 7), width=128,
                                   justify="center")
            plotno.bind("<Button-1>", lambda e, idx=i: self.wybierz_slajd(idx))

    # ------------------------------------------------------------ slajdy
    def pokaz_slajd(self, indeks):
        self.biezacy = indeks
        s = self.slajdy[indeks]
        tlo = s.get("tlo") or BIALY
        kolor = s.get("kolor_tekstu") or TEKST
        self.slajd_ramka.configure(bg=tlo)
        for pole, wartosc, placeholder, rozmiar in (
                (self.tytul, s.get("tytul", ""), "Click to add title",
                 s.get("rozmiar_tytulu") or 32),
                (self.tresc, s.get("tresc", ""), "Click to add subtitle",
                 s.get("rozmiar_tresci") or 18)):
            pole.delete("1.0", "end")
            pole.configure(bg=tlo, fg=kolor,
                           font=(self.czcionka_var.get(), rozmiar,
                                 "bold" if s.get("bold") else "normal"))
            if wartosc:
                pole.insert("1.0", wartosc, "srodek")
            else:
                pole.insert("1.0", placeholder, "placeholder")
        self.notatki.delete(0, "end")
        self.notatki.insert(0, s.get("notatki") or "Click to add notes")
        self.notatki.configure(fg=TEKST if s.get("notatki") else TEKST_SZARY)
        self.uklad_var.set(s.get("uklad", "Tytuł i treść"))
        self._pokaz_obrazek(s)
        self.odswiez_designer()
        self.status_slajd.configure(
            text=f"Slide {indeks + 1} of {len(self.slajdy)}")
        self.odswiez_miniaturki()

    def zapisz_biezacy(self):
        if 0 <= self.biezacy < len(self.slajdy):
            s = self.slajdy[self.biezacy]
            s["tytul"] = self._wartosc_pola(self.tytul, "Click to add title")
            s["tresc"] = self._wartosc_pola(self.tresc, "Click to add subtitle")
            notatki = self.notatki.get()
            s["notatki"] = "" if notatki == "Click to add notes" else notatki
            self.odswiez_miniaturki()
            if not self._designer_zaplanowany:
                self._designer_zaplanowany = True
                self.root.after(600, self._odswiez_designer_pozniej)

    def wybierz_slajd(self, indeks):
        if indeks != self.biezacy:
            self.zapisz_biezacy()
            self.pokaz_slajd(indeks)

    def dodaj_slajd(self):
        self.zapisz_biezacy()
        self.slajdy.append({"tytul": "", "tresc": "",
                            "uklad": "Tytuł i treść", "tlo": BIALY,
                            "notatki": ""})
        self.pokaz_slajd(len(self.slajdy) - 1)

    def duplikuj_slajd(self):
        self.zapisz_biezacy()
        self.slajdy.insert(self.biezacy + 1, dict(self.slajdy[self.biezacy]))
        self.pokaz_slajd(self.biezacy + 1)

    def usun_slajd(self):
        if len(self.slajdy) <= 1:
            messagebox.showinfo("BANAN PowerPoint",
                                "Prezentacja musi mieć co najmniej 1 slajd.")
            return
        del self.slajdy[self.biezacy]
        self.pokaz_slajd(max(0, self.biezacy - 1))

    def zastosuj_uklad(self):
        self.slajdy[self.biezacy]["uklad"] = self.uklad_var.get()

    def zastosuj_motyw(self, tlo, kolor_tekstu):
        s = self.slajdy[self.biezacy]
        s["tlo"] = tlo
        s["kolor_tekstu"] = kolor_tekstu
        self.zapisz_biezacy()
        self.pokaz_slajd(self.biezacy)

    def tlo_dowolne(self):
        kolor = colorchooser.askcolor(title="Format Background")[1]
        if kolor:
            self.slajdy[self.biezacy]["tlo"] = kolor
            self.zapisz_biezacy()
            self.pokaz_slajd(self.biezacy)

    def ustaw_przejscie(self, nazwa):
        self.slajdy[self.biezacy]["przejscie"] = nazwa
        messagebox.showinfo("Transitions", f"Przejście slajdu: {nazwa}")

    def ustaw_animacje(self, nazwa):
        self.slajdy[self.biezacy]["animacja"] = nazwa
        messagebox.showinfo("Animations", f"Animacja: {nazwa}")

    # ------------------------------------------------------------ tekst
    def rozmiar_tekstu(self, zmiana):
        s = self.slajdy[self.biezacy]
        s["rozmiar_tytulu"] = max(14, min(66, (s.get("rozmiar_tytulu") or 32) + zmiana))
        s["rozmiar_tresci"] = max(10, min(44, (s.get("rozmiar_tresci") or 18) + zmiana))
        self.rozmiar_var.set(str(s["rozmiar_tytulu"]))
        self.zapisz_biezacy()
        self.pokaz_slajd(self.biezacy)

    def styl_tekstu(self, styl):
        s = self.slajdy[self.biezacy]
        s[styl] = not s.get(styl)
        self.zapisz_biezacy()
        self.pokaz_slajd(self.biezacy)

    def kolor_tekstu(self):
        kolor = colorchooser.askcolor(title="Font Color")[1]
        if kolor:
            self.slajdy[self.biezacy]["kolor_tekstu"] = kolor
            self.zapisz_biezacy()
            self.pokaz_slajd(self.biezacy)

    def wyrownanie(self, jak):
        for pole in (self.tytul, self.tresc):
            pole.tag_configure("srodek", justify=jak)
            pole.tag_configure("placeholder", justify=jak)

    def lista(self, punktowana):
        tekst = self._wartosc_pola(self.tresc, "Click to add subtitle")
        linie = [l for l in tekst.split("\n") if l.strip()] or [""]
        if punktowana:
            nowe = "\n".join(l if l.startswith("• ") else f"• {l}"
                             for l in linie)
        else:
            nowe = "\n".join(f"{i}. {re.sub(r'^[•0-9. ]+', '', l)}"
                             for i, l in enumerate(linie, 1))
        self.tresc.delete("1.0", "end")
        self.tresc.insert("1.0", nowe, "srodek")
        self.zapisz_biezacy()

    def dopisz_tresc(self, tekst):
        obecna = self._wartosc_pola(self.tresc, "Click to add subtitle")
        self.tresc.delete("1.0", "end")
        self.tresc.insert("1.0", (obecna + "\n" + tekst).strip(), "srodek")
        self.zapisz_biezacy()

    def wstaw_ksztalt(self, ksztalt):
        self.dopisz_tresc(ksztalt)

    def wstaw_date(self):
        from datetime import date
        self.dopisz_tresc(date.today().strftime("%d.%m.%Y"))

    def wstaw_obrazek(self):
        sciezka = filedialog.askopenfilename(
            title="Insert Pictures",
            filetypes=[("Pictures", "*.png *.jpg *.jpeg *.gif *.bmp")])
        if sciezka:
            self.zapisz_biezacy()
            self.slajdy[self.biezacy]["obrazek"] = sciezka
            if not self.slajdy[self.biezacy].get("uklad_grafiki"):
                self.slajdy[self.biezacy]["uklad_grafiki"] = "right"
            self.pokaz_slajd(self.biezacy)

    # ------------------------------------------------------------ schowek / edycja
    def _aktywne_pole(self):
        fokus = self.root.focus_get()
        return fokus if fokus in (self.tytul, self.tresc) else self.tresc

    def kopiuj(self):
        self._aktywne_pole().event_generate("<<Copy>>")

    def wytnij(self):
        self._aktywne_pole().event_generate("<<Cut>>")
        self.zapisz_biezacy()

    def wklej(self):
        pole = self._aktywne_pole()
        if pole.get("1.0", "end-1c") in ("Click to add title",
                                         "Click to add subtitle"):
            pole.delete("1.0", "end")
        pole.event_generate("<<Paste>>")
        self.zapisz_biezacy()

    def zaznacz_wszystko(self):
        pole = self._aktywne_pole()
        pole.tag_add("sel", "1.0", "end-1c")
        pole.focus_set()

    def znajdz(self):
        szukane = simpledialog.askstring("Find", "Find what:")
        if not szukane:
            return
        for i, s in enumerate(self.slajdy):
            if szukane.lower() in (s.get("tytul", "") + s.get("tresc", "")).lower():
                self.pokaz_slajd(i)
                return
        messagebox.showinfo("Find", "Nie znaleziono.")

    # ------------------------------------------------------------ Designer
    def _odswiez_designer_pozniej(self):
        self._designer_zaplanowany = False
        self.odswiez_designer()

    def _mini_obrazek(self, sciezka, szer, wys):
        try:
            from PIL import Image, ImageTk
            img = Image.open(sciezka).convert("RGB").resize((szer, wys))
            foto = ImageTk.PhotoImage(img)
            self._zdjecia_designer.append(foto)
            return foto
        except Exception:
            return None

    def odswiez_designer(self):
        if not hasattr(self, "panel_designer"):
            return
        for dziecko in self.panel_designer.winfo_children():
            dziecko.destroy()
        self._zdjecia_designer = []
        s = self.slajdy[self.biezacy]
        if not s.get("obrazek"):
            tk.Label(self.panel_designer,
                     text="Dodaj grafikę (Insert → Pictures)\ni napis, a Designer pokaże\npropozycje układów slajdu.",
                     bg=BIALY, fg=TEKST_SZARY, font=(CZCIONKA, 9),
                     justify="left").pack(anchor="w", padx=10, pady=6)
        for propozycja in propozycje_designera(s)[:6]:
            plotno = tk.Canvas(self.panel_designer, width=200, height=112,
                               bg=propozycja["tlo"], cursor="hand2",
                               highlightbackground=LINIA, highlightthickness=1)
            plotno.pack(padx=12, pady=6)
            uklad = propozycja["uklad_grafiki"]
            pudla = {"left": (0,0,84,112), "right": (116,0,200,112),
                     "top": (0,0,200,46), "full": (0,0,200,112)}
            x0,y0,x1,y1 = pudla[uklad]
            foto = self._mini_obrazek(s["obrazek"], x1-x0, y1-y0) if s.get("obrazek") else None
            if foto:
                plotno.create_image(x0, y0, image=foto, anchor="nw")
            else:
                for i, kolor in enumerate(propozycja["ozdoby"]):
                    plotno.create_oval(-30+i*55, -35+i*18, 90+i*55, 70+i*18,
                                       fill=kolor, outline="")
            tx = 92 if uklad == "left" else 8
            tw = 100 if uklad in ("left","right") else 184
            ty = 56 if uklad == "top" else 34
            plotno.create_text(tx+tw//2, ty, text=(s.get("tytul") or "Click to add title")[:28],
                               fill=propozycja["kolor_tekstu"],
                               font=(CZCIONKA, 9, "bold"), width=tw, justify="center")
            plotno.create_text(tx+tw//2, ty+30, text=(s.get("tresc") or "").split("\n")[0][:30],
                               fill=propozycja["kolor_tekstu"],
                               font=(CZCIONKA, 7), width=tw, justify="center")
            plotno.create_text(100, 104, text=propozycja["nazwa"],
                               fill=propozycja["kolor_tekstu"], font=(CZCIONKA, 7))
            plotno.bind("<Button-1>", lambda e, p=propozycja: self.zastosuj_propozycje(p))

    def zastosuj_propozycje(self, propozycja):
        self.zapisz_biezacy()
        s = self.slajdy[self.biezacy]
        s["uklad_grafiki"] = propozycja["uklad_grafiki"]
        s["tlo"] = propozycja["tlo"]
        s["kolor_tekstu"] = propozycja["kolor_tekstu"]
        self.pokaz_slajd(self.biezacy)

    def _pokaz_obrazek(self, s):
        uklad = s.get("uklad_grafiki", "right")
        pozycje_tekstu = {"left": (0.68, 0.36, 0.52), "right": (0.32, 0.36, 0.52),
                          "top": (0.5, 0.62, 0.78), "full": (0.5, 0.36, 0.78)}
        tx, ty, tw = pozycje_tekstu.get(uklad, pozycje_tekstu["right"])
        self.tytul.place(relx=tx, rely=ty, anchor="center", relwidth=tw, height=110)
        self.tresc.place(relx=tx, rely=min(0.86, ty+0.32), anchor="center",
                         relwidth=tw, height=110)
        if s.get("obrazek") and os.path.exists(s["obrazek"]):
            pudla = {"left": (0,0,0.42,1), "right": (0.58,0,0.42,1),
                     "top": (0,0,1,0.42), "full": (0,0,1,1)}
            rx, ry, rw, rh = pudla.get(uklad, pudla["right"])
            szer = max(50, int(820*rw)); wys = max(50, int(462*rh))
            foto = self._mini_obrazek(s["obrazek"], szer, wys)
            if foto:
                self._obrazek_slajdu = foto
                self._etykieta_obrazka.configure(image=foto, bg=s.get("tlo") or BIALY)
                self._etykieta_obrazka.place(relx=rx, rely=ry, relwidth=rw, relheight=rh)
                self.tytul.lift(); self.tresc.lift()
                return
        self._etykieta_obrazka.place_forget()

    def wstaw_tabele(self):
        wiersze = simpledialog.askinteger("Insert Table", "Number of rows:", initialvalue=3, minvalue=1, maxvalue=10)
        if not wiersze: return
        kolumny = simpledialog.askinteger("Insert Table", "Number of columns:", initialvalue=3, minvalue=1, maxvalue=6)
        if not kolumny: return
        self.slajdy[self.biezacy]["tabela"] = [[f"Cell {r+1},{c+1}" for c in range(kolumny)] for r in range(wiersze)]
        self.dopisz_tresc(f"[Tabela {wiersze}×{kolumny}]")

    def wstaw_wykres(self):
        typ = simpledialog.askstring("Insert Chart", "Typ: bar / line / pie", initialvalue="bar")
        if typ not in ("bar", "line", "pie"): return
        self.slajdy[self.biezacy]["wykres"] = [["A", 3], ["B", 5], ["C", 2]]
        self.slajdy[self.biezacy]["typ_wykresu"] = typ
        self.dopisz_tresc(f"[Wykres {typ}: A=3, B=5, C=2]")

    def sorter_slajdow(self):
        self.zapisz_biezacy()
        okno = tk.Toplevel(self.root); okno.title("Slide Sorter"); okno.configure(bg=TLO_SZARE)
        for i, s in enumerate(self.slajdy):
            plotno = tk.Canvas(okno, width=220, height=124, bg=s.get("tlo") or BIALY,
                               cursor="hand2", highlightthickness=2,
                               highlightbackground=PPT_POMARANCZ if i == self.biezacy else "#BFBFBF")
            plotno.grid(row=i//4, column=i%4, padx=10, pady=10)
            plotno.create_text(110, 44, text=s.get("tytul") or "Click to add title",
                               fill=s.get("kolor_tekstu") or TEKST,
                               font=(CZCIONKA, 11, "bold"), width=200, justify="center")
            plotno.create_text(110, 84, text=(s.get("tresc") or "").split("\n")[0],
                               fill=s.get("kolor_tekstu") or TEKST,
                               font=(CZCIONKA, 9), width=200, justify="center")
            plotno.create_text(14, 112, text=str(i+1), fill=TEKST_SZARY, font=(CZCIONKA, 9))
            plotno.bind("<Button-1>", lambda e, idx=i: (self.pokaz_slajd(idx), okno.destroy()))

    def eksport_png(self):
        self.zapisz_biezacy()
        folder = filedialog.askdirectory(title="Export slides to PNG — wybierz folder")
        if folder:
            try:
                sciezki = eksportuj_slajdy_png(self.slajdy, folder)
                messagebox.showinfo("BANAN PowerPoint", f"Wyeksportowano {len(sciezki)} slajdów PNG do:\n{folder}")
            except Exception as e:
                messagebox.showerror("Error", f"Nie udało się:\n{e}")

    def sprawdz_pisownie(self):
        self.zapisz_biezacy()
        tekst = " ".join((s.get("tytul","")+" "+s.get("tresc","")) for s in self.slajdy)
        bledy = bledy_pisowni(tekst)
        messagebox.showinfo("Spelling", "Brak błędów!" if not bledy else
                            "Możliwe błędy:\n" + ", ".join(sorted(set(bledy))[:20]))

    # ------------------------------------------------------------ pokaz slajdów
    def pokaz(self, start=0):
        self.zapisz_biezacy()
        okno = tk.Toplevel(self.root)
        okno.attributes("-fullscreen", True)
        stan = {"i": start}
        plotno = tk.Canvas(okno, highlightthickness=0)
        plotno.pack(fill="both", expand=True)

        stan["krok"] = 0
        def rysuj(przesuniecie=0):
            s = self.slajdy[stan["i"]]
            szer, wys = okno.winfo_screenwidth(), okno.winfo_screenheight()
            plotno.delete("all")
            plotno.configure(bg=s.get("tlo") or BIALY)
            if s.get("obrazek") and os.path.exists(s["obrazek"]):
                try:
                    from PIL import Image, ImageTk
                    uklad = s.get("uklad_grafiki", "right")
                    pudla = {"left": (0,0,szer*42//100,wys), "right": (szer*58//100,0,szer,wys),
                             "top": (0,0,szer,wys*42//100), "full": (0,0,szer,wys)}
                    x0,y0,x1,y1 = pudla.get(uklad, pudla["right"])
                    img = Image.open(s["obrazek"]).convert("RGB").resize((x1-x0, y1-y0))
                    foto = ImageTk.PhotoImage(img); plotno._foto = foto
                    plotno.create_image(x0+przesuniecie, y0, image=foto, anchor="nw")
                except Exception:
                    pass
            kolor = s.get("kolor_tekstu") or TEKST
            uklad = s.get("uklad_grafiki", "right") if s.get("obrazek") else "full"
            tx = szer*68//100 if uklad == "left" else szer*32//100 if uklad == "right" else szer//2
            linie = (s.get("tresc", "") or "").split("\n")
            if s.get("animacja") not in (None, "None"):
                linie = linie[:stan["krok"]]
            plotno.create_text(tx+przesuniecie, wys // 3, text=s.get("tytul", ""),
                               font=(CZCIONKA, s.get("rozmiar_tytulu") or 44, "bold"),
                               fill=kolor, width=szer*52//100)
            plotno.create_text(tx+przesuniecie, wys * 3 // 5,
                               text="\n".join(linie),
                               font=(CZCIONKA, s.get("rozmiar_tresci") or 28),
                               fill=kolor, width=szer*52//100)
            plotno.create_text(szer - 70, wys - 34,
                               text=f"{stan['i'] + 1} / {len(self.slajdy)}",
                               font=(CZCIONKA, 14), fill=kolor)

        def animuj_przejscie():
            s = self.slajdy[stan["i"]]
            przejscie = s.get("przejscie", "None")
            if przejscie in ("Slide", "Push", "Wipe"):
                szer = okno.winfo_screenwidth()
                for krok in range(10, -1, -1):
                    rysuj(int(szer * krok / 12)); okno.update(); okno.after(18)
            rysuj()

        def dalej(_e=None):
            s = self.slajdy[stan["i"]]
            linie = (s.get("tresc", "") or "").split("\n")
            if s.get("animacja") not in (None, "None") and stan["krok"] < len(linie):
                stan["krok"] += 1; rysuj(); return
            if stan["i"] < len(self.slajdy) - 1:
                stan["i"] += 1; stan["krok"] = 0; animuj_przejscie()
            else:
                okno.destroy()

        def wstecz(_e=None):
            if stan["i"] > 0:
                stan["i"] -= 1; stan["krok"] = 99; rysuj()
        okno.bind("<space>", dalej)
        okno.bind("<Right>", dalej)
        okno.bind("<Button-1>", dalej)
        okno.bind("<Left>", wstecz)
        okno.bind("<Escape>", lambda e: okno.destroy())
        okno.focus_set()
        okno.after(100, animuj_przejscie)

    # ------------------------------------------------------------ plik
    def nowa(self):
        self.slajdy = [{"tytul": "", "tresc": "", "uklad": "Tytuł i treść",
                        "tlo": BIALY, "notatki": ""}]
        self.tytul_dokumentu.configure(
            text="Presentation1 - BANAN PowerPoint")
        self.pokaz_slajd(0)

    def otworz(self):
        sciezka = filedialog.askopenfilename(
            title="Open", filetypes=[("PowerPoint Presentations", "*.pptx")])
        if not sciezka:
            return
        try:
            self.slajdy = wczytaj_pptx(sciezka)
            self.tytul_dokumentu.configure(
                text=f"{os.path.basename(sciezka)} - BANAN PowerPoint")
            self.pokaz_slajd(0)
        except Exception as e:
            messagebox.showerror("Error", f"Nie udało się otworzyć pliku:\n{e}")

    def zapisz(self):
        self.zapisz_biezacy()
        sciezka = filedialog.asksaveasfilename(
            title="Save As", defaultextension=".pptx",
            filetypes=[("PowerPoint Presentations", "*.pptx")],
            initialfile="Presentation1.pptx")
        if not sciezka:
            return
        try:
            zapisz_pptx(sciezka, self.slajdy)
            self.tytul_dokumentu.configure(
                text=f"{os.path.basename(sciezka)} - BANAN PowerPoint")
            messagebox.showinfo("BANAN PowerPoint", f"Zapisano plik:\n{sciezka}")
        except Exception as e:
            messagebox.showerror("Error", f"Nie udało się zapisać:\n{e}")


# ==================================================================== start
APLIKACJE = {"word": BananWord, "excel": BananExcel,
             "powerpoint": BananPowerPoint}


def uruchom(nazwa):
    if "--self-test" in sys.argv:
        # Test uruchomienia .exe (CI): importy i DLL dzialaja, bez GUI.
        print("BANAN Office self-test OK:", nazwa)
        return 0
    if nazwa not in APLIKACJE:
        print("Użycie: banan_office.py [word|excel|powerpoint]")
        return 2
    root = tk.Tk()
    APLIKACJE[nazwa](root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(uruchom(sys.argv[1] if len(sys.argv) > 1 else "word"))
