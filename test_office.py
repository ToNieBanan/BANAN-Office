#!/usr/bin/env python3
"""Testy BANAN Office v2: formatowanie, wykres, układy — bez GUI."""
import os, sys
TU=os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0,TU); os.chdir(TU)
from banan_office import *

# Word z formatowaniem
akapity=[{"styl":"Heading 1","wyrownanie":"center","runs":[{"tekst":"Tytuł","bold":True,"rozmiar":24,"kolor":"#FF0000"}]},
 {"styl":"List Bullet","runs":[{"tekst":"punkt jeden","italic":True}]},
 {"runs":[{"tekst":"zwykły ","underline":True},{"tekst":"tekst","bold":True}]}]
zapisz_docx_format("test.docx", akapity, tabele=[[["A","B"],["1","2"]]])
w=wczytaj_docx_format("test.docx")
assert w[0]["styl"]=="Heading 1" and w[0]["wyrownanie"]=="center", w[0]
assert w[0]["runs"][0]["bold"] and w[0]["runs"][0]["kolor"]=="#FF0000", w[0]
assert w[1]["styl"]=="List Bullet" and w[1]["runs"][0]["italic"], w[1]
from docx import Document
d=Document("test.docx"); assert len(d.tables)==1 and d.tables[0].cell(1,1).text=="2"
print("OK Word formatowanie+tabela")

# Excel z formatowaniem i wykresem
siatka=[["Produkt","Cena"],["Banan","5"],["Jabłko","3"],["Razem","=SUMA(B2:B3)"]]
zapisz_xlsx("test.xlsx", siatka, formaty={(0,0):{"bold":True,"bg":"#FFD93D","fg":"#FF0000"}}, szerokosci={0:20}, wykres=True)
s,f=wczytaj_xlsx("test.xlsx",4,2)
assert s[1]==["Banan","5"] and f[(0,0)]["bold"] and f[(0,0)]["bg"]=="#FFD93D", (s,f)
assert oblicz_formule("=ŚREDNIA(B2:B3)",siatka)==4
assert oblicz_formule("=MIN(B2:B3)",siatka)==3 and oblicz_formule("=MAX(B2:B3)",siatka)==5
from openpyxl import load_workbook
ws=load_workbook("test.xlsx").active
assert len(ws._charts)==1, "brak wykresu w xlsx"
print("OK Excel formatowanie+wykres+formuły")

# PowerPoint układy/tło/kolor
slajdy=[{"tytul":"Start","tresc":"cześć\npunkt","uklad":"Tytuł i treść","tlo":"#FFD93D","kolor_tekstu":"#5C3D00","rozmiar_tytulu":40},
 {"tytul":"Sam tytuł","tresc":"","uklad":"Tytuł slajdu","tlo":"#87CEEB"},
 {"tytul":"Pusty","tresc":"tekst na pustym","uklad":"Pusty"}]
zapisz_pptx("test.pptx", slajdy)
w=wczytaj_pptx("test.pptx")
assert len(w)==3 and w[0]["tytul"]=="Start" and "punkt" in w[0]["tresc"], w
assert w[0]["tlo"]=="#FFD93D", w[0]
assert w[2]["tresc"]=="tekst na pustym", w[2]
print("OK PowerPoint układy+tło")
print("WSZYSTKIE TESTY v2 OK")

# --- v3: nowe opcje Office ---
zapisz_docx_format("test.docx", akapity, opcje={"naglowek":"Nagłówek test","stopka":"Stopka","numer_strony":True,"znak_wodny":"KOPIA","kolumny":2,"przypisy":["przypis jeden"]})
d = Document("test.docx")
assert "Nagłówek test" in d.sections[0].header.paragraphs[0].text
assert "Stopka" in d.sections[0].footer.paragraphs[0].text
assert any("przypis jeden" in p.text for p in d.paragraphs)
assert bledy_pisowni("dobry dokument xyzqq") == ["xyzqq"]
assert tlumacz("cześć szkoła") == "hello school"
eksportuj_pdf("test.pdf", akapity); assert os.path.getsize("test.pdf") > 500
print("OK Word nagłówek/stopka/kolumny/przypisy/PDF/pisownia")

siatka2 = [["Produkt","Cena"],["Banan","5"],["Jabłko","3"],["Banan","4"]]
assert oblicz_formule('=JEŻELI(B2>3;"dużo";"mało")', siatka2) == "dużo"
assert oblicz_formule('=LICZ.JEŻELI(B2:B4;">3")', siatka2) == 2
assert oblicz_formule('=SUMA.JEŻELI(A2:A4;"Banan";B2:B4)', siatka2) == 9
assert oblicz_formule('=ZAOKR(3.14159;2)', siatka2) == 3.14
assert oblicz_formule('=DZIŚ()', siatka2)
zapisz_xlsx("test.xlsx", siatka2, wykres=True, typ_wykresu="pie",
            arkusze=[("Sheet1", siatka2, {}, {}), ("Drugi", [["x","1"]], {}, {})],
            formatowanie_warunkowe=(3, "#C6EFCE"), zamroz="A2", filtr=True,
            orientacja="Landscape", papier="A5")
ark = wczytaj_xlsx_arkusze("test.xlsx", 4, 2)
assert [a[0] for a in ark] == ["Sheet1", "Drugi"] and ark[1][1][0] == ["x", "1"], ark
from openpyxl import load_workbook as _lw
_ws = _lw("test.xlsx").active
assert _ws.freeze_panes == "A2" and _ws.auto_filter.ref and len(_ws.conditional_formatting._cf_rules) >= 1
print("OK Excel formuły/arkusze/wykres kołowy/CF/filtr/zamrożenie")

from PIL import Image as _Img
_Img.new("RGB", (400, 300), "#4472C4").save("test-obrazek.png")
slajd = {"tytul":"Designer test","tresc":"punkt jeden\npunkt dwa","obrazek":"test-obrazek.png",
         "uklad_grafiki":"left","tlo":"#DDEBF7","kolor_tekstu":"#1F4E79",
         "tabela":[["A","B"],["1","2"]],"wykres":[["A",3],["B",5]],"typ_wykresu":"line",
         "notatki":"notatka prezentera","przejscie":"Fade","animacja":"Appear"}
prop = propozycje_designera(slajd)
assert len(prop) == 8 and {p["uklad_grafiki"] for p in prop} == {"left","right","top","full"}, prop
zapisz_pptx("test.pptx", [slajd, {"tytul":"Drugi","tresc":"treść","uklad":"Nagłówek sekcji"}])
from pptx import Presentation as _Prs
_prs = _Prs("test.pptx")
assert len(_prs.slides.__iter__.__self__._sldIdLst) == 2
assert _prs.slides[0].notes_slide.notes_text_frame.text == "notatka prezentera"
assert any(sh.has_table for sh in _prs.slides[0].shapes)
assert any(sh.has_chart for sh in _prs.slides[0].shapes)
assert any(sh.shape_type == 13 for sh in _prs.slides[0].shapes)  # picture
png = eksportuj_slajdy_png([slajd], "eksport-png")
assert len(png) == 1 and os.path.getsize(png[0]) > 1000
print("OK PowerPoint Designer/tabela/wykres/notatki/eksport PNG")
print("WSZYSTKIE TESTY v3 OK")
