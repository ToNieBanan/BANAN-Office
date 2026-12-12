# -*- coding: utf-8 -*-
"""BANAN Office na Androida — jedna aplikacja, menu Word/Excel/PowerPoint.

Wyglad jak Office: niebieski Word, zielony Excel, pomaranczowy PowerPoint.
Zapisuje prawdziwe .docx/.xlsx/.pptx (office_files.py, sama stdlib).
"""
import os

from kivy.app import App
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.button import Button
from kivy.uix.gridlayout import GridLayout
from kivy.uix.label import Label
from kivy.uix.popup import Popup
from kivy.uix.screenmanager import Screen, ScreenManager
from kivy.uix.textinput import TextInput
from kivy.utils import get_color_from_hex as C

import office_files

WORD = "#185ABD"
EXCEL = "#217346"
PPT = "#D24726"
TLO = "#F3F3F3"


def save_dir(app):
    for cand in ("/storage/emulated/0/Download", "/sdcard/Download"):
        if os.path.isdir(cand) and os.access(cand, os.W_OK):
            return cand
    return app.user_data_dir


def popup(tytul, tekst):
    box = BoxLayout(orientation="vertical", padding=10, spacing=10)
    box.add_widget(Label(text=tekst, halign="center", valign="middle"))
    btn = Button(text="OK", size_hint_y=None, height=48)
    box.add_widget(btn)
    p = Popup(title=tytul, content=box, size_hint=(0.85, 0.45))
    btn.bind(on_release=p.dismiss)
    p.open()


def pasek(tytul, kolor, manager):
    bar = BoxLayout(size_hint_y=None, height=56, padding=6, spacing=6)
    with bar.canvas.before:
        from kivy.graphics import Color, Rectangle
        Color(*C(kolor))
        bar._rect = Rectangle(pos=bar.pos, size=bar.size)
    bar.bind(pos=lambda w, v: setattr(bar._rect, "pos", v),
             size=lambda w, v: setattr(bar._rect, "size", v))
    back = Button(text="< Menu", size_hint_x=None, width=90,
                  background_color=C(kolor))
    back.bind(on_release=lambda *_: setattr(manager, "current", "menu"))
    bar.add_widget(back)
    bar.add_widget(Label(text=tytul, bold=True, font_size=20, color=(1, 1, 1, 1)))
    return bar


class MenuScreen(Screen):
    def __init__(self, manager, **kw):
        super().__init__(name="menu", **kw)
        root = BoxLayout(orientation="vertical", padding=24, spacing=18)
        root.add_widget(Label(text="BANAN Office", bold=True, font_size=34,
                              color=C("#262626"), size_hint_y=None, height=60))
        root.add_widget(Label(text="Wybierz program", color=C("#595959"),
                              size_hint_y=None, height=30))
        for nazwa, kolor, ekran in (("B  Word", WORD, "word"),
                                    ("B  Excel", EXCEL, "excel"),
                                    ("B  PowerPoint", PPT, "ppt")):
            b = Button(text=nazwa, font_size=26, bold=True,
                       background_color=C(kolor), background_normal="")
            b.bind(on_release=lambda *_a, e=ekran: setattr(manager, "current", e))
            root.add_widget(b)
        root.add_widget(Label(text="(c) ToNieBanan", color=C("#999999"),
                              size_hint_y=None, height=26))
        self.add_widget(root)


class WordScreen(Screen):
    def __init__(self, manager, app, **kw):
        super().__init__(name="word", **kw)
        self.app = app
        self.bold = self.italic = False
        self.fsize = 16
        root = BoxLayout(orientation="vertical")
        root.add_widget(pasek("BANAN Word", WORD, manager))
        tools = BoxLayout(size_hint_y=None, height=52, padding=4, spacing=4)
        self.btn_b = Button(text="B", bold=True)
        self.btn_i = Button(text="I", italic=True)
        self.btn_b.bind(on_release=lambda *_: self.toggle("bold"))
        self.btn_i.bind(on_release=lambda *_: self.toggle("italic"))
        tools.add_widget(self.btn_b)
        tools.add_widget(self.btn_i)
        for txt, d in (("A-", -2), ("A+", 2)):
            b = Button(text=txt)
            b.bind(on_release=lambda *_a, dd=d: self.font(dd))
            tools.add_widget(b)
        save = Button(text="Zapisz", background_color=C(WORD),
                      background_normal="", bold=True)
        save.bind(on_release=lambda *_: self.save())
        tools.add_widget(save)
        root.add_widget(tools)
        self.text = TextInput(hint_text="Pisz tutaj...", font_size=self.fsize,
                              multiline=True)
        root.add_widget(self.text)
        self.add_widget(root)

    def toggle(self, attr):
        setattr(self, attr, not getattr(self, attr))
        btn = self.btn_b if attr == "bold" else self.btn_i
        btn.background_color = C(WORD) if getattr(self, attr) else (1, 1, 1, 1)

    def font(self, d):
        self.fsize = max(10, min(40, self.fsize + d))
        self.text.font_size = self.fsize

    def save(self):
        path = os.path.join(save_dir(self.app), "Dokument.docx")
        office_files.save_docx(path, self.text.text, self.bold, self.italic,
                               max(10, self.fsize - 4))
        popup("Zapisano", "Dokument.docx\n%s" % path)


class ExcelScreen(Screen):
    ROWS, COLS = 12, 5

    def __init__(self, manager, app, **kw):
        super().__init__(name="excel", **kw)
        self.app = app
        root = BoxLayout(orientation="vertical")
        root.add_widget(pasek("BANAN Excel", EXCEL, manager))
        tools = BoxLayout(size_hint_y=None, height=52, padding=4, spacing=4)
        calc = Button(text="Oblicz formuly")
        calc.bind(on_release=lambda *_: self.calc())
        save = Button(text="Zapisz", background_color=C(EXCEL),
                      background_normal="", bold=True)
        save.bind(on_release=lambda *_: self.save())
        tools.add_widget(calc)
        tools.add_widget(save)
        root.add_widget(tools)
        root.add_widget(Label(
            text="Formuly np. =SUMA(B2:B5)  =SREDNIA(B2:B5)",
            size_hint_y=None, height=28, color=C("#595959")))
        grid = GridLayout(cols=self.COLS + 1, spacing=2, padding=4)
        grid.add_widget(Label(text="", size_hint_x=None, width=34))
        for c in range(self.COLS):
            grid.add_widget(Label(text=chr(65 + c), bold=True, color=C("#262626"),
                                  size_hint_y=None, height=26))
        self.cells = []
        for r in range(self.ROWS):
            grid.add_widget(Label(text=str(r + 1), bold=True, color=C("#262626"),
                                  size_hint_x=None, width=34))
            row = []
            for _c in range(self.COLS):
                ti = TextInput(multiline=False, font_size=15)
                grid.add_widget(ti)
                row.append(ti)
            self.cells.append(row)
        root.add_widget(grid)
        self.add_widget(root)

    def rows(self):
        return [[ti.text for ti in row] for row in self.cells]

    def calc(self):
        rows = self.rows()
        for r, row in enumerate(rows):
            for c, val in enumerate(row):
                if val.strip().startswith("="):
                    wynik = office_files.eval_formula(val, rows)
                    if wynik is not None:
                        popup("Wynik %s%d" % (chr(65 + c), r + 1),
                              "%s = %s" % (val, wynik))
                        return
        popup("Formuly", "Wpisz np. =SUMA(B2:B5) w komorce")

    def save(self):
        path = os.path.join(save_dir(self.app), "Arkusz.xlsx")
        office_files.save_xlsx(path, self.rows())
        popup("Zapisano", "Arkusz.xlsx\n%s" % path)


class PptScreen(Screen):
    def __init__(self, manager, app, **kw):
        super().__init__(name="ppt", **kw)
        self.app = app
        self.slides = [("Tytul prezentacji", "Tresc slajdu")]
        self.idx = 0
        root = BoxLayout(orientation="vertical")
        root.add_widget(pasek("BANAN PowerPoint", PPT, manager))
        tools = BoxLayout(size_hint_y=None, height=52, padding=4, spacing=4)
        for txt, fn in (("<", self.prev), (">", self.next),
                        ("+ Slajd", self.add), ("Usun", self.delete)):
            b = Button(text=txt)
            b.bind(on_release=lambda *_a, f=fn: f())
            tools.add_widget(b)
        save = Button(text="Zapisz", background_color=C(PPT),
                      background_normal="", bold=True)
        save.bind(on_release=lambda *_: self.save())
        tools.add_widget(save)
        root.add_widget(tools)
        self.info = Label(size_hint_y=None, height=30, color=C("#595959"))
        root.add_widget(self.info)
        self.title = TextInput(hint_text="Tytul slajdu", font_size=26,
                               size_hint_y=None, height=70)
        root.add_widget(self.title)
        self.body = TextInput(hint_text="Tresc slajdu", font_size=18)
        root.add_widget(self.body)
        self.add_widget(root)
        self.show()

    def store(self):
        self.slides[self.idx] = (self.title.text, self.body.text)

    def show(self):
        t, b = self.slides[self.idx]
        self.title.text, self.body.text = t, b
        self.info.text = "Slajd %d z %d" % (self.idx + 1, len(self.slides))

    def prev(self):
        self.store()
        self.idx = max(0, self.idx - 1)
        self.show()

    def next(self):
        self.store()
        self.idx = min(len(self.slides) - 1, self.idx + 1)
        self.show()

    def add(self):
        self.store()
        self.slides.insert(self.idx + 1, ("Nowy slajd", ""))
        self.idx += 1
        self.show()

    def delete(self):
        if len(self.slides) > 1:
            del self.slides[self.idx]
            self.idx = max(0, self.idx - 1)
            self.show()

    def save(self):
        self.store()
        path = os.path.join(save_dir(self.app), "Prezentacja.pptx")
        office_files.save_pptx(path, self.slides)
        popup("Zapisano", "Prezentacja.pptx\n%s" % path)


class BananOfficeApp(App):
    title = "BANAN Office"

    def build(self):
        from kivy.core.window import Window
        Window.clearcolor = C(TLO)
        manager = ScreenManager()
        manager.add_widget(MenuScreen(manager))
        manager.add_widget(WordScreen(manager, self))
        manager.add_widget(ExcelScreen(manager, self))
        manager.add_widget(PptScreen(manager, self))
        return manager


if __name__ == "__main__":
    BananOfficeApp().run()
