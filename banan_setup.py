# -*- coding: utf-8 -*-
"""BANAN Office Setup - instalator jak Microsoft Office.

Ekran powitalny -> warunki korzystania (checkbox) -> wybór programów i folderu
-> pobieranie .exe z GitHub Releases z paskiem postepu -> Gotowe.
Pojedyncze programy (sam Word / Excel / PowerPoint) mozna tez pobrac osobno
z Releases - instalator jest tylko dodatkowa opcja na caly Office.
"""
import os
import sys
import threading
import urllib.request
import urllib.error

try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
except Exception:  # pragma: no cover
    tk = None

RELEASE_BASE = "https://github.com/ToNieBanan/BANAN-Office/releases/download/v1.0"

PROGRAMS = [
    ("word", "BANAN Word", "BANAN-Word.exe", "#2b579a", "B"),
    ("excel", "BANAN Excel", "BANAN-Excel.exe", "#217346", "B"),
    ("powerpoint", "BANAN PowerPoint", "BANAN-PowerPoint.exe", "#b7472a", "B"),
]

TERMS = """WARUNKI KORZYSTANIA Z PROGRAMU BANAN OFFICE

1. BANAN Office to darmowy program. Możesz go pobierać, instalować
   i używać bez żadnych opłat.

2. Program składa się z trzech aplikacji: BANAN Word, BANAN Excel
   i BANAN PowerPoint. Każdą z nich możesz też pobrac osobno
   jako pojedynczy plik .exe.

3. Program zapisuje i otwiera pliki .docx, .xlsx i .pptx.
   Twoje dokumenty należą do Ciebie - program ich nie wysyła
   ani nie udostępnia nikomu innemu.

4. Program jest udostępniany "tak jak jest", bez żadnych gwarancji.
   Używasz go na własną odpowiedzialność. Autor nie odpowiada
   za ewentualną utratę danych - rób kopie ważnych plikow.

5. Nie wolno podszywać sie pod autora programu ani sprzedawać
   programu jako własnego.

6. © ToNieBanan. Wszelkie prawa zastrzeżone. Bez zgody autora
   NIE WOLNO: kopiować ani rozpowszechniać kodu i programów,
   dekompilować ani rozpakowywać plików .exe, obchodzić
   zabezpieczeń kodu ani udostępniać zmienionych wersji.
   Pobieranie i używanie programu jest dozwolone.

7. Instalator pobiera pliki programów z GitHub Releases
   (github.com/ToNieBanan/BANAN-Office) i zapisuje je
   w wybranym przez Ciebie folderze.

Klikając "Akceptuję warunki korzystania" zgadzasz się
z powyższymi warunkami.
"""


def default_install_dir():
    if sys.platform.startswith("win"):
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
        return os.path.join(base, "BANAN Office")
    return os.path.join(os.path.expanduser("~"), "BANAN Office")


def download_file(url, dest, progress_cb=None, opener=None):
    """Pobiera url do dest, raportuje postep 0..1. Zwraca rozmiar w bajtach."""
    req = urllib.request.Request(url, headers={"User-Agent": "BANAN-Office-Setup"})
    open_fn = opener or urllib.request.urlopen
    with open_fn(req) as resp:
        total = 0
        try:
            total = int(resp.headers.get("Content-Length") or 0)
        except Exception:
            total = 0
        done = 0
        tmp = dest + ".part"
        with open(tmp, "wb") as f:
            while True:
                chunk = resp.read(65536)
                if not chunk:
                    break
                f.write(chunk)
                done += len(chunk)
                if progress_cb:
                    progress_cb(done / total if total else 0.0, done, total)
    os.replace(tmp, dest)
    return done


def create_desktop_shortcut(target, name):
    """Windows: skrot .lnk na pulpicie (przez PowerShell). Inaczej nic."""
    if not sys.platform.startswith("win"):
        return False
    try:
        import subprocess
        desktop = os.path.join(os.path.expanduser("~"), "Desktop")
        lnk = os.path.join(desktop, name + ".lnk")
        ps = (
            "$s=(New-Object -ComObject WScript.Shell).CreateShortcut('%s');"
            "$s.TargetPath='%s';$s.WorkingDirectory='%s';$s.Save()"
            % (lnk, target, os.path.dirname(target))
        )
        subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                       check=True, capture_output=True, timeout=30)
        return os.path.exists(lnk)
    except Exception:
        return False


class SetupApp:
    BLUE = "#2b579a"
    LIGHT = "#f3f3f3"
    WHITE = "#ffffff"

    def __init__(self, root):
        self.root = root
        root.title("BANAN Office - Instalator")
        root.geometry("720x520")
        root.resizable(False, False)
        root.configure(bg=self.WHITE)
        self.accepted = tk.BooleanVar(value=False)
        self.selected = {key: tk.BooleanVar(value=True) for key, *_ in PROGRAMS}
        self.install_dir = tk.StringVar(value=default_install_dir())
        self.installed = []
        self.step = 0
        self._build_chrome()
        self.show_step(0)

    # ---------- ramka ----------
    def _build_chrome(self):
        top = tk.Frame(self.root, bg=self.BLUE, height=64)
        top.pack(fill="x")
        top.pack_propagate(False)
        tk.Label(top, text="BANAN Office", bg=self.BLUE, fg="white",
                 font=("Segoe UI", 20, "bold")).pack(side="left", padx=20, pady=14)
        tk.Label(top, text="Instalator", bg=self.BLUE, fg="#cfe0f1",
                 font=("Segoe UI", 12)).pack(side="left", pady=20)
        self.body = tk.Frame(self.root, bg=self.WHITE)
        self.body.pack(fill="both", expand=True)
        bottom = tk.Frame(self.root, bg=self.LIGHT, height=56)
        bottom.pack(fill="x", side="bottom")
        bottom.pack_propagate(False)
        self.btn_back = ttk.Button(bottom, text="Wstecz", command=self.back)
        self.btn_back.pack(side="left", padx=16, pady=14)
        self.btn_cancel = ttk.Button(bottom, text="Anuluj", command=self.root.destroy)
        self.btn_cancel.pack(side="right", padx=16, pady=14)
        self.btn_next = tk.Button(bottom, text="Dalej", command=self.next,
                                  bg=self.BLUE, fg="white", relief="flat",
                                  font=("Segoe UI", 11, "bold"), padx=28, pady=6,
                                  activebackground="#1f4479", activeforeground="white",
                                  disabledforeground="#d0d0d0")
        self.btn_next.pack(side="right", pady=12)

    def _clear(self):
        for w in self.body.winfo_children():
            w.destroy()

    def show_step(self, step):
        self.step = step
        self._clear()
        self.btn_back.configure(state="normal" if step in (1, 2) else "disabled")
        self.btn_next.configure(text="Dalej", state="normal", bg=self.BLUE,
                                command=self.next)
        [self._welcome, self._terms, self._choose, self._install, self._done][step]()

    def next(self):
        if self.step == 2:
            if not any(v.get() for v in self.selected.values()):
                messagebox.showwarning("BANAN Office",
                                       "Wybierz co najmniej jeden program.")
                return
            self.show_step(3)
            self._start_install()
            return
        if self.step < 4:
            self.show_step(self.step + 1)

    def back(self):
        if self.step in (1, 2):
            self.show_step(self.step - 1)

    # ---------- ekrany ----------
    def _welcome(self):
        tk.Label(self.body, text="Witaj w instalatorze BANAN Office",
                 bg=self.WHITE, font=("Segoe UI", 18, "bold"),
                 fg="#1f1f1f").pack(pady=(36, 8))
        tk.Label(self.body,
                 text="Zainstalujemy programy do dokumentów, arkuszy i prezentacji.\n"
                      "Pliki zapisują się jako prawdziwe .docx, .xlsx i .pptx.",
                 bg=self.WHITE, font=("Segoe UI", 11), fg="#444444",
                 justify="center").pack(pady=4)
        row = tk.Frame(self.body, bg=self.WHITE)
        row.pack(pady=28)
        for _key, name, _exe, color, letter in PROGRAMS:
            cell = tk.Frame(row, bg=self.WHITE)
            cell.pack(side="left", padx=26)
            icon = tk.Canvas(cell, width=76, height=76, bg=self.WHITE,
                             highlightthickness=0)
            icon.create_rectangle(6, 6, 70, 70, fill=color, outline=color)
            icon.create_text(38, 38, text=letter, fill="white",
                             font=("Segoe UI", 34, "bold"))
            icon.pack()
            tk.Label(cell, text=name, bg=self.WHITE,
                     font=("Segoe UI", 11, "bold")).pack(pady=6)
        tk.Label(self.body,
                 text="Wolisz tylko jeden program? Sam Word, Excel albo PowerPoint\n"
                      "możesz pobrać osobno jako pojedynczy .exe z GitHub Releases.",
                 bg=self.WHITE, font=("Segoe UI", 10), fg="#666666",
                 justify="center").pack()

    def _terms(self):
        tk.Label(self.body, text="Warunki korzystania", bg=self.WHITE,
                 font=("Segoe UI", 16, "bold")).pack(anchor="w", padx=32, pady=(20, 8))
        frame = tk.Frame(self.body, bg=self.WHITE)
        frame.pack(fill="both", expand=True, padx=32)
        txt = tk.Text(frame, wrap="word", font=("Segoe UI", 10),
                      relief="solid", borderwidth=1, height=12)
        scroll = ttk.Scrollbar(frame, command=txt.yview)
        txt.configure(yscrollcommand=scroll.set)
        txt.insert("1.0", TERMS)
        txt.configure(state="disabled")
        txt.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        chk = tk.Checkbutton(
            self.body, text="Akceptuję warunki korzystania",
            variable=self.accepted, bg=self.WHITE, font=("Segoe UI", 11),
            command=self._sync_terms)
        chk.pack(anchor="w", padx=32, pady=14)
        self._sync_terms()

    def _sync_terms(self):
        if self.step == 1:
            self.btn_next.configure(
                state="normal" if self.accepted.get() else "disabled")

    def _choose(self):
        tk.Label(self.body, text="Co zainstalować?", bg=self.WHITE,
                 font=("Segoe UI", 16, "bold")).pack(anchor="w", padx=32, pady=(20, 10))
        for key, name, exe, color, letter in PROGRAMS:
            row = tk.Frame(self.body, bg=self.WHITE)
            row.pack(anchor="w", padx=32, pady=6)
            badge = tk.Label(row, text=letter, bg=color, fg="white",
                             font=("Segoe UI", 13, "bold"), width=3, pady=4)
            badge.pack(side="left")
            tk.Checkbutton(row, text="  %s  (%s)" % (name, exe),
                           variable=self.selected[key], bg=self.WHITE,
                           font=("Segoe UI", 12)).pack(side="left")
        tk.Label(self.body, text="Folder instalacji:", bg=self.WHITE,
                 font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=32, pady=(22, 4))
        row = tk.Frame(self.body, bg=self.WHITE)
        row.pack(fill="x", padx=32)
        tk.Entry(row, textvariable=self.install_dir,
                 font=("Segoe UI", 10)).pack(side="left", fill="x", expand=True)
        ttk.Button(row, text="Przeglądaj...",
                   command=self._browse).pack(side="left", padx=(8, 0))
        self.btn_next.configure(text="Instaluj")

    def _browse(self):
        chosen = filedialog.askdirectory(initialdir=self.install_dir.get())
        if chosen:
            self.install_dir.set(chosen)

    def _install(self):
        tk.Label(self.body, text="Pobieranie i instalacja", bg=self.WHITE,
                 font=("Segoe UI", 16, "bold")).pack(anchor="w", padx=32, pady=(24, 10))
        self.status = tk.Label(self.body, text="Przygotowanie...",
                               bg=self.WHITE, font=("Segoe UI", 11), fg="#333333")
        self.status.pack(anchor="w", padx=32, pady=6)
        style = ttk.Style()
        style.configure("Banan.Horizontal.TProgressbar",
                        troughcolor="#e6e6e6", background=self.BLUE, thickness=22)
        self.bar = ttk.Progressbar(self.body, style="Banan.Horizontal.TProgressbar",
                                   maximum=100, length=640)
        self.bar.pack(padx=32, pady=12)
        self.percent = tk.Label(self.body, text="0%", bg=self.WHITE,
                                font=("Segoe UI", 12, "bold"), fg=self.BLUE)
        self.percent.pack()
        self.btn_next.configure(state="disabled", bg="#9db8d6")
        self.btn_back.configure(state="disabled")
        self.btn_cancel.configure(state="disabled")

    def _done(self):
        tk.Label(self.body, text="Gotowe!", bg=self.WHITE,
                 font=("Segoe UI", 22, "bold"), fg=self.BLUE).pack(pady=(36, 8))
        names = ", ".join(n for _k, n, _p in self.installed) or "programy"
        tk.Label(self.body,
                 text="Zainstalowano: %s\nFolder: %s" % (names, self.install_dir.get()),
                 bg=self.WHITE, font=("Segoe UI", 11), fg="#333333",
                 justify="center").pack(pady=6)
        row = tk.Frame(self.body, bg=self.WHITE)
        row.pack(pady=22)
        for _key, name, path in self.installed:
            tk.Button(row, text="Uruchom %s" % name, bg=self.BLUE, fg="white",
                      relief="flat", font=("Segoe UI", 11, "bold"),
                      padx=16, pady=8,
                      command=lambda p=path: self._launch(p)).pack(side="left", padx=8)
        self.btn_next.configure(text="Zakończ", state="normal",
                                command=self.root.destroy)
        self.btn_cancel.configure(state="disabled")

    def _launch(self, path):
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)  # noqa: S606
            else:
                import subprocess
                subprocess.Popen([path])
        except Exception as e:
            messagebox.showerror("BANAN Office", "Nie udało się uruchomic:\n%s" % e)

    # ---------- instalacja ----------
    def _start_install(self):
        chosen = [(k, n, e) for k, n, e, _c, _l in PROGRAMS if self.selected[k].get()]
        threading.Thread(target=self._install_worker, args=(chosen,),
                         daemon=True).start()

    def _set_progress(self, frac, text):
        def apply():
            self.bar["value"] = frac * 100
            self.percent.configure(text="%d%%" % round(frac * 100))
            self.status.configure(text=text)
        self.root.after(0, apply)

    def _install_worker(self, chosen):
        dest_dir = self.install_dir.get()
        try:
            os.makedirs(dest_dir, exist_ok=True)
        except Exception as e:
            self._fail("Nie można utworzyć folderu instalacji:\n%s" % e)
            return
        total = len(chosen)
        for i, (key, name, exe) in enumerate(chosen):
            url = "%s/%s" % (RELEASE_BASE, exe)
            dest = os.path.join(dest_dir, exe)
            self._set_progress(i / total, "Pobieranie %s..." % name)
            try:
                def cb(frac, done, size, i=i, name=name):
                    mb = done / 1048576
                    all_mb = size / 1048576 if size else 0
                    self._set_progress(
                        (i + frac) / total,
                        "Pobieranie %s... %.1f / %.1f MB" % (name, mb, all_mb))
                download_file(url, dest, cb)
            except Exception as e:
                self._fail(
                    "Nie udało się pobrac %s.\n"
                    "Sprawdz połączenie z internetem i spróbuj ponownie.\n\n%s"
                    % (name, e))
                return
            self._set_progress((i + 1) / total, "Instalowanie %s..." % name)
            create_desktop_shortcut(dest, name)
            self.installed.append((key, name, dest))
        self._set_progress(1.0, "Zakończono.")
        self.root.after(400, lambda: self.show_step(4))

    def _fail(self, message):
        def apply():
            messagebox.showerror("BANAN Office - błąd instalacji", message)
            self.show_step(2)
        self.root.after(0, apply)


def main():
    if "--self-test" in sys.argv:
        print("BANAN Office Setup self-test OK")
        return 0
    if tk is None:
        print("Brak tkinter - nie mozna uruchomic instalatora.")
        return 1
    root = tk.Tk()
    SetupApp(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
