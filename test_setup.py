# -*- coding: utf-8 -*-
"""Testy instalatora: akceptacja warunkow, mock pobrania, postep."""
import io
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import banan_setup as setup


class FakeResp:
    def __init__(self, data):
        self._buf = io.BytesIO(data)
        self.headers = {"Content-Length": str(len(data))}

    def read(self, n=-1):
        return self._buf.read(n)

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


def test_download_mock():
    data = b"FAKE-EXE" * 50000
    seen = []
    with tempfile.TemporaryDirectory() as d:
        dest = os.path.join(d, "BANAN-Word.exe")
        size = setup.download_file(
            "https://example.invalid/BANAN-Word.exe", dest,
            progress_cb=lambda f, done, total: seen.append(f),
            opener=lambda req: FakeResp(data))
        assert size == len(data), size
        assert open(dest, "rb").read() == data
        assert seen and seen[-1] == 1.0 and seen == sorted(seen), seen[:5]
    print("download mock OK, progress steps:", len(seen))


def test_gui_terms_and_flow():
    import tkinter as tk
    root = tk.Tk()
    root.withdraw()
    app = setup.SetupApp(root)
    root.update()
    # ekran warunkow: Dalej nieaktywny bez checkboxa
    app.show_step(1)
    root.update()
    assert str(app.btn_next["state"]) == "disabled", app.btn_next["state"]
    app.accepted.set(True)
    app._sync_terms()
    assert str(app.btn_next["state"]) == "normal"
    app.accepted.set(False)
    app._sync_terms()
    assert str(app.btn_next["state"]) == "disabled"
    print("terms checkbox OK")
    # wybor programow
    app.show_step(2)
    root.update()
    assert all(v.get() for v in app.selected.values())
    assert app.install_dir.get()
    # ekran instalacji: pasek postepu
    app.show_step(3)
    root.update()
    app._set_progress(0.5, "Pobieranie BANAN Word...")
    root.update()
    # after() callback
    root.after(50, root.quit)
    root.mainloop()
    assert abs(float(app.bar["value"]) - 50) < 0.01, app.bar["value"]
    print("progress bar OK:", app.bar["value"], app.percent["text"])
    # ekran koncowy z przyciskami uruchomienia
    app.installed = [("word", "BANAN Word", "/tmp/BANAN-Word.exe")]
    app.show_step(4)
    root.update()
    texts = []
    def walk(w):
        try:
            texts.append(str(w.cget("text")))
        except Exception:
            pass
        for c in w.winfo_children():
            walk(c)
    walk(app.body)
    assert any("Gotowe" in t for t in texts), texts
    assert any("Uruchom BANAN Word" in t for t in texts), texts
    print("done screen OK")
    root.destroy()


if __name__ == "__main__":
    test_download_mock()
    if os.environ.get("DISPLAY"):
        test_gui_terms_and_flow()
    print("ALL SETUP TESTS OK")
