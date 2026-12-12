# -*- coding: utf-8 -*-
"""Kompiluje kod BANAN Office do postaci natywnej (Cython -> .pyd/.so),
zeby kodu zrodlowego nie dalo sie latwo wyciagnac z plikow .exe.

Wynik trafia do folderu obf/ razem z malymi plikami startowymi.
PyInstaller buduje .exe z obf/, wiec w srodku .exe nie ma plikow .py
z kodem programow - tylko skompilowany kod natywny.

Jesli kompilacja sie nie uda (np. brak kompilatora C), skrypt kopiuje
oryginalne pliki .py do obf/ i build idzie dalej bez zabezpieczenia -
lepiej wydac dzialajacy program niz zepsuc budowanie.
"""
import os
import shutil
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))
OBF = os.path.join(ROOT, "obf")
MODULES = ["banan_office.py", "banan_setup.py"]
STUBS = ["banan_word.py", "banan_excel.py", "banan_powerpoint.py"]
SETUP_STUB = "banan_setup_main.py"


def write_stubs():
    for stub in STUBS:
        shutil.copyfile(os.path.join(ROOT, stub), os.path.join(OBF, stub))
    with open(os.path.join(OBF, SETUP_STUB), "w", encoding="utf-8") as f:
        f.write("import sys\nfrom banan_setup import main\n\n"
                "if __name__ == '__main__':\n    sys.exit(main())\n")


def compile_native():
    from Cython.Build import cythonize
    from setuptools import setup

    os.chdir(ROOT)
    setup(
        name="banan-office-obf",
        ext_modules=cythonize(MODULES, language_level=3, quiet=True),
        script_args=["build_ext", "--build-lib", "obf", "--build-temp",
                     os.path.join("build", "cython-temp")],
    )
    built = [f for f in os.listdir(OBF)
             if f.startswith(("banan_office.", "banan_setup."))
             and f.rsplit(".", 1)[-1] in ("pyd", "so")]
    if len(built) < 2:
        raise RuntimeError("nie zbudowano modulow natywnych: %r" % built)
    return built


def main():
    if os.path.isdir(OBF):
        shutil.rmtree(OBF)
    os.makedirs(OBF)
    try:
        built = compile_native()
        print("Skompilowano kod do postaci natywnej:", ", ".join(sorted(built)))
    except Exception as exc:  # fallback: build ma dzialac zawsze
        print("UWAGA: kompilacja natywna nieudana (%s) - "
              "uzywam oryginalnych plikow .py" % exc)
        for mod in MODULES:
            shutil.copyfile(os.path.join(ROOT, mod), os.path.join(OBF, mod))
    write_stubs()
    print("Gotowe, zawartosc obf/:", ", ".join(sorted(os.listdir(OBF))))
    return 0


if __name__ == "__main__":
    sys.exit(main())
