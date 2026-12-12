[app]
title = BANAN Office
package.name = bananoffice
package.domain = pl.toniebanan
source.dir = .
source.include_exts = py,png
source.include_patterns = main.py,office_files.py,icon.png
version = 1.0
# Tylko kivy: pliki .docx/.xlsx/.pptx zapisuje office_files.py (stdlib),
# wiec nie trzeba lxml (python-docx/python-pptx), ktory czesto psuje build.
requirements = python3,kivy
orientation = portrait
fullscreen = 0
icon.filename = icon.png
presplash.filename = icon.png
android.permissions = WRITE_EXTERNAL_STORAGE,READ_EXTERNAL_STORAGE
android.api = 33
android.minapi = 24
android.ndk = 25b
android.archs = arm64-v8a, armeabi-v7a
android.accept_sdk_license = True

[buildozer]
log_level = 2
warn_on_root = 0
