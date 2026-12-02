@echo off
rem Build Windows GUI exe with Nuitka (onefile, windowed, no console, Qt plugin)
venv\Scripts\python -m nuitka --onefile --enable-plugin=pyside6 --windows-console-mode=disable --assume-yes-for-downloads --windows-icon-from-ico=logo.ico --include-module=PySide6 --include-module=openpyxl --include-module=reportlab --include-module=PIL --include-data-files=logo_bas.png=logo_bas.png --include-data-files=logo_total.png=logo_total.png --output-dir=dist --output-filename=smartlabel_with_cond_gui_nuitka smartlabel_with_cond_gui.py
