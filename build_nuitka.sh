#!/bin/sh
# Build Linux host GUI exe with Nuitka (standalone, with Qt plugin)
venv/bin/python -m nuitka --standalone --enable-plugin=pyside6 --include-module=PySide6 --include-module=openpyxl --include-module=reportlab --include-module=PIL --include-data-files=logo_bas.png=logo_bas.png --include-data-files=logo_total.png=logo_total.png --output-filename=smartlabel_with_cond_gui_nuitka smartlabel_with_cond_gui.py
