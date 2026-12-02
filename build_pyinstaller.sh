#!/bin/sh
# Build Linux host GUI exe with PyInstaller (one-file, windowed)
venv/bin/pyinstaller --noconfirm --clean --onefile --windowed --name smartlabel_with_cond_gui --icon=logo.ico --add-data "logo_bas.png:." --add-data "logo_total.png:." smartlabel_with_cond_gui.py
