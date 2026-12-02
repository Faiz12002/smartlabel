@echo off
rem Build Windows GUI exe with PyInstaller (one-file, windowed)
venv\Scripts\pyinstaller --noconfirm --clean --onefile --windowed --name smartlabel_with_cond_gui --icon=logo.ico --add-data "logo_bas.png;." smartlabel_with_cond_gui.py
