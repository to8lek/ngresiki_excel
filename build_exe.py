#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_exe.py - Bangun NgresikiExcel.exe (GUI, satu file, tanpa konsol).

Prasyarat: PyInstaller terpasang.
    py -m pip install pyinstaller

Jalankan:
    py build_exe.py

Hasil: dist/NgresikiExcel.exe
"""
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))


def main():
    args = [
        sys.executable, '-m', 'PyInstaller',
        '--noconfirm', '--onefile', '--windowed',
        '--name', 'NgresikiExcel',
        '--hidden-import', 'ngresiki_excel',
        '--distpath', os.path.join(HERE, 'dist'),
        '--workpath', os.path.join(HERE, 'build'),
        '--specpath', os.path.join(HERE, 'build'),
        os.path.join(HERE, 'ngresiki_excel_gui.py'),
    ]
    icon = os.path.join(HERE, 'icon.ico')
    if os.path.exists(icon):
        args += ['--icon', icon]
    print('Menjalankan:', ' '.join(args))
    raise SystemExit(subprocess.call(args, cwd=HERE))


if __name__ == '__main__':
    main()
