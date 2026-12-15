# -*- coding: utf-8 -*-
"""개발용: 실행 파일 하나로 묶는다. 준비: pip install pyinstaller openpyxl python-pptx"""
import glob, os, subprocess, sys, tempfile
H = os.path.dirname(os.path.abspath(__file__)); R = os.path.dirname(H); W = os.path.join(tempfile.gettempdir(), 'asset_build')
if not os.path.exists(os.path.join(H, 'template.pptx')): subprocess.run([sys.executable, os.path.join(H, 'build_template.py')], check=True)
a = [sys.executable, '-m', 'PyInstaller', '--noconfirm', '--clean', '--onefile', '--windowed', '--name', '전산장비 구매 도우미', '--distpath', R, '--workpath', W, '--specpath', W,
     '--add-data', os.path.join(H, 'template.pptx') + ';.', '--add-data', os.path.join(R, '사용 설명서.txt') + ';.']
for f in glob.glob(os.path.join(R, '데이터', '*.xlsx')):
    if not os.path.basename(f).startswith('~$'): a += ['--add-data', f + ';데이터']
for m in 'numpy pandas PIL lxml defusedxml matplotlib pptx pytest unittest pydoc sqlite3 setuptools asyncio multiprocessing'.split(): a += ['--exclude-module', m]
subprocess.run(a + [os.path.join(H, 'app.py')], check=True, cwd=H)
