# PyInstaller spec — D365 Invoice → PDF UI
# Build (จากโฟลเดอร์ invoice_bot/):   pyinstaller build.spec
# Result:  dist/InvoiceBot_v<เวอร์ชัน>.exe  (เวอร์ชันอยู่ใน version.py)
#
# หมายเหตุ:
# - ใช้เบราว์เซอร์ Microsoft Edge ที่ติดตั้งในเครื่อง (channel="msedge")
#   จึงไม่ต้อง bundle ตัว Chromium ของ Playwright (ขนาดเล็กลงมาก)
# - collect_all('playwright') จะรวม driver ของ Playwright ที่จำเป็นเข้าไปด้วย
# - pathex รวม repo root เพื่อให้หา package ไลบรารีกลาง d365_automation เจอ
# -*- mode: python ; coding: utf-8 -*-
import os
from PyInstaller.utils.hooks import collect_all, collect_submodules

block_cipher = None

# SPECPATH = โฟลเดอร์ของ spec นี้ (invoice_bot/) ; parent = repo root
ROOT = os.path.dirname(SPECPATH)

# อ่านเลขเวอร์ชันจาก version.py -> ชื่อไฟล์ InvoiceBot_v<เวอร์ชัน>.exe
_ver = {}
exec(open(os.path.join(SPECPATH, 'version.py'), encoding='utf-8').read(), _ver)
VERSION = _ver['__version__']

pw_datas, pw_binaries, pw_hidden = collect_all('playwright')

hiddenimports = (
    pw_hidden
    + collect_submodules('openpyxl')
    + collect_submodules('d365_automation')
    + ['bot', 'pandas', 'dotenv']
)

a = Analysis(
    ['ui.py'],
    pathex=[SPECPATH, ROOT],
    binaries=pw_binaries,
    datas=pw_datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name=f'InvoiceBot_v{VERSION}',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,                 # ตั้ง True ชั่วคราวถ้าต้องการดู error ตอน debug
    disable_windowed_traceback=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    # icon='app.ico',
)
