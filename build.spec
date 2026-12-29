# PyInstaller spec — автономный .exe конвертера смет ПИР.
#
# ВАЖНО: PyInstaller НЕ умеет кросс-компиляцию. Windows .exe собирается ТОЛЬКО на
# Windows, macOS-бинарь — только на macOS. Для exe под сметчицу запускать на Windows.
#
# Сборка:  pyinstaller build.spec     (результат: dist/summary-estimate[.exe])
#
# В сборку вкладываются template.xlsx (мастер-шаблон оформления) и config.json (дефолты
# формы). Рядом с готовым .exe можно положить свой config.json — он переопределит вложенный.
# Перед сборкой при необходимости перегенерируйте шаблон: python make_template.py
#
# Иконка: положите app.ico в корень проекта — она автоматически вошьётся в exe.
# Нет файла — соберётся со стандартной иконкой (без ошибок).
import os
import sys
_ico = os.path.join(SPECPATH, "app.ico")
_ICON = _ico if os.path.exists(_ico) else None   # иконка самого .exe (в проводнике)

# Версия exe (свойства файла в проводнике) — из version.py, единый источник.
# На не-Windows и при любых проблемах — молча без версии, сборка не падает.
_VERSION = None
try:
    sys.path.insert(0, SPECPATH)
    from version import __version__ as _ver_str, version_tuple as _ver_tuple
    _vt = _ver_tuple()
    from PyInstaller.utils.win32.versioninfo import (
        FixedFileInfo, StringFileInfo, StringStruct, StringTable,
        VarFileInfo, VarStruct, VSVersionInfo,
    )
    _VERSION = VSVersionInfo(
        ffi=FixedFileInfo(
            filevers=_vt, prodvers=_vt, mask=0x3F, flags=0x0,
            OS=0x40004, fileType=0x1, subtype=0x0, date=(0, 0)),
        kids=[StringFileInfo([StringTable("040904B0", [
            StringStruct("CompanyName", ""),
            StringStruct("FileDescription", "Конвертер смет ПИР"),
            StringStruct("FileVersion", _ver_str),
            StringStruct("InternalName", "summary-estimate"),
            StringStruct("OriginalFilename", "summary-estimate.exe"),
            StringStruct("ProductName", "Конвертер смет ПИР"),
            StringStruct("ProductVersion", _ver_str)])]),
            VarFileInfo([VarStruct("Translation", [1033, 1200])])],
    )
except Exception:  # noqa: BLE001 — версия в exe опциональна, не валим сборку
    _VERSION = None

# Иконку окна/панели задач программа грузит в рантайме сама — поэтому кладём её ВНУТРЬ exe.
_datas = [("template.xlsx", "."), ("config.json", ".")]
for _f in ("app.ico", "app_icon.png"):
    _p = os.path.join(SPECPATH, _f)
    if os.path.exists(_p):
        _datas.append((_p, "."))

a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=[],
    datas=_datas,
    hiddenimports=[],
    hookspath=[],
    runtime_hooks=[],
    # из Qt нужны только Core/Gui/Widgets — остальное раздувает exe
    excludes=['pandas', 'numpy', 'PIL', 'matplotlib', 'tkinter', 'pytest',
              'PySide6.QtQml', 'PySide6.QtQuick', 'PySide6.QtNetwork', 'PySide6.QtOpenGL',
              'PySide6.QtSql', 'PySide6.QtTest', 'PySide6.QtXml', 'PySide6.QtDBus'],
    noarchive=False,
)
# программный OpenGL (20 МБ) и переводы Qt, кроме русского, окну не нужны
a.binaries = [b for b in a.binaries if 'opengl32sw' not in b[0].lower()]
a.datas = [d for d in a.datas if 'translations' not in d[0] or d[0].endswith('qtbase_ru.qm')]
pyz = PYZ(a.pure)

_MAC = sys.platform == 'darwin'   # на маке — обычная программа .app, на Windows — один exe
exe = EXE(
    pyz,
    a.scripts,
    *([] if _MAC else [a.binaries, a.datas]),
    exclude_binaries=_MAC,
    name='summary-estimate',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,               # UPX портит библиотеки Qt и злит антивирусы
    console=False,           # десктопное окно без отдельной консоли; ошибки -> окно + error.log
    disable_windowed_traceback=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None if _MAC else _ICON,
    version=_VERSION,
)

if _MAC:
    app = BUNDLE(
        COLLECT(exe, a.binaries, a.datas, name='summary-estimate'),
        name='Конвертер смет.app',
        icon=os.path.join(SPECPATH, 'app.icns'),
        bundle_identifier='neuroestimate.smeta.converter',
        version=_ver_str,
        info_plist={'CFBundleShortVersionString': _ver_str, 'NSHighResolutionCapable': True,
                    'CFBundleDevelopmentRegion': 'ru'},
    )
