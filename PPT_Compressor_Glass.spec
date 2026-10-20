from pathlib import Path
from PyInstaller.utils.hooks import collect_dynamic_libs

project=Path(SPECPATH)
a=Analysis([str(project/'ppt_compressor_app.py')],pathex=[str(project)],
    binaries=collect_dynamic_libs('imageio_ffmpeg'),datas=[(str(project/'assets'),'assets')],
    hiddenimports=['win32timezone'],hookspath=[],hooksconfig={},runtime_hooks=[],
    excludes=['tkinter','numpy','pandas','matplotlib','scipy','IPython','pytest','PIL.ImageQt'],
    noarchive=False,optimize=0)
# Qt uses Windows' own ICU; unrelated ICU libraries on PATH must not be bundled.
a.binaries=[item for item in a.binaries
    if not (Path(item[0]).name.lower().startswith('icu') and item[0].lower().endswith('.dll'))]
pyz=PYZ(a.pure)

single=EXE(pyz,a.scripts,a.binaries,a.datas,[],name='PPT-Compressor-Glass',
    debug=False,bootloader_ignore_signals=False,strip=False,upx=True,console=False,
    disable_windowed_traceback=False,icon=str(project/'assets/compressor.ico'),
    version=str(project/'version_info.txt'))
fast=EXE(pyz,a.scripts,[],exclude_binaries=True,name='PPT-Compressor',
    debug=False,bootloader_ignore_signals=False,strip=False,upx=True,console=False,
    icon=str(project/'assets/compressor.ico'),version=str(project/'version_info.txt'))
collection=COLLECT(fast,a.binaries,a.datas,strip=False,upx=True,name='PPT-Compressor-Glass-Fast')
