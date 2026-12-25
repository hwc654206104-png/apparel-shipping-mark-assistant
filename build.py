from pathlib import Path
import sys
root=Path(__file__).parent
sys.path.insert(0,str(root/'vendor'))
import PyInstaller.__main__
import zxingcpp
native_libs=Path(zxingcpp.__file__).parent.parent/'zxing_cpp.libs'

PyInstaller.__main__.run([
    str(root/'app.py'),
    '--name=箱唛生成助手', '--onefile', '--windowed', '--noconfirm',
    '--distpath='+str(root/'dist'), '--workpath='+str(root/'build'),
    '--specpath='+str(root), '--paths='+str(root), '--paths='+str(root/'vendor'),
    '--icon='+str(root/'assets/app.ico'),
    '--add-data='+str(root/'assets')+';assets',
    '--add-binary='+str(native_libs/'*.dll')+';zxing_cpp.libs',
    '--hidden-import=PySide6.QtTest', '--hidden-import=pypdfium2',
    '--exclude-module=numpy', '--exclude-module=pandas', '--exclude-module=scipy',
    '--exclude-module=matplotlib', '--exclude-module=tkinter', '--exclude-module=IPython',
    '--exclude-module=torch', '--exclude-module=cryptography', '--exclude-module=pytest',
    '--exclude-module=PySide6.QtQml', '--exclude-module=PySide6.QtQuick',
    '--exclude-module=PySide6.QtWebEngineCore', '--exclude-module=PySide6.QtWebEngineWidgets',
    '--exclude-module=PySide6.QtOpenGLWidgets', '--exclude-module=PySide6.QtSql',
])
