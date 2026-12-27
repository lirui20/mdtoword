# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller 打包配置：单文件、无控制台、内嵌 logo 图标。

构建：  pyinstaller --noconfirm md2word.spec
产物：  dist/Markdown转Word批量转换器.exe
"""

import os
import shutil
import zipfile
from PyInstaller.utils.win32.winmanifest import create_application_manifest
from importlib.util import find_spec


PANDOC_EXE = shutil.which('pandoc')
if not PANDOC_EXE:
    raise SystemExit('打包失败：未找到 pandoc，无法生成免安装版本。')
PANDOC_DIR = os.path.dirname(PANDOC_EXE)
WX_DIR = os.path.dirname(find_spec("wx").origin)

# 离线版通过环境变量指定 WebView2 ZIP，根目录即 msedgewebview2.exe 所在目录。
runtime_zip = os.environ.get("MD2WORD_RUNTIME_ZIP")
runtime_data = []
if runtime_zip:
    if os.path.basename(runtime_zip) != "WebView2.zip":
        raise SystemExit("请将离线运行时命名为 WebView2.zip")
    with zipfile.ZipFile(runtime_zip) as package:
        for entry in ("msedgewebview2.exe", "msedge.dll", "EBWebView/x64/EmbeddedBrowserWebView.dll"):
            package.getinfo(entry)
    runtime_data.append((runtime_zip, "."))

PANDOC_DATAS = []
for filename in ('COPYING.rtf', 'COPYRIGHT.txt'):
    path = os.path.join(PANDOC_DIR, filename)
    if os.path.isfile(path):
        PANDOC_DATAS.append((path, 'pandoc'))

# 运行期完全用不到的大体积第三方库，剔除后能显著压缩产物体积。
EXCLUDES = [
    # 科学计算 / 机器学习
    'numpy', 'scipy', 'pandas', 'matplotlib', 'geopandas',
    'sklearn', 'scikit-learn', 'skimage', 'sympy', 'numba',
    'torch', 'torchvision', 'torchmetrics', 'pytorch_lightning', 'lightning',
    'tensorflow', 'tensorflow_intel', 'tensorflow_estimator', 'keras',
    'cv2', 'nltk', 'h5py', 'pyarrow',
    # 其它 GUI 工具包（本项目只用 wxPython）
    'PyQt5', 'PyQt6', 'PySide2', 'PySide6', 'tkinter', '_tkinter',
    # 交互式计算环境
    'IPython', 'ipython', 'jupyter', 'notebook', 'jupyterlab',
    'nbformat', 'nbconvert', 'qtconsole', 'traitlets', 'zmq',
    # 图像处理（仅打包阶段用于生成 .ico，运行时不需要）
    'PIL', 'Pillow',
    # 测试 / 文档工具
    'pytest', 'nose', 'sphinx', 'docutils',
]

a = Analysis(
    ['md2word.py'],
    pathex=[],
    binaries=[(PANDOC_EXE, 'pandoc'),
              (os.path.join(WX_DIR, 'WebView2Loader.dll'), 'wx')],
    datas=[
        ('logo/logo.ico', 'logo'),
        ('logo/logo.png', 'logo'),
        ('pagination.js', '.'),
    ] + PANDOC_DATAS + runtime_data,
    hiddenimports=['wx.dataview'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=EXCLUDES,
    noarchive=False,
)

pyz = PYZ(a.pure)

# 保留 PyInstaller 的兼容性、长路径和公共控件声明。引导程序创建窗口前
# 即声明逐显示器 DPI，避免 Windows 将 96 DPI 位图拉伸到高分屏。
manifest = create_application_manifest().decode("utf-8")
if "</windowsSettings>" not in manifest:
    raise SystemExit("打包失败：PyInstaller 清单缺少 windowsSettings")
manifest = manifest.replace("</windowsSettings>", """
      <dpiAware xmlns="http://schemas.microsoft.com/SMI/2005/WindowsSettings">true/pm</dpiAware>
      <dpiAwareness xmlns="http://schemas.microsoft.com/SMI/2016/WindowsSettings">PerMonitorV2, PerMonitor</dpiAwareness>
    </windowsSettings>""", 1)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='Markdown转Word批量转换器',
    # 已压缩的运行时不再压缩，避免每次启动都解压整个浏览器。
    cdict={'BINARY': 1, 'EXTENSION': 1, 'DATA': 0, 'PYSOURCE': 1,
           'PYMODULE': 1, 'PYZ': 0, 'SYMLINK': 0, 'EXECUTABLE': 1} if runtime_zip else None,
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    manifest=manifest,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon='logo/logo.ico',
)
