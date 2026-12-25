"""Prepare the private WebView2 runtime only for PCs without a usable system runtime."""
import ctypes
import hashlib
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import zipfile


def available(loader, folder=None):
    version = ctypes.c_void_p()
    get_version = loader.GetAvailableCoreWebView2BrowserVersionString
    get_version.argtypes = (ctypes.c_wchar_p, ctypes.POINTER(ctypes.c_void_p))
    get_version.restype = ctypes.c_long
    try:
        hr = get_version(str(folder) if folder else None, ctypes.byref(version))
        return hr == 0 and bool(version.value) and bool(ctypes.wstring_at(version))
    finally:
        if version.value:
            ctypes.windll.ole32.CoTaskMemFree(version)


def _cache(zip_path, base, progress=None):
    # The embedded manifest (including each file's CRC) identifies this build.
    with zipfile.ZipFile(zip_path) as archive:
        files = [f for f in archive.infolist() if not f.is_dir()]
        required = {"msedgewebview2.exe", "msedge.dll", "icudtl.dat", "resources.pak",
                    "EBWebView/x64/EmbeddedBrowserWebView.dll"}
        if not required.issubset(archive.namelist()):
            raise ValueError("内置 WebView2 不完整")
        key = hashlib.sha256(repr([(f.filename, f.file_size, f.CRC) for f in files]).encode()).hexdigest()[:18]
        root = base / key

        def ready():
            return (root / ".ready").is_file() and all(
                (root / f.filename).is_file() and (root / f.filename).stat().st_size == f.file_size
                for f in files)

        if ready():
            return root
        base.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=base, prefix="unpack-") as work:
            stage = Path(work) / "runtime"
            stage.mkdir()
            total = sum(f.file_size for f in files)
            written = 0
            if progress:
                progress(0)
            for f in files:
                path = (stage / f.filename).resolve()
                if not path.is_relative_to(stage.resolve()):
                    raise ValueError("内置 WebView2 路径无效")
                path.parent.mkdir(parents=True, exist_ok=True)
                with archive.open(f) as src, path.open("xb") as dst:
                    while block := src.read(1024 * 1024):
                        dst.write(block)
                        written += len(block)
                        if progress:
                            progress(written * 99 // total)
            if sys.getwindowsversion().build < 22000:
                # Win10: allow WebView2's AppContainer to read/execute only its own files.
                exe = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "icacls.exe"
                subprocess.run([str(exe), str(stage), "/grant", "*S-1-15-2-2:(OI)(CI)(RX)",
                                "*S-1-15-2-1:(OI)(CI)(RX)"], check=True, timeout=30,
                               creationflags=subprocess.CREATE_NO_WINDOW, capture_output=True)
            (stage / ".ready").touch()
            try:
                stage.rename(root)
            except FileExistsError:
                if not ready():
                    # Do not remove a directory which may still belong to another process.
                    root = base / (key + "-" + Path(work).name)
                    stage.rename(root)
        return root


def prepare(bundle, force=False, progress=None):
    """Called before any WebView2 availability check. Never install or register components."""
    archive = Path(bundle) / "WebView2.zip"
    if not archive.is_file():
        if force:
            raise FileNotFoundError(archive)
        return None
    loader = ctypes.WinDLL(str(Path(bundle) / "wx" / "WebView2Loader.dll"))
    if not force and available(loader):
        return None
    base = Path(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()) / "md2word"
    folder = _cache(archive, base / "Runtime", progress)
    os.environ["WEBVIEW2_BROWSER_EXECUTABLE_FOLDER"] = str(folder)
    os.environ["WEBVIEW2_USER_DATA_FOLDER"] = str(base / "OfflineProfile" / folder.name)
    if not available(loader, folder):
        raise RuntimeError("内置 WebView2 加载失败")
    return folder
