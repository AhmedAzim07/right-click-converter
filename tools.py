"""Locating external programs (ffmpeg, LibreOffice, ...) and app paths/config."""
from __future__ import annotations

import glob
import importlib.util
import json
import os
import shutil
import sys
from functools import lru_cache
from pathlib import Path

IS_WIN = sys.platform == "win32"
APP_NAME = "FileConverter"


def data_dir() -> Path:
    if IS_WIN:
        base = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local"))
    else:
        base = Path(os.environ.get("XDG_DATA_HOME", Path.home() / ".local" / "share"))
    d = base / APP_NAME
    d.mkdir(parents=True, exist_ok=True)
    return d


CONFIG_PATH = data_dir() / "config.json"

DEFAULT_CONFIG = {
    "max_parallel": 2,          # how many conversions may run at the same time
    "prefer_office": True,      # use Microsoft Office (if installed) before LibreOffice
    "pdf_image_dpi": 150,       # resolution when turning PDF pages into images
    "jpg_quality": 92,
    "webp_quality": 90,
    "video_crf": 20,            # x264 quality: lower = better/larger (18-24 is sensible)
    "gif_fps": 12,
    "gif_max_width": 720,
    "tools": {},                # filled in by the installer
}


@lru_cache(maxsize=1)
def config() -> dict:
    cfg = json.loads(json.dumps(DEFAULT_CONFIG))
    try:
        cfg.update(json.loads(CONFIG_PATH.read_text(encoding="utf-8")))
    except (OSError, ValueError):
        pass
    return cfg


def save_config(cfg: dict) -> None:
    CONFIG_PATH.write_text(json.dumps(cfg, indent=2), encoding="utf-8")
    config.cache_clear()


# --------------------------------------------------------------------------- #
# External programs
# --------------------------------------------------------------------------- #
def _env(name: str, default: str = "") -> str:
    return os.environ.get(name, default)


def _candidates(tool: str) -> list[str]:
    pf = [_env("ProgramFiles", r"C:\Program Files"), _env("ProgramFiles(x86)", r"C:\Program Files (x86)")]
    la = _env("LOCALAPPDATA")
    home = str(Path.home())
    if tool in ("ffmpeg", "ffprobe"):
        exe = tool + ".exe"
        pats = [
            os.path.join(la, "Microsoft", "WinGet", "Links", exe),
            os.path.join(la, "Microsoft", "WinGet", "Packages", "*FFmpeg*", "**", "bin", exe),
            os.path.join(r"C:\ffmpeg", "bin", exe),
            os.path.join(r"C:\ProgramData\chocolatey\bin", exe),
            os.path.join(home, "scoop", "shims", exe),
            *[os.path.join(p, "ffmpeg", "bin", exe) for p in pf],
        ]
    elif tool == "soffice":
        pats = [os.path.join(p, "LibreOffice", "program", "soffice.exe") for p in pf]
        pats += ["/Applications/LibreOffice.app/Contents/MacOS/soffice"]
    elif tool == "ebook-convert":
        pats = [os.path.join(p, d, "ebook-convert.exe") for p in pf for d in ("Calibre2", "Calibre")]
        pats += ["/Applications/calibre.app/Contents/MacOS/ebook-convert"]
    elif tool == "7z":
        pats = [os.path.join(p, "7-Zip", "7z.exe") for p in pf]
    else:
        pats = []
    return pats


@lru_cache(maxsize=None)
def find_tool(tool: str) -> str | None:
    """Return the full path of an external program, or None."""
    saved = config().get("tools", {}).get(tool)
    if saved and os.path.isfile(saved):
        return saved
    names = {"soffice": ["soffice", "libreoffice"], "7z": ["7z", "7za"]}.get(tool, [tool])
    for n in names:
        p = shutil.which(n)
        if p:
            return p
    for pat in _candidates(tool):
        if not pat:
            continue
        hits = glob.glob(pat, recursive=True) if any(c in pat for c in "*?") else ([pat] if os.path.isfile(pat) else [])
        if hits:
            return sorted(hits)[-1]
    if tool == "ffprobe":                       # usually sits right next to ffmpeg
        ff = find_tool("ffmpeg")
        if ff:
            sib = Path(ff).with_name("ffprobe" + (".exe" if IS_WIN else ""))
            if sib.is_file():
                return str(sib)
    return None


@lru_cache(maxsize=None)
def has_module(name: str) -> bool:
    try:
        return importlib.util.find_spec(name) is not None
    except (ImportError, ValueError):
        return False


@lru_cache(maxsize=None)
def office_app(prog_id: str) -> bool:
    """Is a Microsoft Office COM server (Word.Application, ...) registered?"""
    if not IS_WIN or not has_module("win32com"):
        return False
    try:
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id + r"\CLSID"))
        return True
    except OSError:
        return False


@lru_cache(maxsize=None)
def pandoc_ok() -> bool:
    if has_module("pypandoc"):
        try:
            import pypandoc
            pypandoc.get_pandoc_path()
            return True
        except (OSError, RuntimeError):
            pass
    return shutil.which("pandoc") is not None


@lru_cache(maxsize=None)
def avif_ok() -> bool:
    try:
        from PIL import features
        if features.check("avif"):
            return True
    except Exception:
        pass
    return has_module("pillow_avif")


# Each backend name used in conversions.py -> availability test
BACKENDS = {
    "ffmpeg":   lambda: find_tool("ffmpeg") is not None,
    "soffice":  lambda: find_tool("soffice") is not None,
    "word":     lambda: office_app("Word.Application"),
    "excel":    lambda: office_app("Excel.Application"),
    "powerpoint": lambda: office_app("PowerPoint.Application"),
    "pillow":   lambda: has_module("PIL"),
    "heif":     lambda: has_module("PIL") and has_module("pillow_heif"),
    "avif":     lambda: has_module("PIL") and avif_ok(),
    "pymupdf":  lambda: has_module("fitz") or has_module("pymupdf"),
    "pdf2docx": lambda: has_module("pdf2docx"),
    "pandoc":   pandoc_ok,
    "pandas":   lambda: has_module("pandas"),
    "openpyxl": lambda: has_module("pandas") and has_module("openpyxl"),
    "xlrd":     lambda: has_module("pandas") and has_module("xlrd"),
    "odf":      lambda: has_module("pandas") and has_module("odf"),
    "pyarrow":  lambda: has_module("pandas") and has_module("pyarrow"),
    "tabulate": lambda: has_module("pandas") and has_module("tabulate"),
    "nbconvert": lambda: has_module("nbconvert"),
    "py7zr":    lambda: has_module("py7zr"),
    "7z":       lambda: find_tool("7z") is not None,
    "calibre":  lambda: find_tool("ebook-convert") is not None,
    "fonttools": lambda: has_module("fontTools"),
    "woff2":    lambda: has_module("fontTools") and has_module("brotli"),
    "yaml":     lambda: has_module("yaml"),
    "toml_w":   lambda: has_module("tomli_w"),
    "toml_r":   lambda: sys.version_info >= (3, 11) or has_module("tomli"),
    "native":   lambda: True,
}


@lru_cache(maxsize=None)
def backend_ok(name: str) -> bool:
    try:
        return bool(BACKENDS[name]())
    except Exception:
        return False
