"""Every supported conversion lives here.

A conversion is registered with the @conv(...) decorator:

    @conv(sources, targets, backend, group, priority=0)
    def handler(src: Path, dst: Path, ctx: Context) -> Path | list[Path] | None

* ``backend`` names what must be installed (see tools.BACKENDS). A tuple means
  "all of these", a string with ``|`` means "any of these" (e.g. "word|soffice").
* When several handlers can do the same source->target pair, the one with the
  lowest ``priority`` whose backend is available wins.
* ``group`` decides how the targets are grouped in the right-click menu.
* The handler writes ``dst`` (or returns the path(s) it actually wrote).
"""
from __future__ import annotations

import csv
import gzip
import bz2
import lzma
import io
import json
import os
import shutil
import subprocess
import tarfile
import tempfile
import threading
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterable

import tools
from tools import IS_WIN, backend_ok, config, find_tool

NO_WINDOW = 0x08000000 if IS_WIN else 0  # CREATE_NO_WINDOW: no console pop-ups


class ConversionError(Exception):
    pass


class Cancelled(Exception):
    pass


# --------------------------------------------------------------------------- #
# Runtime context handed to every handler
# --------------------------------------------------------------------------- #
class Context:
    def __init__(self, work: Path, progress: Callable | None = None, slot: int = 0):
        self.work = work                       # scratch directory (deleted afterwards)
        self.slot = slot                       # parallel-run slot number
        self._progress = progress or (lambda frac, text: None)
        self.cancelled = threading.Event()
        self._proc: subprocess.Popen | None = None

    def progress(self, frac: float | None = None, text: str | None = None) -> None:
        self._progress(frac, text)

    def check(self) -> None:
        if self.cancelled.is_set():
            raise Cancelled()

    def cancel(self) -> None:
        self.cancelled.set()
        p = self._proc
        if p and p.poll() is None:
            try:
                p.kill()
            except OSError:
                pass

    def run(self, cmd: list, on_line: Callable[[str], None] | None = None,
            cwd: str | Path | None = None, env: dict | None = None) -> str:
        """Run an external program without a console window; return its stderr."""
        self.check()
        cmd = [str(c) for c in cmd]
        with tempfile.TemporaryFile(dir=self.work) as errf:
            try:
                proc = subprocess.Popen(
                    cmd, stdin=subprocess.DEVNULL, stderr=errf,
                    stdout=subprocess.PIPE if on_line else subprocess.DEVNULL,
                    cwd=cwd, env=env, creationflags=NO_WINDOW)
            except OSError as e:
                raise ConversionError(f"Could not start {cmd[0]}: {e}")
            self._proc = proc
            if on_line:
                for raw in proc.stdout:
                    if self.cancelled.is_set():
                        break
                    try:
                        on_line(raw.decode("utf-8", "replace").strip())
                    except Exception:
                        pass
            while True:
                try:
                    proc.wait(timeout=0.25)
                    break
                except subprocess.TimeoutExpired:
                    if self.cancelled.is_set():
                        proc.kill()
            self._proc = None
            errf.seek(0)
            err = errf.read().decode("utf-8", "replace")
        if self.cancelled.is_set():
            raise Cancelled()
        if proc.returncode != 0:
            tail = "\n".join(err.strip().splitlines()[-12:])
            raise ConversionError(f"{Path(cmd[0]).name} failed (exit code {proc.returncode}).\n\n{tail}")
        return err


# --------------------------------------------------------------------------- #
# Registry
# --------------------------------------------------------------------------- #
@dataclass
class Conv:
    sources: tuple
    targets: tuple
    backend: object
    group: str
    func: Callable
    priority: int = 0

    def available(self) -> bool:
        reqs = self.backend if isinstance(self.backend, tuple) else (self.backend,)
        return all(any(backend_ok(b) for b in r.split("|")) for r in reqs)


CONVERSIONS: list[Conv] = []

# extensions that mean the same thing (never offer "jpeg -> jpg")
ALIASES = {"jpeg": "jpg", "jfif": "jpg", "jpe": "jpg", "tif": "tiff", "aif": "aiff", "yml": "yaml",
           "mpeg": "mpg", "htm": "html", "markdown": "md", "oga": "ogg", "tgz": "tar.gz",
           "ppsx": "pptx", "pps": "ppt", "dib": "bmp", "heif": "heic"}

LABELS = {
    "py": "Python script (.py)", "ipynb": "Jupyter notebook (.ipynb)", "md": "Markdown (.md)",
    "txt": "Plain text (.txt)", "html": "Web page (.html)", "tex": "LaTeX (.tex)", "rst": "reStructuredText (.rst)",
    "pdf": "PDF", "docx": "Word (.docx)", "doc": "Word 97-2003 (.doc)", "odt": "OpenDocument text (.odt)",
    "rtf": "Rich text (.rtf)", "xlsx": "Excel (.xlsx)", "xls": "Excel 97-2003 (.xls)",
    "ods": "OpenDocument sheet (.ods)", "pptx": "PowerPoint (.pptx)", "ppt": "PowerPoint 97-2003 (.ppt)",
    "odp": "OpenDocument slides (.odp)", "csv": "CSV", "tsv": "TSV (tab separated)", "json": "JSON",
    "parquet": "Parquet", "yaml": "YAML", "toml": "TOML", "epub": "EPUB", "mobi": "MOBI (Kindle)",
    "azw3": "AZW3 (Kindle)", "tar.gz": "TAR.GZ", "jpg": "JPG", "ico": "ICO (icon)",
    "gif": "GIF (animated)", "m4a": "M4A (AAC)", "aac": "AAC", "woff2": "WOFF2", "ttf": "TTF / OTF",
}

def label(target: str) -> str:
    return LABELS.get(target, target.upper())


def conv(sources: Iterable[str], targets: Iterable[str], backend, group: str, priority: int = 0):
    def deco(fn):
        CONVERSIONS.append(Conv(tuple(sources), tuple(targets), backend, group, fn, priority))
        return fn
    return deco


def canon(ext: str) -> str:
    ext = ext.lower().lstrip(".")
    return ALIASES.get(ext, ext)


def file_ext(path: Path) -> str:
    return path.suffix.lower().lstrip(".")


def _office_priority(p: int) -> int:
    return p if config().get("prefer_office", True) else p + 20


def _sorted(cands: list[Conv]) -> list[Conv]:
    return sorted(cands, key=lambda c: c.priority)


def handler_for(src_ext: str, target: str) -> Conv | None:
    src_ext = src_ext.lower()
    cands = [c for c in CONVERSIONS if src_ext in c.sources and target in c.targets and c.available()]
    return _sorted(cands)[0] if cands else None


def targets_for(src_ext: str) -> list[tuple[str, str]]:
    """[(target, group)] available for a source extension, in menu order."""
    src_ext = src_ext.lower()
    seen, out = set(), []
    for c in CONVERSIONS:
        if src_ext in c.sources and c.available():
            for t in c.targets:
                if t in seen or canon(t) == canon(src_ext):
                    continue
                seen.add(t)
                out.append((t, c.group))
    return out


def all_source_exts() -> list[str]:
    exts = []
    for c in CONVERSIONS:
        for s in c.sources:
            if s not in exts:
                exts.append(s)
    return exts


# --------------------------------------------------------------------------- #
# Small helpers
# --------------------------------------------------------------------------- #
def tgt(dst: Path) -> str:
    n = dst.name.lower()
    return "tar.gz" if n.endswith(".tar.gz") else file_ext(dst)


def _quiet(cmd: list) -> subprocess.CompletedProcess:
    return subprocess.run([str(c) for c in cmd], capture_output=True, stdin=subprocess.DEVNULL,
                          creationflags=NO_WINDOW)


def run_chain(src: Path, dst: Path, ctx: Context, via: str) -> None:
    """src -> intermediate .via -> dst, using the best handlers for each step."""
    mid_dir = ctx.work / "chain"
    mid_dir.mkdir(exist_ok=True)
    mid = mid_dir / f"{dst.stem}.{via}"
    first = handler_for(file_ext(src), via)
    second = handler_for(via, tgt(dst))
    if not first or not second:
        raise ConversionError(f"No way to convert via .{via}")
    first.func(src, mid, ctx)
    second.func(mid, dst, ctx)


# =========================================================================== #
# AUDIO / VIDEO  (ffmpeg)
# =========================================================================== #
VIDEO_SRC = ["mp4", "mkv", "avi", "mov", "webm", "wmv", "flv", "m4v", "mpg", "mpeg", "3gp", "3g2",
             "mts", "m2ts", "ogv", "vob", "asf", "f4v", "rmvb", "divx", "mxf"]
AUDIO_SRC = ["mp3", "wav", "flac", "aac", "m4a", "ogg", "oga", "opus", "wma", "aiff", "aif", "ac3",
             "amr", "ape", "wv", "mka", "m4b", "caf", "dts", "mp2", "spx", "au"]
VIDEO_TGT = ["mp4", "mkv", "mov", "avi", "webm", "wmv", "flv", "mpg", "gif"]
AUDIO_TGT = ["mp3", "wav", "flac", "m4a", "aac", "ogg", "opus", "wma", "aiff", "ac3"]

ANY = None
VCOPY = {  # target: (video codecs that can be copied, audio codecs that can be copied)
    "mp4": ({"h264", "hevc", "av1"}, {"aac", "mp3", "ac3", "eac3", "alac"}),
    "mov": ({"h264", "hevc", "prores", "mjpeg"}, {"aac", "mp3", "alac", "ac3", "pcm_s16le", "pcm_s24le"}),
    "mkv": (ANY, ANY),
    "webm": ({"vp8", "vp9", "av1"}, {"vorbis", "opus"}),
    "flv": ({"h264"}, {"aac", "mp3"}),
}
AUDIO_COPY = {"mp3": {"mp3"}, "m4a": {"aac", "alac"}, "aac": {"aac"}, "opus": {"opus"},
              "ogg": {"vorbis", "opus"}, "flac": {"flac"}, "wav": {"pcm_s16le"}, "ac3": {"ac3"}}
AUDIO_ENC = {
    "mp3": ["-c:a", "libmp3lame", "-q:a", "0"],
    "wav": ["-c:a", "pcm_s16le"],
    "flac": ["-c:a", "flac"],
    "m4a": ["-c:a", "aac", "-b:a", "256k"],
    "aac": ["-c:a", "aac", "-b:a", "256k"],
    "ogg": ["-c:a", "libvorbis", "-q:a", "6"],
    "opus": ["-c:a", "libopus", "-b:a", "160k"],
    "wma": ["-c:a", "wmav2", "-b:a", "192k"],
    "aiff": ["-c:a", "pcm_s16be"],
    "ac3": ["-c:a", "ac3", "-b:a", "448k"],
}
MPEG_RATES = [(23.976, "24000/1001"), (24, "24"), (25, "25"), (29.97, "30000/1001"), (30, "30"),
              (50, "50"), (59.94, "60000/1001"), (60, "60")]


def _rate(s: str | None) -> float | None:
    try:
        n, d = (s or "").split("/")
        v = float(n) / float(d)
        return v if 0 < v < 1000 else None
    except (ValueError, ZeroDivisionError):
        return None


def probe(src: Path) -> dict:
    info = {"duration": None, "vcodec": None, "fps": None, "acodecs": [], "channels": 0,
            "scodecs": [], "known": False}
    exe = find_tool("ffprobe")
    if not exe:
        return info
    r = _quiet([exe, "-v", "error", "-show_entries",
                "stream=codec_type,codec_name,channels,channel_layout,sample_rate,avg_frame_rate,r_frame_rate:"
                "stream_disposition=attached_pic:format=duration", "-of", "json", src])
    try:
        data = json.loads(r.stdout or b"{}")
    except ValueError:
        return info
    info["known"] = True
    try:
        info["duration"] = float(data.get("format", {}).get("duration"))
    except (TypeError, ValueError):
        pass
    for s in data.get("streams", []):
        typ, name = s.get("codec_type"), s.get("codec_name")
        if typ == "video" and not s.get("disposition", {}).get("attached_pic") and not info["vcodec"]:
            info["vcodec"] = name
            info["fps"] = _rate(s.get("avg_frame_rate")) or _rate(s.get("r_frame_rate"))
        elif typ == "audio":
            info["acodecs"].append(name)
            if len(info["acodecs"]) == 1:
                info["channels"] = int(s.get("channels") or 0)
                info["layout"] = s.get("channel_layout") or ""
                try:
                    info["sample_rate"] = int(s.get("sample_rate") or 0)
                except ValueError:
                    info["sample_rate"] = 0
        elif typ == "subtitle":
            info["scodecs"].append(name)
    return info


def audio_fixups(codec: str, info: dict) -> list:
    """Work around encoder limits (sample rate / channel layouts)."""
    args = []
    if codec in ("wmav2", "mp2", "libmp3lame", "ac3") and info.get("sample_rate", 0) > 48000:
        args += ["-ar", "48000"]
    if codec in ("wmav2", "mp2", "libmp3lame") and info.get("channels", 0) > 2:
        args += ["-ac", "2"]
    if codec == "libopus" and "(side)" in info.get("layout", ""):
        args += ["-af", "channelmap=channel_layout=" + info["layout"].replace("(side)", "")]
    return args


def run_ffmpeg(src: Path, dst: Path, out_args: list, ctx: Context, info: dict, what: str) -> None:
    ff = find_tool("ffmpeg")
    dur = info.get("duration")

    def on_line(line: str):
        if line.startswith(("out_time_us=", "out_time_ms=")) and dur:
            try:
                ctx.progress(min(1.0, int(line.split("=")[1]) / 1e6 / dur), None)
            except ValueError:
                pass

    ctx.progress(None if not dur else 0.0, what)
    if dst.exists():
        dst.unlink()
    ctx.run([ff, "-hide_banner", "-nostdin", "-y", "-i", src, *out_args,
             "-progress", "pipe:1", "-nostats", dst], on_line=on_line)


def _video_encode_args(t: str, info: dict, copy_v: bool, copy_a: bool) -> list:
    cfg = config()
    crf = str(cfg.get("video_crf", 20))
    even = ["-vf", "scale=trunc(iw/2)*2:trunc(ih/2)*2"]
    fps = info.get("fps")
    V = {
        "x264": ["-c:v", "libx264", "-preset", "medium", "-crf", crf, "-pix_fmt", "yuv420p", *even],
        "vp9": ["-c:v", "libvpx-vp9", "-crf", "32", "-b:v", "0", "-row-mt", "1", "-deadline", "good",
                "-cpu-used", "2", "-pix_fmt", "yuv420p"],
        "xvid": ["-c:v", "mpeg4", "-vtag", "XVID", "-q:v", "3", *even],
        "wmv2": ["-c:v", "wmv2", "-b:v", "5M", *even],
        "mpeg2": ["-c:v", "mpeg2video", "-q:v", "3", "-pix_fmt", "yuv420p", *even],
    }
    A = {
        "aac": ["-c:a", "aac", "-b:a", "192k"],
        "opus": ["-c:a", "libopus", "-b:a", "128k", *audio_fixups("libopus", info)],
        "mp3": ["-c:a", "libmp3lame", "-q:a", "2", *audio_fixups("libmp3lame", info)],
        "wma": ["-c:a", "wmav2", "-b:a", "192k", *audio_fixups("wmav2", info)],
        "mp2": ["-c:a", "mp2", "-b:a", "224k", *audio_fixups("mp2", info)],
    }
    plan = {  # target: (video encoder, audio encoder, map all audio?)
        "mp4": ("x264", "aac", True), "mov": ("x264", "aac", True), "mkv": ("x264", "aac", True),
        "webm": ("vp9", "opus", True), "avi": ("xvid", "mp3", False), "wmv": ("wmv2", "wma", False),
        "flv": ("x264", "aac", False), "mpg": ("mpeg2", "mp2", False),
    }[t]
    args = ["-map", "0:V:0", "-map", "0:a?" if plan[2] else "0:a:0?"]
    args += ["-c:v", "copy"] if copy_v else V[plan[0]]
    args += ["-c:a", "copy"] if copy_a else A[plan[1]]
    if copy_v and info.get("vcodec") == "hevc" and t in ("mp4", "mov"):
        args += ["-tag:v", "hvc1"]
    if t == "mpg" and not copy_v:
        rate = min(MPEG_RATES, key=lambda r: abs(r[0] - (fps or 25)))[1]
        args += ["-r", rate]
    elif t in ("avi", "wmv") and not copy_v:
        args += ["-r", f"{min(fps or 30, 60):.3f}"]
    if t in ("mp4", "mov"):
        args += ["-movflags", "+faststart"]
    return args


@conv(VIDEO_SRC, VIDEO_TGT, "ffmpeg", "Video")
def ff_video(src: Path, dst: Path, ctx: Context):
    t = tgt(dst)
    info = probe(src)
    if info["known"] and not info["vcodec"]:
        raise ConversionError("This file has no video stream.")
    what = f"Converting to {t.upper()}"
    if t == "gif":
        cfg = config()
        fps, w = cfg.get("gif_fps", 12), cfg.get("gif_max_width", 720)
        vf = (f"fps={fps},scale='min({w},iw)':-1:flags=lanczos,split[a][b];"
              f"[a]palettegen=stats_mode=diff[p];[b][p]paletteuse=dither=bayer:bayer_scale=5")
        return run_ffmpeg(src, dst, ["-map", "0:V:0", "-vf", vf, "-loop", "0", "-an"], ctx, info, what)

    # 1) Fast path: copy streams that the target container accepts as-is (seconds, no quality loss).
    if info["known"] and t in VCOPY:
        vset, aset = VCOPY[t]
        copy_v = vset is ANY or info["vcodec"] in vset
        copy_a = aset is ANY or all(a in aset for a in info["acodecs"])
        if t == "mkv":
            args = ["-map", "0", "-map", "-0:d", "-c", "copy"]
            if "mov_text" in info["scodecs"]:
                args += ["-c:s", "srt"]
            try:
                return run_ffmpeg(src, dst, args, ctx, info, f"Remuxing to {t.upper()}")
            except ConversionError:
                pass
        elif copy_v or copy_a:
            try:
                return run_ffmpeg(src, dst, _video_encode_args(t, info, copy_v, copy_a), ctx, info,
                                  f"Remuxing to {t.upper()}" if copy_v and copy_a else what)
            except ConversionError:
                pass
    # 2) Full re-encode.
    run_ffmpeg(src, dst, _video_encode_args(t, info, False, False), ctx, info, what)


@conv(VIDEO_SRC + AUDIO_SRC, AUDIO_TGT, "ffmpeg", "Audio")
def ff_audio(src: Path, dst: Path, ctx: Context):
    t = tgt(dst)
    info = probe(src)
    if info["known"] and not info["acodecs"]:
        raise ConversionError("This file has no audio track.")
    base = ["-map", "0:a:0", "-vn", "-sn", "-dn"]
    what = f"Converting to {t.upper()}"
    if info["acodecs"] and info["acodecs"][0] in AUDIO_COPY.get(t, ()):
        try:
            return run_ffmpeg(src, dst, base + ["-c:a", "copy"], ctx, info, f"Extracting {t.upper()}")
        except ConversionError:
            pass
    enc = AUDIO_ENC[t]
    try:
        run_ffmpeg(src, dst, base + enc + audio_fixups(enc[1], info), ctx, info, what)
    except ConversionError:
        if info.get("channels", 0) <= 2:
            raise
        run_ffmpeg(src, dst, base + enc + ["-ac", "2"], ctx, info, what + " (stereo)")  # last resort


@conv(["srt", "vtt", "ass", "ssa"], ["srt", "vtt", "ass"], "ffmpeg", "Subtitle")
def ff_subs(src: Path, dst: Path, ctx: Context):
    run_ffmpeg(src, dst, [], ctx, {}, "Converting subtitles")


# =========================================================================== #
# OFFICE DOCUMENTS  (Microsoft Office via COM, or LibreOffice headless)
# =========================================================================== #
WORD_SRC = ["docx", "doc", "docm", "dotx", "dot", "odt", "rtf", "txt", "wpd", "wps", "html", "htm"]
WORD_TGT = ["pdf", "docx", "odt", "rtf", "doc", "txt", "html"]
CALC_SRC = ["xlsx", "xls", "xlsm", "xlsb", "ods", "csv"]
CALC_TGT = ["pdf", "xlsx", "ods", "xls", "csv", "html"]
IMPRESS_SRC = ["pptx", "ppt", "pptm", "ppsx", "pps", "odp"]
IMPRESS_TGT = ["pdf", "pptx", "odp", "ppt"]


def _com(prog_id: str):
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    return win32com.client.DispatchEx(prog_id)


WORD_FMT = {"pdf": 17, "docx": 16, "doc": 0, "rtf": 6, "odt": 23, "txt": 7, "html": 10}


@conv([e for e in WORD_SRC if e not in ("txt", "wpd", "wps")], WORD_TGT, "word", "Document",
      priority=_office_priority(10))
def word_convert(src: Path, dst: Path, ctx: Context):
    ctx.progress(None, "Converting with Microsoft Word")
    app = _com("Word.Application")
    try:
        app.Visible = False
        app.DisplayAlerts = 0
        doc = app.Documents.Open(str(src.resolve()), False, True, False)  # ConfirmConversions, ReadOnly, AddToRecent
        try:
            if tgt(dst) == "txt":
                doc.SaveAs2(str(dst.resolve()), FileFormat=7, Encoding=65001)
            else:
                doc.SaveAs2(str(dst.resolve()), FileFormat=WORD_FMT[tgt(dst)])
        finally:
            doc.Close(False)
    finally:
        app.Quit()


EXCEL_FMT = {"xlsx": 51, "xls": 56, "csv": 62, "ods": 60, "html": 44}


@conv(CALC_SRC, CALC_TGT, "excel", "Spreadsheet", priority=_office_priority(10))
def excel_convert(src: Path, dst: Path, ctx: Context):
    ctx.progress(None, "Converting with Microsoft Excel")
    app = _com("Excel.Application")
    try:
        app.Visible = False
        app.DisplayAlerts = False
        wb = app.Workbooks.Open(str(src.resolve()), 0, True)  # UpdateLinks=0, ReadOnly
        try:
            if tgt(dst) == "pdf":
                wb.ExportAsFixedFormat(0, str(dst.resolve()))
            else:
                wb.SaveAs(str(dst.resolve()), EXCEL_FMT[tgt(dst)])
        finally:
            wb.Close(False)
    finally:
        app.Quit()


PPT_FMT = {"pptx": 24, "ppt": 1, "pdf": 32, "odp": 35}


@conv(IMPRESS_SRC, IMPRESS_TGT, "powerpoint", "Presentation", priority=_office_priority(10))
def ppt_convert(src: Path, dst: Path, ctx: Context):
    ctx.progress(None, "Converting with Microsoft PowerPoint")
    app = _com("PowerPoint.Application")
    try:
        pres = app.Presentations.Open(str(src.resolve()), True, False, False)  # ReadOnly, Untitled, WithWindow
        try:
            pres.SaveAs(str(dst.resolve()), PPT_FMT[tgt(dst)])
        finally:
            pres.Close()
    finally:
        app.Quit()


LO_FILTERS = {
    ("writer", "txt"): "txt:Text (encoded):UTF8",
    ("calc", "csv"): "csv:Text - txt - csv (StarCalc):44,34,76,1",
    ("writer", "html"): "html:XHTML Writer File:UTF8",
}
LO_INFILTER = {"csv": "CSV:44,34,76,1", "html": "HTML (StarWriter)", "htm": "HTML (StarWriter)"}


def _soffice(src: Path, dst: Path, ctx: Context, kind: str):
    exe = find_tool("soffice")
    t = tgt(dst)
    out = ctx.work / "lo_out"
    shutil.rmtree(out, ignore_errors=True)
    out.mkdir()
    # A private profile per parallel slot lets several conversions run at once
    # and works even while you have LibreOffice open yourself.
    profile = (tools.data_dir() / f"lo_profile_{ctx.slot}").resolve().as_uri()
    cmd = [exe, f"-env:UserInstallation={profile}", "--headless", "--nologo", "--norestore",
           "--nodefault", "--nolockcheck"]
    if file_ext(src) in LO_INFILTER:
        cmd += [f"--infilter={LO_INFILTER[file_ext(src)]}"]
    cmd += ["--convert-to", LO_FILTERS.get((kind, t), t), "--outdir", out, src]
    ctx.progress(None, "Converting with LibreOffice")
    ctx.run(cmd)
    produced = [p for p in out.iterdir() if p.is_file()]
    if not produced:
        raise ConversionError("LibreOffice did not produce an output file (the format may not be supported "
                              "for this document).")
    shutil.move(str(produced[0]), dst)


@conv(WORD_SRC, WORD_TGT + ["epub"], "soffice", "Document", priority=20)
def lo_writer(src, dst, ctx):
    _soffice(src, dst, ctx, "writer")


@conv(CALC_SRC + ["tsv"], CALC_TGT, "soffice", "Spreadsheet", priority=20)
def lo_calc(src, dst, ctx):
    _soffice(src, dst, ctx, "calc")


@conv(IMPRESS_SRC + ["key"], IMPRESS_TGT, "soffice", "Presentation", priority=20)
def lo_impress(src, dst, ctx):
    _soffice(src, dst, ctx, "impress")


@conv(["vsd", "vsdx", "odg", "cdr", "pub", "wmf", "emf"], ["pdf", "png", "svg"], "soffice", "Document", priority=20)
def lo_draw(src, dst, ctx):
    _soffice(src, dst, ctx, "draw")


# =========================================================================== #
# IMAGES  (Pillow, pillow-heif, PyMuPDF for SVG)
# =========================================================================== #
IMG_SRC = ["png", "jpg", "jpeg", "jfif", "jpe", "webp", "bmp", "dib", "gif", "tif", "tiff", "ico",
           "tga", "psd", "ppm", "pgm", "pbm", "pcx", "dds", "icns", "jp2", "qoi"]
IMG_TGT = ["png", "jpg", "webp", "bmp", "gif", "tiff", "ico"]
ANIMATED_TARGETS = {"gif", "webp", "png"}


def _fitz():
    try:
        import pymupdf
        return pymupdf
    except ImportError:
        import fitz
        return fitz


def open_image(src: Path):
    from PIL import Image
    e = file_ext(src)
    if e in ("heic", "heif"):
        import pillow_heif
        pillow_heif.register_heif_opener()
    if e == "avif":
        from PIL import features
        if not features.check("avif"):
            import pillow_avif  # noqa: F401  (registers the AVIF plugin)
    if e == "svg":
        return Image.open(io.BytesIO(_svg_png_bytes(src)))
    Image.MAX_IMAGE_PIXELS = None
    return Image.open(src)


def _svg_png_bytes(src: Path) -> bytes:
    fitz = _fitz()
    doc = fitz.open(src)
    page = doc[0]
    longest = max(page.rect.width, page.rect.height) or 1
    zoom = min(8.0, max(2.0, 2048 / longest))
    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=True)
    return pix.tobytes("png")


def _rgbish(im):
    """Convert exotic modes (CMYK, 16-bit, palette...) to RGB or RGBA."""
    if im.mode in ("RGB", "RGBA"):
        return im
    if im.mode.startswith("I"):
        return im.convert("I").point(lambda v: v * (1 / 256)).convert("L").convert("RGB")
    if im.mode in ("LA", "PA") or (im.mode == "P" and "transparency" in im.info):
        return im.convert("RGBA")
    return im.convert("RGB")


def _flatten(im, bg=(255, 255, 255)):
    from PIL import Image
    im = _rgbish(im)
    if im.mode == "RGBA":
        base = Image.new("RGB", im.size, bg)
        base.paste(im, mask=im.split()[-1])
        return base
    return im.convert("RGB")


def save_image(im, dst: Path, src_info: dict | None = None):
    from PIL import ImageOps, ImageSequence
    cfg = config()
    t = tgt(dst)
    info = src_info or im.info
    animated = getattr(im, "n_frames", 1) > 1 and getattr(im, "is_animated", False)
    icc = info.get("icc_profile")
    extra = {"icc_profile": icc} if icc and t in ("jpg", "png", "webp", "tiff", "avif") else {}

    if animated and t in ANIMATED_TARGETS:
        frames = [f.convert("RGBA") for f in ImageSequence.Iterator(im)]
        durations = []
        for f in ImageSequence.Iterator(im):
            durations.append(f.info.get("duration", info.get("duration", 100)) or 100)
        opts = {"save_all": True, "append_images": frames[1:], "duration": durations, "loop": info.get("loop", 0)}
        if t == "webp":
            opts.update(quality=cfg.get("webp_quality", 90))
        if t == "gif":
            opts.update(disposal=2, optimize=False)
        frames[0].save(dst, format={"jpg": "JPEG"}.get(t, t.upper()), **opts)
        return

    im = ImageOps.exif_transpose(im)
    if t == "jpg":
        _flatten(im).save(dst, "JPEG", quality=cfg.get("jpg_quality", 92), optimize=True, subsampling=0
                          if cfg.get("jpg_quality", 92) >= 90 else 2, **extra)
    elif t == "bmp":
        (im if im.mode in ("RGB", "L", "1", "P") else _flatten(im)).save(dst, "BMP")
    elif t == "ico":
        from PIL import Image
        im = _rgbish(im).convert("RGBA")
        side = max(im.size)
        sq = Image.new("RGBA", (side, side), (0, 0, 0, 0))
        sq.paste(im, ((side - im.width) // 2, (side - im.height) // 2))
        if side > 256:
            sq = sq.resize((256, 256), Image.LANCZOS)
            side = 256
        sizes = [(s, s) for s in (16, 24, 32, 48, 64, 128, 256) if s <= side] or [(side, side)]
        sq.save(dst, "ICO", sizes=sizes)
    elif t == "webp":
        _rgbish(im).save(dst, "WEBP", quality=cfg.get("webp_quality", 90), method=5, **extra)
    elif t == "avif":
        _rgbish(im).save(dst, "AVIF", quality=80, **extra)
    elif t == "gif":
        (im if im.mode in ("P", "L", "1") else _rgbish(im)).save(dst, "GIF")
    elif t == "tiff":
        (im.convert("RGBA") if im.mode == "P" else im).save(dst, "TIFF", compression="tiff_lzw", **extra)
    elif t == "png":
        if im.mode not in ("1", "L", "LA", "I", "I;16", "P", "RGB", "RGBA"):
            im = _rgbish(im)
        im.save(dst, "PNG", optimize=True, **extra)
    else:
        im.save(dst)


def images_to_pdf(src: Path, dst: Path):
    from PIL import ImageOps, ImageSequence
    im = open_image(src)
    pages = [_flatten(ImageOps.exif_transpose(f.copy())) for f in ImageSequence.Iterator(im)]
    if file_ext(src) == "gif":
        pages = pages[:1]
    pages[0].save(dst, "PDF", save_all=True, append_images=pages[1:], resolution=96.0)


@conv(IMG_SRC, IMG_TGT, "pillow", "Image")
def img_convert(src, dst, ctx):
    ctx.progress(None, "Converting image")
    im = open_image(src)
    save_image(im, dst)


@conv(["heic", "heif"], IMG_TGT, "heif", "Image")
def heic_convert(src, dst, ctx):
    img_convert(src, dst, ctx)


@conv(["avif"], IMG_TGT, "avif", "Image")
def avif_src_convert(src, dst, ctx):
    img_convert(src, dst, ctx)


@conv(IMG_SRC + ["heic", "heif"], ["avif"], "avif", "Image")
def to_avif(src, dst, ctx):
    if file_ext(src) in ("heic", "heif") and not backend_ok("heif"):
        raise ConversionError("HEIC support (pillow-heif) is not installed.")
    img_convert(src, dst, ctx)


conv(["gif"], [t for t in VIDEO_TGT if t != "gif"], "ffmpeg", "Video")(ff_video)
conv(["webp"], ["mp4", "webm", "gif"], "ffmpeg", "Video", priority=50)(ff_video)


@conv(["svg"], ["png", "jpg", "webp", "ico", "bmp", "tiff"], ("pymupdf", "pillow"), "Image")
def svg_convert(src, dst, ctx):
    img_convert(src, dst, ctx)


@conv(["svg"], ["pdf"], "pymupdf", "Document")
def svg_pdf(src, dst, ctx):
    fitz = _fitz()
    doc = fitz.open(src)
    dst.write_bytes(doc.convert_to_pdf())


@conv(IMG_SRC, ["pdf"], "pillow", "Document")
def img_pdf(src, dst, ctx):
    ctx.progress(None, "Creating PDF")
    images_to_pdf(src, dst)


conv(["heic", "heif"], ["pdf"], "heif", "Document")(img_pdf)
conv(["avif"], ["pdf"], "avif", "Document")(img_pdf)


# =========================================================================== #
# PDF  (PyMuPDF, pdf2docx)
# =========================================================================== #
@conv(["pdf"], ["docx"], "pdf2docx", "Document")
def pdf_docx(src, dst, ctx):
    from pdf2docx import Converter
    ctx.progress(None, "Converting PDF to Word (this can take a while)")
    cv = Converter(str(src))
    try:
        cv.convert(str(dst))
    finally:
        cv.close()


@conv(["pdf"], ["txt"], "pymupdf", "Document")
def pdf_txt(src, dst, ctx):
    fitz = _fitz()
    doc = fitz.open(src)
    with open(dst, "w", encoding="utf-8") as f:
        for i, page in enumerate(doc):
            ctx.check()
            ctx.progress((i + 1) / doc.page_count, f"Extracting text, page {i + 1}/{doc.page_count}")
            f.write(page.get_text())
            f.write("\n\f\n")


@conv(["pdf"], ["png", "jpg", "webp", "tiff"], "pymupdf", "Image")
def pdf_images(src, dst, ctx):
    """One image per page. Multi-page PDFs produce a folder '<name> (pages)'."""
    fitz = _fitz()
    doc = fitz.open(src)
    dpi = config().get("pdf_image_dpi", 150)
    t = tgt(dst)
    n = doc.page_count
    if n == 0:
        raise ConversionError("The PDF has no pages.")
    folder = dst if n == 1 else dst.parent / f"{dst.stem} ({t} pages)"
    if n > 1:
        folder.mkdir()
    for i, page in enumerate(doc):
        ctx.check()
        ctx.progress(i / n, f"Rendering page {i + 1}/{n}")
        pix = page.get_pixmap(dpi=dpi, alpha=False)
        out = dst if n == 1 else folder / f"{dst.stem}_page{i + 1:0{len(str(n))}d}.{t}"
        if t == "png":
            pix.save(str(out))
        else:
            from PIL import Image
            im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            save_image(im, out)
    return folder


# =========================================================================== #
# MARKUP / TEXT DOCUMENTS  (pandoc)
# =========================================================================== #
PANDOC_READ = {"md": "markdown", "markdown": "markdown", "html": "html", "htm": "html", "docx": "docx",
               "odt": "odt", "epub": "epub", "rst": "rst", "tex": "latex", "org": "org", "ipynb": "ipynb",
               "textile": "textile", "rtf": "rtf", "typ": "typst", "fb2": "fb2", "wiki": "mediawiki",
               "opml": "opml", "dbk": "docbook", "csv": "csv"}
PANDOC_WRITE = {"docx": "docx", "odt": "odt", "html": "html", "epub": "epub3", "rst": "rst", "tex": "latex",
                "txt": "plain", "md": "gfm", "ipynb": "ipynb", "pptx": "pptx", "org": "org", "typ": "typst",
                "adoc": "asciidoc"}


def pandoc_exe() -> str:
    try:
        import pypandoc
        return pypandoc.get_pandoc_path()
    except Exception:
        return shutil.which("pandoc") or "pandoc"


def pandoc(src: Path, dst: Path, ctx: Context):
    t = tgt(dst)
    args = [pandoc_exe(), str(src.resolve()), "-f", PANDOC_READ[file_ext(src)], "-t", PANDOC_WRITE[t],
            "-o", dst.name, "--resource-path", str(src.parent.resolve())]
    if t in ("html", "epub", "docx", "odt", "pptx", "tex", "rst", "typ", "ipynb"):
        args += ["--standalone"]
    if t == "html":
        args += ["--embed-resources", "--metadata", f"pagetitle={dst.stem}"]
    if t in ("md", "rst", "org", "txt", "typ", "adoc"):
        args += ["--wrap=none"]
        if file_ext(src) in ("docx", "odt", "epub", "ipynb", "rtf", "html", "htm"):
            args += [f"--extract-media={dst.stem}_media"]
    ctx.progress(None, "Converting with pandoc")
    ctx.run(args, cwd=dst.parent)


MARKUP_SRC = ["md", "markdown", "rst", "tex", "org", "textile", "typ", "wiki", "dbk"]


@conv(["md", "markdown"], ["docx", "html", "odt", "epub", "pptx", "rst", "tex", "txt", "ipynb"],
      "pandoc", "Document")
def md_convert(src, dst, ctx):
    pandoc(src, dst, ctx)


@conv(["rst", "tex", "org", "textile", "typ", "wiki", "dbk"], ["md", "docx", "html", "odt", "epub", "txt"],
      "pandoc", "Document")
def markup_convert(src, dst, ctx):
    pandoc(src, dst, ctx)


@conv(["docx", "odt", "rtf", "html", "htm"], ["md", "epub", "tex"], "pandoc", "Document")
def doc_markup(src, dst, ctx):
    pandoc(src, dst, ctx)


@conv(["html", "htm", "epub"], ["docx", "txt", "md"], "pandoc", "Document", priority=30)
def html_pandoc(src, dst, ctx):
    pandoc(src, dst, ctx)


@conv(["epub"], ["html"], "pandoc", "Document", priority=30)
def epub_html(src, dst, ctx):
    pandoc(src, dst, ctx)


# =========================================================================== #
# JUPYTER NOTEBOOKS  (native, nbconvert, pandoc)
# =========================================================================== #
def _src_text(cell) -> str:
    s = cell.get("source", "")
    return "".join(s) if isinstance(s, list) else s


@conv(["ipynb"], ["py"], "native", "Notebook")
def ipynb_py(src, dst, ctx):
    """Notebook -> script in the 'percent' format (# %%), which VS Code, Spyder,
    PyCharm and jupytext all understand as cells. Magics/shell lines are commented out."""
    nb = json.loads(src.read_text(encoding="utf-8"))
    out = []
    for cell in nb.get("cells", []):
        text = _src_text(cell).rstrip("\n")
        ctype = cell.get("cell_type")
        if ctype == "code":
            lines = [("# " + l) if l.lstrip().startswith(("%", "!")) else l for l in text.splitlines()]
            out.append("# %%\n" + "\n".join(lines))
        elif ctype == "markdown":
            out.append("# %% [markdown]\n" + "\n".join(("# " + l).rstrip() for l in text.splitlines()))
        else:
            out.append("# %% [raw]\n" + "\n".join(("# " + l).rstrip() for l in text.splitlines()))
    dst.write_text("\n\n".join(out) + "\n", encoding="utf-8")


@conv(["py"], ["ipynb"], "native", "Notebook")
def py_ipynb(src, dst, ctx):
    """Script -> notebook. Splits on '# %%' markers; a plain script becomes one cell."""
    text = src.read_text(encoding="utf-8")
    cells, cur, kind = [], [], "code"

    def flush():
        body = "\n".join(cur).strip("\n")
        if not body and kind == "code":
            return
        if kind == "markdown":
            body = "\n".join(l[2:] if l.startswith("# ") else l.lstrip("#") for l in body.splitlines())
        lines = body.splitlines(keepends=True)
        cell = {"cell_type": kind, "metadata": {}, "source": lines}
        if kind == "code":
            cell.update(execution_count=None, outputs=[])
        cells.append(cell)

    for line in text.splitlines():
        s = line.strip()
        if s.startswith("# %%") or s.startswith("#%%"):
            flush()
            cur = []
            kind = "markdown" if "[markdown]" in s or "[md]" in s else "code"
            continue
        cur.append(line)
    flush()
    nb = {"cells": cells, "metadata": {
        "kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"},
        "language_info": {"name": "python"}}, "nbformat": 4, "nbformat_minor": 5}
    dst.write_text(json.dumps(nb, indent=1, ensure_ascii=False) + "\n", encoding="utf-8")


@conv(["ipynb"], ["html"], "nbconvert", "Notebook")
def ipynb_html(src, dst, ctx):
    import nbformat
    from nbconvert import HTMLExporter
    ctx.progress(None, "Rendering notebook")
    nb = nbformat.read(str(src), as_version=4)
    body, _ = HTMLExporter().from_notebook_node(nb)
    dst.write_text(body, encoding="utf-8")


@conv(["ipynb"], ["md", "docx", "html"], "pandoc", "Notebook", priority=10)
def ipynb_pandoc(src, dst, ctx):
    pandoc(src, dst, ctx)


@conv(["md", "markdown", "rst", "tex", "org", "textile", "typ", "wiki", "dbk", "epub", "ipynb"], ["pdf"],
      ("pandoc", "word|soffice"), "Document", priority=40)
def markup_pdf(src, dst, ctx):
    """pandoc -> .docx -> Word/LibreOffice -> .pdf (no LaTeX install needed)."""
    run_chain(src, dst, ctx, "docx")


# =========================================================================== #
# TABULAR DATA  (pandas)
# =========================================================================== #
DATA_SRC = ["csv", "tsv", "xlsx", "xlsm", "xls", "ods", "json", "jsonl", "ndjson", "parquet", "feather"]
DATA_TGT = ["xlsx", "csv", "tsv", "json", "parquet", "html", "md"]


def _read_text_guess(src: Path) -> str:
    raw = src.read_bytes()
    for enc in ("utf-8-sig", "utf-16") if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1")


def read_table(src: Path) -> dict:
    import pandas as pd
    e = file_ext(src)
    if e in ("csv", "tsv"):
        text = _read_text_guess(src)
        sep = "\t"
        if e == "csv":
            try:
                sep = csv.Sniffer().sniff(text[:65536], delimiters=",;\t|").delimiter
            except csv.Error:
                sep = ","
        return {src.stem: pd.read_csv(io.StringIO(text), sep=sep)}
    if e in ("xlsx", "xlsm", "xls", "ods"):
        return pd.read_excel(src, sheet_name=None)
    if e in ("jsonl", "ndjson"):
        return {src.stem: pd.read_json(src, lines=True)}
    if e == "parquet":
        return {src.stem: pd.read_parquet(src)}
    if e == "feather":
        return {src.stem: pd.read_feather(src)}
    if e == "json":
        data = json.loads(_read_text_guess(src))
        if isinstance(data, list):
            return {src.stem: pd.json_normalize(data)}
        if isinstance(data, dict):
            if data and all(isinstance(v, list) and all(isinstance(r, dict) for r in v) for v in data.values()):
                return {k: pd.json_normalize(v) for k, v in data.items()}          # {sheet: [rows]}
            if all(isinstance(v, list) for v in data.values()):
                try:
                    return {src.stem: pd.DataFrame(data)}                          # {column: [values]}
                except ValueError:
                    pass
            return {src.stem: pd.json_normalize(data)}                             # single record
        raise ConversionError("This JSON file doesn't contain a table.")
    raise ConversionError(f"Can't read .{e} as a table")


def write_table(sheets: dict, dst: Path, src_stem: str):
    import pandas as pd
    t = tgt(dst)
    multi = len(sheets) > 1

    def per_sheet_path(name):
        return dst if not multi else dst.parent / f"{src_stem} - {name}.{t}"

    if t == "xlsx":
        with pd.ExcelWriter(dst, engine="openpyxl") as xw:
            used = set()
            for name, df in sheets.items():
                sn = "".join(c for c in str(name) if c not in '[]:*?/\\')[:31] or "Sheet"
                while sn in used:
                    sn = sn[:28] + f"_{len(used)}"
                used.add(sn)
                df.to_excel(xw, sheet_name=sn, index=False)
                ws = xw.sheets[sn]
                for i, col in enumerate(df.columns, 1):
                    width = max([len(str(col))] + [len(str(v)) for v in df[col].head(500)]) + 2
                    ws.column_dimensions[ws.cell(1, i).column_letter].width = min(60, width)
        return dst
    if t in ("csv", "tsv"):
        outs = []
        for name, df in sheets.items():
            p = per_sheet_path(name)
            df.to_csv(p, index=False, sep="," if t == "csv" else "\t", encoding="utf-8-sig")
            outs.append(p)
        return outs
    if t == "parquet":
        outs = []
        for name, df in sheets.items():
            p = per_sheet_path(name)
            try:
                df.to_parquet(p, index=False)
            except Exception:
                df = df.copy()
                for c in df.columns:
                    if df[c].dtype == object:
                        df[c] = df[c].astype(str)
                df.columns = [str(c) for c in df.columns]
                df.to_parquet(p, index=False)
            outs.append(p)
        return outs
    if t == "json":
        def recs(df):
            return json.loads(df.to_json(orient="records", date_format="iso", force_ascii=False))
        data = {str(k): recs(v) for k, v in sheets.items()} if multi else recs(next(iter(sheets.values())))
        dst.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
        return dst
    if t == "html":
        parts = [f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{src_stem}</title>"
                 "<style>body{font-family:Segoe UI,Arial,sans-serif;margin:2em}table{border-collapse:collapse}"
                 "td,th{border:1px solid #ccc;padding:4px 8px}th{background:#f3f3f3}</style></head><body>"]
        for name, df in sheets.items():
            if multi:
                parts.append(f"<h2>{name}</h2>")
            parts.append(df.to_html(index=False, na_rep=""))
        parts.append("</body></html>")
        dst.write_text("\n".join(parts), encoding="utf-8")
        return dst
    if t == "md":
        parts = []
        for name, df in sheets.items():
            if multi:
                parts.append(f"## {name}\n")
            parts.append(df.astype(object).where(df.notna(), "").to_markdown(index=False) + "\n")
        dst.write_text("\n".join(parts), encoding="utf-8")
        return dst
    raise ConversionError(f"Can't write .{t}")


def _data_conv(src, dst, ctx):
    ctx.progress(None, "Reading data")
    sheets = read_table(src)
    ctx.progress(None, f"Writing {tgt(dst).upper()}")
    return write_table(sheets, dst, src.stem)


# Readers/writers each need their own library, so register the pieces separately.
_READ_REQ = {"csv": "pandas", "tsv": "pandas", "json": "pandas", "jsonl": "pandas", "ndjson": "pandas",
             "xlsx": "openpyxl", "xlsm": "openpyxl", "xls": "xlrd", "ods": "odf", "parquet": "pyarrow",
             "feather": "pyarrow"}
_WRITE_REQ = {"xlsx": "openpyxl", "csv": "pandas", "tsv": "pandas", "json": "pandas", "parquet": "pyarrow",
              "html": "pandas", "md": "tabulate"}
for _s in DATA_SRC:
    for _t in DATA_TGT:
        conv([_s], [_t], (_READ_REQ[_s], _WRITE_REQ[_t]), "Data")(_data_conv)


# =========================================================================== #
# CONFIG FILES  (JSON / YAML / TOML)
# =========================================================================== #
def _load_cfg(src: Path):
    e = canon(file_ext(src))
    text = _read_text_guess(src)
    if e == "json":
        return json.loads(text)
    if e == "yaml":
        import yaml
        return yaml.safe_load(text)
    if e == "toml":
        try:
            import tomllib
        except ImportError:
            import tomli as tomllib
        return tomllib.loads(text)
    raise ConversionError("unknown format")


def _cfg_conv(src, dst, ctx):
    data = _load_cfg(src)
    t = tgt(dst)
    if t == "json":
        dst.write_text(json.dumps(data, indent=2, ensure_ascii=False, default=str) + "\n", encoding="utf-8")
    elif t == "yaml":
        import yaml
        dst.write_text(yaml.safe_dump(data, sort_keys=False, allow_unicode=True), encoding="utf-8")
    elif t == "toml":
        import tomli_w
        if not isinstance(data, dict):
            data = {"items": data}            # TOML needs a table at the top level

        def strip_none(o):
            if isinstance(o, dict):
                return {k: strip_none(v) for k, v in o.items() if v is not None}
            if isinstance(o, list):
                return [strip_none(v) for v in o if v is not None]
            return o
        dst.write_text(tomli_w.dumps(strip_none(data)), encoding="utf-8")


conv(["json"], ["yaml"], "yaml", "Config")(_cfg_conv)
conv(["json"], ["toml"], "toml_w", "Config")(_cfg_conv)
conv(["yaml", "yml"], ["json"], "yaml", "Config")(_cfg_conv)
conv(["yaml", "yml"], ["toml"], ("yaml", "toml_w"), "Config")(_cfg_conv)
conv(["toml"], ["json"], "toml_r", "Config")(_cfg_conv)
conv(["toml"], ["yaml"], ("toml_r", "yaml"), "Config")(_cfg_conv)


# =========================================================================== #
# ARCHIVES  (zip / 7z / tar.gz, extraction of rar/iso/... with 7-Zip)
# =========================================================================== #
ARCH_NATIVE = ["zip", "tar", "tgz", "gz", "bz2", "xz", "tbz2", "txz"]
ARCH_7Z_ONLY = ["rar", "iso", "cab", "arj", "lzh", "wim"]
ARCH_TGT = ["zip", "7z", "tar.gz"]


def extract_archive(src: Path, out: Path, ctx: Context):
    e = file_ext(src)
    ctx.progress(None, "Extracting")
    if e == "zip":
        with zipfile.ZipFile(src) as z:
            z.extractall(out)
    elif e == "7z" and backend_ok("py7zr"):
        import py7zr
        with py7zr.SevenZipFile(src) as z:
            z.extractall(out)
    elif tarfile.is_tarfile(src):
        with tarfile.open(src) as tf:
            if hasattr(tarfile, "data_filter"):
                tf.extractall(out, filter="data")
            else:
                tf.extractall(out)
    elif e in ("gz", "bz2", "xz"):
        opener = {"gz": gzip.open, "bz2": bz2.open, "xz": lzma.open}[e]
        with opener(src, "rb") as fi, open(out / src.stem, "wb") as fo:
            shutil.copyfileobj(fi, fo)
    elif find_tool("7z"):
        ctx.run([find_tool("7z"), "x", "-y", f"-o{out}", src])
    else:
        raise ConversionError(f"Can't open .{e} archives (install 7-Zip).")


def pack_archive(folder: Path, dst: Path, ctx: Context):
    t = tgt(dst)
    items = sorted(folder.iterdir())
    ctx.progress(None, f"Creating {t.upper()}")
    if t == "zip":
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
            for root, dirs, files in os.walk(folder):
                ctx.check()
                for d in dirs:
                    p = Path(root, d)
                    if not any(p.iterdir()):
                        z.write(p, p.relative_to(folder).as_posix() + "/")
                for f in files:
                    p = Path(root, f)
                    z.write(p, p.relative_to(folder).as_posix())
    elif t == "7z":
        if backend_ok("py7zr"):
            import py7zr
            with py7zr.SevenZipFile(dst, "w") as z:
                for p in items:
                    z.writeall(p, p.name) if p.is_dir() else z.write(p, p.name)
        else:
            ctx.run([find_tool("7z"), "a", "-y", dst.resolve(), *[p.name for p in items]], cwd=folder)
    elif t == "tar.gz":
        with tarfile.open(dst, "w:gz") as tf:
            for p in items:
                tf.add(p, arcname=p.name)


def _arch_conv(src, dst, ctx):
    tmp = ctx.work / "unpacked"
    tmp.mkdir()
    extract_archive(src, tmp, ctx)
    pack_archive(tmp, dst, ctx)


conv(ARCH_NATIVE, ["zip", "tar.gz"], "native", "Archive")(_arch_conv)
conv(ARCH_NATIVE, ["7z"], "py7zr|7z", "Archive")(_arch_conv)
conv(["7z"], ["zip", "tar.gz"], "py7zr|7z", "Archive")(_arch_conv)
conv(ARCH_7Z_ONLY, ARCH_TGT, "7z", "Archive")(_arch_conv)


# =========================================================================== #
# E-BOOKS  (calibre's ebook-convert)
# =========================================================================== #
EBOOK_SRC = ["epub", "mobi", "azw", "azw3", "fb2", "lit", "pdb", "lrf", "cbz", "cbr", "kfx"]


@conv(EBOOK_SRC + ["pdf", "docx", "odt", "rtf", "txt", "html", "htm", "md"],
      ["epub", "mobi", "azw3", "pdf", "docx", "txt", "fb2"], "calibre", "Ebook", priority=35)
def calibre_convert(src, dst, ctx):
    import re
    pct = re.compile(r"^(\d+)%")

    def on_line(line):
        m = pct.match(line)
        if m:
            ctx.progress(int(m.group(1)) / 100, line[:80])

    ctx.progress(0.0, "Converting with calibre")
    ctx.run([find_tool("ebook-convert"), src, dst], on_line=on_line)


# =========================================================================== #
# FONTS  (fontTools)
# =========================================================================== #
def _font_conv(src, dst, ctx):
    from fontTools.ttLib import TTFont
    f = TTFont(str(src))
    t = tgt(dst)
    f.flavor = t if t in ("woff", "woff2") else None
    if t == "ttf" and "CFF " in f:
        dst = dst.with_suffix(".otf")      # PostScript outlines -> the correct extension is .otf
    f.save(str(dst))
    return dst


conv(["ttf", "otf", "woff2"], ["woff"], "fonttools", "Font")(_font_conv)
conv(["ttf", "otf", "woff"], ["woff2"], "woff2", "Font")(_font_conv)
conv(["woff"], ["ttf"], "fonttools", "Font")(_font_conv)
conv(["woff2"], ["ttf"], "woff2", "Font")(_font_conv)

