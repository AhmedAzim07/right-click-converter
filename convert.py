"""Entry point used by the right-click menu.

    pythonw convert.py <target-ext> <file> [<file> ...]
    python  convert.py --list              # show every supported conversion
    python  convert.py --list docx         # what can a .docx become?

Output is written next to the source file ("report.docx" -> "report.pdf"); an
existing file is never overwritten ("report (1).pdf").
"""
from __future__ import annotations

import logging
import os
import queue
import shutil
import sys
import tempfile
import threading
import time
import traceback
import uuid
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import tools  # noqa: E402
from tools import IS_WIN, config  # noqa: E402

LOG_PATH = tools.data_dir() / "converter.log"
logging.basicConfig(filename=str(LOG_PATH), level=logging.INFO,
                    format="%(asctime)s [%(process)d] %(levelname)s %(message)s")
log = logging.getLogger("convert")


# --------------------------------------------------------------------------- #
# Limit parallel conversions (Explorer starts one process per selected file)
# --------------------------------------------------------------------------- #
class Slot:
    def __init__(self):
        self.fh = None
        self.index = 0

    def _try_lock(self, fh) -> bool:
        try:
            if IS_WIN:
                import msvcrt
                msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(fh.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            return True
        except OSError:
            return False

    def acquire(self, ctx, status) -> None:
        n = max(1, int(config().get("max_parallel", 2)))
        lock_dir = tools.data_dir() / "locks"
        lock_dir.mkdir(exist_ok=True)
        waited = False
        while True:
            for i in range(n):
                fh = open(lock_dir / f"slot{i}.lock", "a+")
                if self._try_lock(fh):
                    self.fh, self.index = fh, i
                    return
                fh.close()
            if not waited:
                status(None, "Waiting for other conversions to finish…")
                waited = True
            ctx.check()
            time.sleep(0.4)

    def release(self) -> None:
        if self.fh:
            self.fh.close()
            self.fh = None


# --------------------------------------------------------------------------- #
# Output naming / staging
# --------------------------------------------------------------------------- #
COMPOUND = (".tar.gz", ".tar.bz2", ".tar.xz")


def split_name(name: str) -> tuple[str, str]:
    low = name.lower()
    for c in COMPOUND:
        if low.endswith(c):
            return name[: -len(c)], name[-len(c):]
    p = Path(name)
    return p.stem, p.suffix


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    stem, ext = split_name(path.name)
    i = 1
    while True:
        cand = path.with_name(f"{stem} ({i}){ext}")
        if not cand.exists():
            return cand
        i += 1


def make_stage(dest_dir: Path) -> Path:
    """Hidden scratch folder next to the source so the final move is instant."""
    try:
        d = dest_dir / f".converting-{uuid.uuid4().hex[:8]}"
        d.mkdir()
        if IS_WIN:
            import ctypes
            ctypes.windll.kernel32.SetFileAttributesW(str(d), 0x2)  # hidden
        return d
    except OSError:
        return Path(tempfile.mkdtemp(prefix="fc-stage-"))


def publish(stage: Path, dest_dir: Path) -> list[Path]:
    out = []
    for p in sorted(stage.iterdir()):
        final = unique_path(dest_dir / p.name)
        shutil.move(str(p), str(final))
        out.append(final)
    return out


# --------------------------------------------------------------------------- #
# One conversion
# --------------------------------------------------------------------------- #
def convert_one(src: Path, target: str, ctx_factory, status) -> list[Path]:
    import conversions as C

    src = src.resolve()
    if not src.is_file():
        raise C.ConversionError(f"File not found:\n{src}")
    h = C.handler_for(C.file_ext(src), target)
    if not h:
        raise C.ConversionError(f"Converting .{C.file_ext(src)} to .{target} isn't available.\n"
                                "Run the installer again after installing the missing tool.")
    stem, _ = split_name(src.name)
    work = Path(tempfile.mkdtemp(prefix="fc-work-"))
    ctx = ctx_factory(work)
    slot = Slot()
    stage = None
    try:
        slot.acquire(ctx, status)
        ctx.slot = slot.index
        stage = make_stage(src.parent)
        dst = stage / f"{stem}.{target}"
        log.info("convert %s -> %s via %s", src, target, h.func.__name__)
        t0 = time.time()
        h.func(src, dst, ctx)
        ctx.check()
        if not any(stage.iterdir()):
            raise C.ConversionError("The converter finished but produced no file.")
        results = publish(stage, src.parent)
        log.info("done in %.1fs: %s", time.time() - t0, ", ".join(map(str, results)))
        return results
    finally:
        slot.release()
        shutil.rmtree(work, ignore_errors=True)
        if stage:
            shutil.rmtree(stage, ignore_errors=True)


# --------------------------------------------------------------------------- #
# UI: a small progress window that appears only if the job takes > ~1s
# --------------------------------------------------------------------------- #
def message_box(title: str, text: str, error: bool = True) -> None:
    if IS_WIN:
        import ctypes
        ctypes.windll.user32.MessageBoxW(None, text[:3000], title, 0x10 if error else 0x40)
    else:
        print(f"{title}: {text}", file=sys.stderr)


def run_with_gui(files: list[Path], target: str) -> int:
    import conversions as C
    try:
        import tkinter as tk
        from tkinter import ttk
    except ImportError:
        return run_console(files, target)

    q: queue.Queue = queue.Queue()
    state = {"ctx": None, "errors": [], "done": False}

    def status(frac, text):
        q.put(("progress", frac, text))

    def factory(work):
        ctx = C.Context(work, progress=status)
        state["ctx"] = ctx
        return ctx

    def worker():
        for i, f in enumerate(files):
            if state["ctx"] and state["ctx"].cancelled.is_set():
                break
            q.put(("file", i, f))
            try:
                convert_one(f, target, factory, status)
            except C.Cancelled:
                log.info("cancelled: %s", f)
                break
            except Exception as e:  # noqa: BLE001
                log.error("failed %s -> %s\n%s", f, target, traceback.format_exc())
                state["errors"].append((f, e))
        q.put(("end",))

    if IS_WIN:
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)   # crisp text on high-DPI screens
        except Exception:
            pass
    root = tk.Tk()
    root.withdraw()
    root.title("Converting…")
    root.resizable(False, False)
    root.attributes("-topmost", True)
    frm = ttk.Frame(root, padding=14)
    frm.pack(fill="both", expand=True)
    name_var, text_var = tk.StringVar(), tk.StringVar(value="Starting…")
    ttk.Label(frm, textvariable=name_var, font=("Segoe UI", 10, "bold"), width=52).pack(anchor="w")
    ttk.Label(frm, textvariable=text_var, width=52).pack(anchor="w", pady=(2, 8))
    bar = ttk.Progressbar(frm, length=380, mode="indeterminate")
    bar.pack(fill="x")
    bar.start(12)

    def cancel():
        if state["ctx"]:
            state["ctx"].cancel()
        text_var.set("Cancelling…")

    ttk.Button(frm, text="Cancel", command=cancel).pack(anchor="e", pady=(10, 0))
    root.protocol("WM_DELETE_WINDOW", cancel)

    def show():
        if not state["done"]:
            root.update_idletasks()
            w, h = root.winfo_reqwidth(), root.winfo_reqheight()
            x = root.winfo_screenwidth() - w - 40
            y = root.winfo_screenheight() - h - 90 - (os.getpid() % 6) * (h // 2)  # stagger windows
            root.geometry(f"+{x}+{y}")
            root.deiconify()

    def poll():
        try:
            while True:
                msg = q.get_nowait()
                if msg[0] == "file":
                    _, i, f = msg
                    suffix = f"  ({i + 1}/{len(files)})" if len(files) > 1 else ""
                    name_var.set(f"{f.name} → .{target}{suffix}")
                    root.title(f"Converting to {target.upper()}")
                elif msg[0] == "progress":
                    _, frac, text = msg
                    if text:
                        text_var.set(text)
                    if frac is None:
                        if str(bar["mode"]) != "indeterminate":
                            bar.configure(mode="indeterminate")
                            bar.start(12)
                    else:
                        if str(bar["mode"]) != "determinate":
                            bar.stop()
                            bar.configure(mode="determinate", maximum=1000)
                        bar["value"] = int(frac * 1000)
                        if text is None:
                            text_var.set(f"{frac * 100:.0f}%")
                elif msg[0] == "end":
                    state["done"] = True
                    root.destroy()
                    return
        except queue.Empty:
            pass
        root.after(100, poll)

    threading.Thread(target=worker, daemon=True).start()
    root.after(900, show)
    root.after(100, poll)
    root.mainloop()

    if state["errors"]:
        lines = [f"• {f.name}: {e}" for f, e in state["errors"]]
        message_box("File Converter – conversion failed",
                    "\n\n".join(lines) + f"\n\nDetails: {LOG_PATH}")
        return 1
    return 0


def run_console(files: list[Path], target: str) -> int:
    import conversions as C
    last = [0.0]

    def status(frac, text):
        if time.time() - last[0] > 0.5 or frac in (None, 1.0):
            last[0] = time.time()
            pct = f"{frac * 100:5.1f}% " if frac is not None else ""
            print(f"   {pct}{text or ''}".rstrip(), flush=True)

    rc = 0
    for f in files:
        print(f"{f.name} -> .{target}")
        try:
            for r in convert_one(f, target, lambda w: C.Context(w, progress=status), status):
                print(f"   ✔ {r}")
        except C.Cancelled:
            return 1
        except Exception as e:  # noqa: BLE001
            log.error("failed %s -> %s\n%s", f, target, traceback.format_exc())
            print(f"   ✘ {e}", file=sys.stderr)
            rc = 1
    return rc


def list_conversions(only: str | None) -> None:
    import conversions as C
    exts = [only.lower().lstrip(".")] if only else C.all_source_exts()
    for e in exts:
        ts = C.targets_for(e)
        if ts:
            print(f".{e:<8} -> " + ", ".join(t for t, _ in ts))
        elif only:
            print(f".{e}: nothing available (missing tools?)")


def main(argv: list[str]) -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")
        except Exception:
            pass
    if not argv or argv[0] in ("-h", "--help"):
        print(__doc__)
        return 0
    if argv[0] == "--list":
        list_conversions(argv[1] if len(argv) > 1 else None)
        return 0
    console = "--console" in argv
    argv = [a for a in argv if a != "--console"]
    if len(argv) < 2:
        print(__doc__)
        return 2
    target = argv[0].lower().lstrip(".")
    files = [Path(a) for a in argv[1:]]
    gui = not console and (sys.stdout is None or not sys.stdout.isatty() or IS_WIN and
                           Path(sys.executable).name.lower().startswith("pythonw"))
    try:
        return run_with_gui(files, target) if gui else run_console(files, target)
    except Exception as e:  # noqa: BLE001
        log.error("fatal\n%s", traceback.format_exc())
        message_box("File Converter", f"Unexpected error: {e}\n\nDetails: {LOG_PATH}")
        return 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
