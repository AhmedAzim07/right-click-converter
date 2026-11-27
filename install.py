"""Installer for the "Convert to" right-click menu (Windows 10 / 11).

    install.bat                      (or: py install.py)   install everything
    py install.py --refresh          rebuild the menu after installing/removing tools
    py install.py --uninstall        remove the menu (add --purge to delete settings too)
    py install.py --yes              don't ask questions (accept the defaults)
    py install.py --no-tools         skip installing ffmpeg/LibreOffice/... with winget
    py install.py --classic-menu     Windows 11: always show the full classic menu
    py install.py --modern-menu      Windows 11: undo --classic-menu
    py install.py --preview          print the menus that would be created (any OS)

Nothing needs admin rights: everything goes into your user profile (HKCU).
"""
from __future__ import annotations

import importlib
import shutil
import subprocess
import sys
from collections import OrderedDict
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import tools  # noqa: E402

IS_WIN = sys.platform == "win32"
APP_FILES = ["convert.py", "conversions.py", "tools.py", "install.py", "requirements.txt",
             "README.md", "install.bat", "uninstall.bat"]
VERB = "FileConverter"
CLASSES = r"Software\Classes"
SFA = CLASSES + r"\SystemFileAssociations"
WIN11_CLASSIC_KEY = CLASSES + r"\CLSID\{86ca1aa0-34aa-4e8b-a509-50c905bae2a2}\InprocServer32"
ECF_SEPARATORBEFORE = 0x20
FLAT_LIMIT = 12   # menus with more items than this put secondary groups into sub-menus

EXTERNAL = [
    # key, winget id, what it enables, default answer
    ("ffmpeg", "Gyan.FFmpeg", "all audio & video conversions (mp4, mkv, mp3, opus, ...)", True),
    ("soffice", "TheDocumentFoundation.LibreOffice", "Word/Excel/PowerPoint/ODF conversions (docx->pdf, ...)", True),
    ("7z", "7zip.7zip", "opening .rar / .iso / .cab archives", False),
    ("ebook-convert", "calibre.calibre", "e-book conversions (epub <-> mobi/azw3, ...)", False),
]
MANUAL_URLS = {"ffmpeg": "https://www.gyan.dev/ffmpeg/builds/", "soffice": "https://www.libreoffice.org/download/",
               "7z": "https://www.7-zip.org/", "ebook-convert": "https://calibre-ebook.com/download"}

YES = "--yes" in sys.argv or "-y" in sys.argv


def ask(question: str, default: bool) -> bool:
    if YES or not sys.stdin or not sys.stdin.isatty():
        return default
    hint = "[Y/n]" if default else "[y/N]"
    while True:
        a = input(f"{question} {hint} ").strip().lower()
        if not a:
            return default
        if a in ("y", "yes", "n", "no"):
            return a.startswith("y")


for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(errors="replace")
    except Exception:
        pass


def say(msg: str = "") -> None:
    print(msg, flush=True)


# --------------------------------------------------------------------------- #
# Steps
# --------------------------------------------------------------------------- #
def check_python() -> None:
    if sys.version_info < (3, 9):
        sys.exit("Python 3.9 or newer is required.")
    if IS_WIN and "WindowsApps" in sys.executable and "--force" not in sys.argv:
        sys.exit(
            "\nThis is the Microsoft Store version of Python. Windows sandboxes its registry writes,\n"
            "so Explorer would never see the menu. Please install Python from python.org\n"
            "(or run:  winget install Python.Python.3.12 ) and run install.bat again.\n"
            "(Use --force to try anyway.)")


def pip_install() -> None:
    req = HERE / "requirements.txt"
    say("\n== Installing Python packages ==")
    base = [sys.executable, "-m", "pip", "install", "--upgrade", "--disable-pip-version-check"]
    if subprocess.call(base + ["-r", str(req)]) == 0:
        return
    say("\nSome packages failed; installing one at a time so the rest still work...")
    for line in req.read_text().splitlines():
        line = line.split("#")[0].strip()
        if line:
            if subprocess.call(base + [line]) != 0:
                say(f"   !! could not install {line} (the conversions that need it will be skipped)")


def install_external_tools() -> None:
    say("\n== External programs ==")
    have_winget = shutil.which("winget") is not None
    for key, wid, what, default in EXTERNAL:
        path = tools.find_tool(key)
        if path:
            say(f"   ✔ {key:<14} {path}")
            continue
        if key == "soffice" and tools.office_app("Word.Application"):
            default = False   # Microsoft Office already covers the common cases
        if not ask(f"   ✘ {key} not found - needed for {what}.\n     Install it now?", default):
            continue
        if have_winget:
            subprocess.call(["winget", "install", "-e", "--id", wid, "--silent",
                             "--accept-source-agreements", "--accept-package-agreements"])
            tools.find_tool.cache_clear()
            found = tools.find_tool(key)
            say(f"     -> {'installed: ' + found if found else 'still not found (you may need to sign out and back in)'}")
        else:
            say(f"     winget isn't available. Download it from {MANUAL_URLS[key]}, then run: py install.py --refresh")


def copy_app() -> Path:
    dest = tools.data_dir() / "app"
    dest.mkdir(parents=True, exist_ok=True)
    if dest.resolve() != HERE:
        for name in APP_FILES:
            if (HERE / name).exists():
                shutil.copy2(HERE / name, dest / name)
    return dest


def make_icon(app_dir: Path) -> str:
    ico = app_dir / "convert.ico"
    try:
        from PIL import Image, ImageDraw
        S = 256
        im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        d.rounded_rectangle((8, 8, S - 8, S - 8), radius=56, fill=(37, 99, 235, 255))
        w = (255, 255, 255, 255)
        d.rectangle((60, 82, 160, 108), fill=w)                       # top arrow →
        d.polygon([(160, 58), (204, 95), (160, 132)], fill=w)
        d.rectangle((96, 148, 196, 174), fill=w)                      # bottom arrow ←
        d.polygon([(96, 124), (52, 161), (96, 198)], fill=w)
        im.save(ico, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (256, 256)])
        return str(ico)
    except Exception:
        return r"%SystemRoot%\System32\imageres.dll,-5302"


# --------------------------------------------------------------------------- #
# Menu layout (pure logic, testable anywhere)
# --------------------------------------------------------------------------- #
def menu_tree(ext: str) -> list:
    """Return the menu for one extension as a list of
       ('item', target, sep_before) and ('sub', group, [targets], sep_before)."""
    import conversions as C
    targets = C.targets_for(ext)
    groups: "OrderedDict[str, list]" = OrderedDict()
    for t, g in targets:
        groups.setdefault(g, []).append(t)
    total = len(targets)
    flat, subs = [], []
    for gi, (g, ts) in enumerate(groups.items()):
        ts.sort(key=lambda t: t != "pdf")          # PDF first within its group
        if gi == 0 or total <= FLAT_LIMIT or len(ts) <= 2:
            flat.append(ts)
        else:
            subs.append((g, ts))
    out = []
    for gi, ts in enumerate(flat):                   # flat groups, separated by lines
        for i, t in enumerate(ts):
            out.append(("item", t, gi > 0 and i == 0))
    for g, ts in subs:                               # then sub-menus
        out.append(("sub", g, ts, True))
    return out


def all_menus() -> dict:
    import conversions as C
    menus = {}
    for ext in C.all_source_exts():
        tree = menu_tree(ext)
        if tree:
            menus[ext] = tree
    return menus


def preview(menus: dict) -> None:
    import conversions as C
    for ext, tree in menus.items():
        say(f".{ext}  ▸ Convert to")
        for e in tree:
            if e[-1]:
                say("      ─────────")
            if e[0] == "item":
                say(f"      {C.label(e[1])}")
            else:
                say(f"      {e[1]} ▸ " + ", ".join(C.label(t) for t in e[2]))
    say(f"\n{len(menus)} file types, {sum(len(C.targets_for(e)) for e in menus)} conversions.")


# --------------------------------------------------------------------------- #
# Registry
# --------------------------------------------------------------------------- #
def _winreg():
    import winreg
    return winreg


def reg_set(path: str, values: dict) -> None:
    wr = _winreg()
    with wr.CreateKeyEx(wr.HKEY_CURRENT_USER, path, 0, wr.KEY_WRITE) as k:
        for name, val in values.items():
            if isinstance(val, int):
                wr.SetValueEx(k, name, 0, wr.REG_DWORD, val)
            else:
                wr.SetValueEx(k, name, 0, wr.REG_SZ, val)


def reg_delete_tree(path: str) -> bool:
    wr = _winreg()
    try:
        with wr.OpenKey(wr.HKEY_CURRENT_USER, path, 0, wr.KEY_ALL_ACCESS) as k:
            while True:
                try:
                    sub = wr.EnumKey(k, 0)
                except OSError:
                    break
                reg_delete_tree(path + "\\" + sub)
        wr.DeleteKey(wr.HKEY_CURRENT_USER, path)
        return True
    except FileNotFoundError:
        return False


def remove_all_menus() -> int:
    wr = _winreg()
    removed = 0
    try:
        with wr.OpenKey(wr.HKEY_CURRENT_USER, SFA) as k:
            names, i = [], 0
            while True:
                try:
                    names.append(wr.EnumKey(k, i))
                    i += 1
                except OSError:
                    break
    except FileNotFoundError:
        return 0
    for n in names:
        if reg_delete_tree(f"{SFA}\\{n}\\shell\\{VERB}"):
            removed += 1
    return removed


def _key(i: int, name: str) -> str:
    return f"{i:02d}_" + "".join(c if c.isalnum() else "_" for c in name)


def register_menus(menus: dict, pythonw: str, script: str, icon: str) -> None:
    import conversions as C

    def command(target: str) -> str:
        return f'"{pythonw}" "{script}" {target} "%1"'

    def add_item(parent: str, i: int, target: str, sep: bool):
        k = f"{parent}\\{_key(i, target)}"
        vals = {"MUIVerb": C.label(target), "MultiSelectModel": "Player"}
        if sep:
            vals["CommandFlags"] = ECF_SEPARATORBEFORE
        reg_set(k, vals)
        reg_set(k + r"\command", {"": command(target)})

    for ext, tree in menus.items():
        root = f"{SFA}\\.{ext}\\shell\\{VERB}"
        reg_delete_tree(root)
        reg_set(root, {"MUIVerb": "Convert to", "SubCommands": "", "Icon": icon, "MultiSelectModel": "Player"})
        for i, e in enumerate(tree):
            if e[0] == "item":
                add_item(root + r"\shell", i, e[1], e[2])
            else:
                _, group, ts, sep = e
                sub = f"{root}\\shell\\{_key(i, group)}"
                vals = {"MUIVerb": group, "SubCommands": "", "MultiSelectModel": "Player"}
                if sep:
                    vals["CommandFlags"] = ECF_SEPARATORBEFORE
                reg_set(sub, vals)
                for j, t in enumerate(ts):
                    add_item(sub + r"\shell", j, t, False)


def notify_shell() -> None:
    if IS_WIN:
        import ctypes
        ctypes.windll.shell32.SHChangeNotify(0x08000000, 0, None, None)  # SHCNE_ASSOCCHANGED


def is_win11() -> bool:
    return IS_WIN and sys.getwindowsversion().build >= 22000


def set_classic_menu(enable: bool) -> None:
    if enable:
        reg_set(WIN11_CLASSIC_KEY, {"": ""})
    else:
        reg_delete_tree(WIN11_CLASSIC_KEY.rsplit("\\", 1)[0])
    if ask("Restart Explorer now so the change takes effect?", True):
        subprocess.call(["taskkill", "/f", "/im", "explorer.exe"], stdout=subprocess.DEVNULL)
        subprocess.Popen(["explorer.exe"])


def pythonw_path() -> str:
    exe = Path(sys.executable)
    w = exe.with_name("pythonw.exe")
    return str(w if w.exists() else exe)


def refresh_caches() -> None:
    importlib.invalidate_caches()
    for fn in (tools.find_tool, tools.has_module, tools.backend_ok, tools.office_app, tools.pandoc_ok,
               tools.avif_ok, tools.config):
        fn.cache_clear()


def save_tool_paths() -> None:
    cfg = dict(tools.config())
    cfg["tools"] = {k: p for k in ("ffmpeg", "ffprobe", "soffice", "7z", "ebook-convert")
                    if (p := tools.find_tool(k))}
    tools.save_config(cfg)


# --------------------------------------------------------------------------- #
def main() -> None:
    args = sys.argv[1:]
    if "-h" in args or "--help" in args:
        say(__doc__)
        return
    if "--preview" in args:
        preview(all_menus())
        return
    if not IS_WIN:
        sys.exit("The right-click menu installer is for Windows. (Try --preview, or use convert.py directly.)")

    if "--uninstall" in args:
        n = remove_all_menus()
        if tools.config().get("classic_menu_set"):
            reg_delete_tree(WIN11_CLASSIC_KEY.rsplit("\\", 1)[0])
        notify_shell()
        say(f"Removed the 'Convert to' menu from {n} file types.")
        if "--purge" in args:
            shutil.rmtree(tools.data_dir(), ignore_errors=True)
            say(f"Deleted {tools.data_dir()}")
        return
    if "--classic-menu" in args or "--modern-menu" in args:
        on = "--classic-menu" in args
        set_classic_menu(on)
        cfg = dict(tools.config())
        cfg["classic_menu_set"] = on
        tools.save_config(cfg)
        return

    check_python()
    say("File Converter – right-click 'Convert to' menu installer")
    if "--refresh" not in args:
        pip_install()
        refresh_caches()
        if "--no-tools" not in args:
            install_external_tools()
    refresh_caches()
    save_tool_paths()
    refresh_caches()

    app = copy_app()
    icon = make_icon(app)
    menus = all_menus()
    say("\n== Adding the right-click menu ==")
    remove_all_menus()
    register_menus(menus, pythonw_path(), str(app / "convert.py"), icon)
    notify_shell()

    import conversions as C
    n_conv = sum(len(C.targets_for(e)) for e in menus)
    say(f"   ✔ 'Convert to' added for {len(menus)} file types ({n_conv} conversions).")
    missing = [b for b in ("ffmpeg", "soffice", "pandoc", "pymupdf", "pandas") if not tools.backend_ok(b)]
    if missing and not (missing == ["soffice"] and tools.backend_ok("word")):
        say(f"   Not available yet: {', '.join(missing)}  (install them, then run: py install.py --refresh)")
    say(f"   Settings: {tools.CONFIG_PATH}")
    say(f"   Log:      {tools.data_dir() / 'converter.log'}")

    if is_win11() and not tools.config().get("classic_menu_set"):
        say("\nWindows 11 puts menus like this one under 'Show more options' (or Shift+right-click).")
        if ask("Show the full classic right-click menu by default instead?", False):
            set_classic_menu(True)
            cfg = dict(tools.config())
            cfg["classic_menu_set"] = True
            tools.save_config(cfg)
    say("\nDone! Right-click any supported file -> 'Convert to'.")


if __name__ == "__main__":
    main()
