"""Read the installed fonts' character maps and install the open fallback font."""
import json
import os
import sys
from functools import lru_cache
from pathlib import Path

from fontTools.ttLib import TTFont, TTLibError


PRIMARY = "Times New Roman"
COMPANION = "STIX Two Math"
FONT_DIR = Path(__file__).with_name("fonts")
COMPANION_FILE = FONT_DIR / "STIXTwoMath-Regular.ttf"


@lru_cache(maxsize=1)
def _coverage():
    data = json.loads((FONT_DIR / "math-coverage.json").read_text(encoding="utf-8"))
    return {style: frozenset(code for start, end in data[style] for code in range(start, end + 1))
            for style in ("companion", "regular", "italic")}


@lru_cache(maxsize=8)
def _windows_cmap(face, filename, symbol=False):
    import winreg

    value_name = face + " (TrueType)"
    subkey = r"Software\Microsoft\Windows NT\CurrentVersion\Fonts"
    system_fonts = Path(os.environ["WINDIR"]) / "Fonts"
    user_fonts = Path(os.environ["LOCALAPPDATA"]) / "Microsoft" / "Windows" / "Fonts"
    path = system_fonts / filename
    for hive, folder in ((winreg.HKEY_CURRENT_USER, user_fonts),
                         (winreg.HKEY_LOCAL_MACHINE, system_fonts)):
        try:
            with winreg.OpenKey(hive, subkey) as key:
                value, _ = winreg.QueryValueEx(key, value_name)
        except OSError:
            continue
        candidate = folder / os.path.expandvars(value)
        if candidate.is_file():
            path = candidate
            break
    try:
        with TTFont(path, lazy=True, fontNumber=0) as font:
            if symbol:
                table = font["cmap"].getcmap(3, 0)  # Windows SYMBOL_CHARSET
                cmap = table.cmap if table else {}
            else:
                cmap = font.getBestCmap() or {}
            return frozenset(code for code, glyph in cmap.items() if glyph != ".notdef")
    except (OSError, TTLibError):
        pass
    return None


@lru_cache(maxsize=1)
def companion_coverage():
    companion = _coverage()["companion"]
    if sys.platform == "win32":
        installed = _windows_cmap(COMPANION, COMPANION_FILE.name)
        if installed is not None:
            return companion.intersection(installed)
    return companion


@lru_cache(maxsize=4)
def missing_symbols(bold, italic):
    """Prefer the installed Times cmap; use measured v7.13 coverage for offline targets."""
    primary = _coverage()["italic" if italic else "regular"]
    if sys.platform == "win32":
        style = (" Bold" if bold else "") + (" Italic" if italic else "")
        suffix = ("bi" if italic else "bd") if bold else ("i" if italic else "")
        primary = _windows_cmap(PRIMARY + style, "times" + suffix + ".ttf") or primary
    return companion_coverage().difference(primary)


def install_companion():
    """Install the licensed companion for the current Windows user and notify running Office apps."""
    import ctypes
    import tempfile
    import winreg

    import win32con
    from .styles import installed_fonts

    if COMPANION in installed_fonts():
        return
    folder = Path(os.environ["LOCALAPPDATA"]) / "Microsoft" / "Windows" / "Fonts"
    folder.mkdir(parents=True, exist_ok=True)
    target = folder / COMPANION_FILE.name
    data = COMPANION_FILE.read_bytes()
    if not target.exists():
        with tempfile.NamedTemporaryFile(dir=folder, delete=False) as tmp:
            staged = Path(tmp.name)
            tmp.write(data)
        try:
            try:
                staged.rename(target)  # On Windows this never replaces an existing font.
            except FileExistsError:
                pass
        finally:
            staged.unlink(missing_ok=True)
    if target.read_bytes() != data:
        raise FileExistsError(f"A different font already exists at {target}.")
    if not ctypes.windll.gdi32.AddFontResourceW(str(target)):
        raise OSError(f"Windows could not load {target}.")
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER,
                          r"Software\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
        winreg.SetValueEx(key, COMPANION + " (TrueType)", 0, winreg.REG_SZ, str(target))
    ctypes.windll.user32.SendNotifyMessageW(win32con.HWND_BROADCAST, win32con.WM_FONTCHANGE, 0, 0)
    installed_fonts.cache_clear()


if __name__ == "__main__":
    install_companion()
