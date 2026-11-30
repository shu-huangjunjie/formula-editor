"""Typography shared by the standalone editor and the per-command Office windows."""
import json
import math
import os
import sqlite3
import sys
from contextlib import closing
from functools import lru_cache
from pathlib import Path


DEFAULT_STYLE = json.loads(Path(__file__).with_name("default_style.json").read_text(encoding="utf-8"))


def read_style(values, *, new_equation=False):
    defaults = DEFAULT_STYLE if new_equation else {}
    font = (values.get("font", defaults.get("font")) or "").strip() or None
    if font and (len(font) > 128 or not font.isprintable()):
        raise ValueError("请输入有效的字体名称。")
    raw = values.get("fontSize", defaults.get("fontSize"))
    size = None
    if raw is not None and raw != "":
        try:
            size = float(raw)
        except (TypeError, ValueError):
            raise ValueError("字号需要填写数字。") from None
        if not math.isfinite(size) or not 1 <= size <= 1638 or size * 2 % 1:
            raise ValueError("字号须为 1 到 1638 磅，最小步长为 0.5 磅。")
    return {"font": font, "fontSize": size}


@lru_cache(maxsize=1)
def installed_fonts():
    if sys.platform != "win32":
        return ["Cambria Math", "Times New Roman", "Arial"]
    import win32gui

    names = set()

    def collect(description, metrics, kind, context):
        name = description.lfFaceName
        if name and not name.startswith("@"):
            names.add(name)
        return 1

    dc = win32gui.CreateCompatibleDC(0)
    try:
        win32gui.EnumFontFamilies(dc, None, collect, None)
    finally:
        win32gui.DeleteDC(dc)
    preferred = ["Cambria Math", "Times New Roman", "Arial"]
    return [name for name in preferred if name in names] + sorted(names.difference(preferred), key=str.casefold)


def style_database():
    data = Path(os.environ.get("LOCALAPPDATA") or Path.home() / ".local" / "share")
    return data / "Formula Editor" / "styles.sqlite3"


def templates(path, name=None, style=None):
    path.parent.mkdir(parents=True, exist_ok=True)
    with closing(sqlite3.connect(path)) as database, database:
        database.execute(
            "CREATE TABLE IF NOT EXISTS templates "
            "(name TEXT PRIMARY KEY COLLATE NOCASE, font TEXT, font_size REAL)"
        )
        if name is not None:
            name = name.strip()
            if not name or len(name) > 64 or not name.isprintable():
                raise ValueError("模板名称须为 1 到 64 个可显示字符。")
            if not any(style.values()):
                raise ValueError("请先选择要保存的字体或字号。")
            database.execute("INSERT INTO templates VALUES (?, ?, ?)", (name, style["font"], style["fontSize"]))
            return {"name": name, **style}
        return [{"name": n, "font": f, "fontSize": s} for n, f, s in
                database.execute("SELECT name, font, font_size FROM templates ORDER BY name")]


def delete_template(path, name):
    name = (name or "").strip()
    if not name:
        raise ValueError("请指定要删除的模板名称。")
    if not path.exists():
        raise KeyError(name)
    with closing(sqlite3.connect(path)) as database, database:
        database.execute(
            "CREATE TABLE IF NOT EXISTS templates "
            "(name TEXT PRIMARY KEY COLLATE NOCASE, font TEXT, font_size REAL)"
        )
        cursor = database.execute("DELETE FROM templates WHERE name = ?", (name,))
        if cursor.rowcount == 0:
            raise KeyError(name)
    return name
