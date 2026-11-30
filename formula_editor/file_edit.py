"""Read and replace a single equation without rebuilding its Office document."""
import hashlib
import os
import shutil
import stat
import tempfile
from contextlib import contextmanager
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile

from docx.oxml import OxmlElement, parse_xml as word_xml
from lxml import etree as ET

from .catalog import find_equation, list_result, package_entries
from .equations import parse_xml
from .font_fallback import COMPANION, PRIMARY
from .symbol_fonts import STYLE_FACES
from .office import NS, related_part, slide_math, tag, write_changed_parts
from .word import format_math, insert_chapter_break, insert_reference, refresh_word_numbers


def _host(path):
    try:
        return {".docx": "word", ".pptx": "powerpoint"}[path.suffix.lower()]
    except KeyError:
        raise ValueError("Specify a .docx or .pptx file.") from None


def file_scope(path):
    return "file:" + os.path.normcase(str(path.resolve()))


def list_file(path):
    host = _host(path)
    with ZipFile(path) as package:
        entries = list(package_entries(package, host, file_scope(path)))
    return list_result(host, entries)


def _base_style(runs, word):
    family = size = None
    possible_legacy_companion = False
    props = tag("w:rPr" if word else "a:rPr")
    for run in runs:
        style = run.find(props)
        if style is None:
            continue
        marked = run.find("m:rPr/m:lit", NS) is not None and run.find("m:rPr/m:nor", NS) is not None
        if word:
            face = style.find(tag("w:rFonts"))
            western = (face.get(tag("w:ascii")) or face.get(tag("w:hAnsi"))) if face is not None else None
            complex_face = face.get(tag("w:cs")) if face is not None else None
            sz = style.find(tag("w:sz"))
            # Word omits values inherited from the paragraph/style when it saves.
            # Formatter-owned ordinary runs originally carry one base size across scripts.
            if marked:
                if face is not None and not western:
                    western = face.get(tag("w:eastAsia"))
                if sz is None:
                    sz = style.find(tag("w:szCs"))
            if sz is not None:
                size = size or sz.get(tag("w:val"))
        else:
            face = style.find(tag("a:latin"))
            western = face.get("typeface") if face is not None else None
            cs = style.find(tag("a:cs"))
            complex_face = cs.get("typeface") if cs is not None else None
            size = size or style.get("sz")
        if western in STYLE_FACES and complex_face == PRIMARY:
            western = PRIMARY
        if family is None and western:
            family = western
            possible_legacy_companion = western == COMPANION and marked
        elif possible_legacy_companion and western and western != COMPANION:
            # Previously supplemented documents have a physical STIX run followed by Times.
            if western == PRIMARY:
                family = PRIMARY
            possible_legacy_companion = False
        if family and size and not possible_legacy_companion:
            break
    return family, size


def _shared_colors(runs, props, names):
    for name in names:
        values = [r.find(props + "/" + tag(name)) for r in runs]
        if values and all(v is not None for v in values):
            styles = {ET.tostring(v, method="c14n", exclusive=True) for v in values}
            if len(styles) == 1:
                yield values[0]


def styled_replacement(original, equation, host, *, live_face=None, live_size=None):
    """Keep the original baseline face, point size and shared color on the new mathematics."""
    word = host == "word"
    props = tag("w:rPr" if word else "a:rPr")
    runs = list(original.iter(tag("m:r")))
    scripts = {tag("m:" + name) for name in ("sub", "sup", "deg", "lim")}
    baseline = [r for r in runs if not any(p.tag in scripts for p in r.iterancestors())] or runs
    ordinary = [r for r in baseline if r.find("m:rPr/m:nor", NS) is not None]
    family, size = _base_style(ordinary + baseline, word)
    family = family or live_face
    if not word and live_size and 1 <= live_size <= 1638:
        size = str(round(live_size * 100))
    points = float(size) / (2 if word else 100) if size else None
    # DrawingML can specify hundredths of a point. Keep its exact value below.
    supported = points and 1 <= points <= 1638 and (points * 2).is_integer()
    result = (format_math if word else slide_math)(equation, family, points if supported else None)
    if word:
        colors = ("w:color", "w:highlight", "w:shd")
    else:
        colors = ("a:solidFill", "a:gradFill", "a:noFill", "a:pattFill")
    shared = list(_shared_colors(baseline, props, colors))
    if shared or (not word and size):
        if word:
            result = word_xml(ET.tostring(result))
        for run in result.iter(tag("m:r"), tag("m:ctrlPr")):
            style = run.find(props)
            if style is None:
                style = OxmlElement("w:rPr") if word else ET.Element(props)
                run.insert(1 if run.find(tag("m:rPr")) is not None else 0, style)
            if not word and size:
                style.set("sz", size)
            for color in shared:
                if style.find(color.tag) is not None:
                    continue
                value = deepcopy(color)
                if not word:
                    style.insert(1 if style.find(tag("a:ln")) is not None else 0, value)
                elif color.tag == tag("w:color"):
                    style.replace(style.get_or_add_color(), value)
                elif color.tag == tag("w:highlight"):
                    style.replace(style.get_or_add_highlight(), value)
                else:
                    style.insert_element_before(value, "w:fitText", "w:vertAlign", "w:rtl", "w:cs",
                                                "w:em", "w:lang", "w:eastAsianLayout", "w:specVanish", "w:oMath")
    result.tail = original.tail
    return result


@contextmanager
def _write_lock(path):
    # Serialize read/modify/replace across Agent processes, including when their IDs differ.
    if os.name == "nt":
        import win32api
        import win32event
        name = hashlib.sha256(file_scope(path).encode()).hexdigest()
        mutex = win32event.CreateMutex(None, False, "Local\\FormulaEditor-" + name)
        try:
            acquired = win32event.WaitForSingleObject(mutex, 30000)
            if acquired not in (0, 0x80):  # acquired normally or from an exited process
                raise ValueError("Another formula edit is in progress. Try again.")
            try:
                yield
            finally:
                win32event.ReleaseMutex(mutex)
        finally:
            win32api.CloseHandle(mutex)
    else:
        import fcntl
        directory = os.open(path.parent, os.O_RDONLY)
        try:
            fcntl.flock(directory, fcntl.LOCK_EX)
            yield
        finally:
            os.close(directory)


def _version(path):
    info = path.stat()
    return info.st_dev, info.st_ino, info.st_size, info.st_mtime_ns


@contextmanager
def package_update(source, output):
    """Commit all changed XML parts together, preserving the source on error."""
    source = source.resolve(strict=True)
    host = _host(source)
    destination = output.resolve() if output else source
    if _host(destination) != host:
        raise ValueError("Use matching .docx or .pptx paths.")
    in_place = destination == source
    with _write_lock(source):
        if not in_place and destination.exists():
            raise FileExistsError(f"Output already exists: {destination}")
        version = _version(source)
        with tempfile.NamedTemporaryFile(dir=destination.parent, delete=False) as handle:
            temporary = Path(handle.name)
        try:
            changes = {}
            with ZipFile(source) as package:
                yield package, host, destination, changes
                if changes:
                    write_changed_parts(package, temporary, changes)
                elif not in_place:
                    shutil.copyfile(source, temporary)
            if _version(source) != version:
                raise ValueError("The input file changed during editing. Read the current file and try again.")
            if in_place and not changes:
                return
            if in_place:
                if not os.access(source, os.W_OK):
                    raise PermissionError(f"File is read-only: {source}")
                temporary.chmod(stat.S_IMODE(source.stat().st_mode))
                os.replace(temporary, destination)
            elif os.name == "nt":
                os.rename(temporary, destination)
            else:
                os.link(temporary, destination)
        finally:
            temporary.unlink(missing_ok=True)


def edit_file(source, output, equation_id, equation, *, scope=None):
    with package_update(source, output) as (package, host, destination, changes):
        target = find_equation(package_entries(package, host, scope or file_scope(source)), equation_id)
        changes[target.part] = target.node.getroottree().getroot()
        target.node.getparent().replace(target.node, styled_replacement(target.node, equation, host))
    return {"host": host, "editedId": equation_id, "location": target.location, "output": str(destination)}


def chapter_break_file(source, output=None, *, paragraph=None, chapter=None):
    with package_update(source, output) as (package, host, destination, changes):
        if host != "word":
            raise ValueError("chapter-break applies only to Word .docx files.")
        main = related_part(package, "", rel_type="officeDocument")
        root = parse_xml(package.read(main))
        info = insert_chapter_break(root, paragraph=paragraph, chapter=chapter)
        changes[main] = root
    return {"host": host, **info, "output": str(destination)}


def insert_reference_file(source, output=None, *, target=None, equation_id=None, paragraph=None,
                          prefix="", font=None, font_size=None):
    with package_update(source, output) as (package, host, destination, changes):
        if host != "word":
            raise ValueError("Cross-references apply only to Word .docx files.")
        main = related_part(package, "", rel_type="officeDocument")
        target_eq = None
        if equation_id is not None:
            entry = find_equation(package_entries(package, host, file_scope(source)), equation_id)
            if entry.part != main:
                raise ValueError("Cross-references can only target equations in the main Word document body.")
            target_eq = entry.node
            root = entry.node.getroottree().getroot()
        else:
            root = parse_xml(package.read(main))
        info = insert_reference(root, target, paragraph=paragraph, prefix=prefix,
                                font=font, font_size=font_size, target_equation=target_eq)
        changes[main] = root
    return {"host": host, **info, "output": str(destination)}


def refresh_numbers_file(source, output=None):
    with package_update(source, output) as (package, host, destination, changes):
        if host != "word":
            raise ValueError("refresh-numbers applies only to Word .docx files.")
        main = related_part(package, "", rel_type="officeDocument")
        root = parse_xml(package.read(main))
        refresh_word_numbers(root)
        changes[main] = root
    return {"host": host, "output": str(destination)}
