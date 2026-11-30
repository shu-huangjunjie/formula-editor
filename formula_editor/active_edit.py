"""Edit live Office equations by ID without requiring a user selection or an editor window."""
import hashlib
import re
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree as ET

from .catalog import Equation, STALE, find_equation, list_result, package_entries
from .equations import parse_xml
from .file_edit import styled_replacement
from .office import NS, insert_equation


_PACKAGE = "http://schemas.microsoft.com/office/2006/xmlPackage"
_STORIES = {1: "body", 2: "footnotes", 3: "endnotes", 4: "comments", 5: "textFrame",
            6: "evenHeader", 7: "primaryHeader", 8: "evenFooter", 9: "primaryFooter",
            10: "firstHeader", 11: "firstFooter"}


def _bridge(app):
    import pythoncom

    for addin in app.COMAddIns:
        if addin.ProgId.startswith("FormulaEditor.Ribbon.B") and addin.Connect:
            bridge = addin.Object
            try:
                bridge._oleobj_.GetIDsOfNames("DocumentWindowHandle")
            except (AttributeError, pythoncom.com_error):
                continue
            return bridge
    raise ValueError("Live editing requires the current Formula Editor add-in. Run office-ribbon/setup.ps1 -ReloadRunning.")


def _word_stories(app, doc):
    import pythoncom

    try:
        bridge = _bridge(app)
        bridge._oleobj_.GetIDsOfNames("GetWordEquationStories")
    except (ValueError, pythoncom.com_error):
        # Listing also works on installations without the current add-in.
        for first in doc.StoryRanges:
            story = first
            while story is not None:
                yield story
                story = story.NextStoryRange
    else:
        yield from bridge.GetWordEquationStories()


def _word(app, equation_id, equation):
    doc = app.ActiveDocument
    scope = ("active-word", doc.FullName, int(app.ActiveWindow.Hwnd))
    entries = []
    indices = {}
    for story in _word_stories(app, doc):
        kind = int(story.StoryType)
        story_index = indices.get(kind, 0) + 1
        indices[kind] = story_index
        maths = story.OMaths
        count = maths.Count
        revision = hashlib.sha256((story.Text or "").encode("utf-8", "surrogatepass")).hexdigest() if count else None
        for index in range(1, count + 1):
            address = f"w.{kind}.{story_index}.{index}"
            if equation_id is not None and not equation_id.startswith(address + "-"):
                continue
            target = maths.Item(index).Range.Duplicate
            raw = target.WordOpenXML
            package = parse_xml(raw.encode("utf-8"))
            part = package.find(f"{{{_PACKAGE}}}part[@{{{_PACKAGE}}}name='/word/document.xml']")
            nodes = part.findall(".//w:body//m:oMath", NS) if part is not None else []
            if len(nodes) != 1:
                raise ValueError("Word could not isolate a native equation in the selected story.")
            location = {"story": _STORIES.get(kind, str(kind)), "storyIndex": story_index,
                        "equation": index, "start": target.Start, "end": target.End}
            node = nodes[0]
            node.getparent().remove(node)
            entry = Equation.at((scope, revision, count, target.Start), address, node, location)
            if equation_id is None:
                entries.append(entry)
            else:
                find_equation([entry], equation_id)
                updated = styled_replacement(entry.node, equation, "word")
                _bridge(app).ReplaceWordMath(target, raw, ET.tostring(updated, encoding="unicode"))
                return {"host": "word", "editedId": equation_id, "location": location}
    if equation_id is not None:
        raise ValueError(STALE)
    return list_result("word", entries)


def _shape_by_id(shapes, shape_id):
    for shape in shapes:
        if shape.Id == shape_id:
            return shape
        if shape.Type == 6:  # msoGroup
            match = _shape_by_id(shape.GroupItems, shape_id)
            if match is not None:
                return match


def _ppt_target(deck, equation_id):
    import pythoncom
    from win32com.client import Dispatch

    address = re.fullmatch(r"p\.(\d+)\.(\d+)\.(\d+)\.(\d+)\.(\d+)-[0-9a-f]{24}", equation_id)
    if not address:
        raise ValueError(STALE)
    slide, shape_id, row, column, index = map(int, address.groups())
    try:
        shape = _shape_by_id(deck.Slides.FindBySlideID(slide).Shapes, shape_id)
        if shape is None or index < 1:
            raise ValueError(STALE)
        if row or column:
            shape = shape.Table.Cell(row, column).Shape
        frame = shape.TextFrame2.TextRange
        # MathZones is an indexed COM property rather than a dispatch method.
        obj = frame._oleobj_
        zone = Dispatch(obj.Invoke(obj.GetIDsOfNames("MathZones"), 0, pythoncom.DISPATCH_PROPERTYGET, True, index, 1))
        return shape, zone.Text, zone.Start, zone.Font.Name, zone.Font.Size
    except (pythoncom.com_error, AttributeError, OverflowError, TypeError) as error:
        raise ValueError(STALE) from error


def _powerpoint(app, equation_id, equation):
    deck = app.ActivePresentation
    name = deck.FullName
    bridge = _bridge(app)
    scope = ("active-powerpoint", name, bridge.DocumentWindowHandle())
    # Pin the actual COM shape and its text before verifying the native structure in the snapshot.
    pinned = _ppt_target(deck, equation_id) if equation_id is not None else None
    with TemporaryDirectory() as folder:
        snapshot = Path(folder) / "snapshot.pptx"
        deck.SaveCopyAs(str(snapshot), 24)  # ppSaveAsOpenXMLPresentation
        with ZipFile(snapshot) as package:
            entries = package_entries(package, "powerpoint", scope)
            if equation_id is None:
                return list_result("powerpoint", list(entries))
            target = find_equation(entries, equation_id)
        shape, previous, start, face, points = pinned
        updated = styled_replacement(target.node, equation, "powerpoint", live_face=face, live_size=points)
        donor = Path(folder) / "replacement.pptx"
        insert_equation(None, donor, updated, clipboard_fragment=True)
        bridge.ReplaceSlideMath(shape, target.location["slideId"], target.location["equation"],
                                previous, start, name, str(donor))
    return {"host": "powerpoint", "editedId": equation_id, "location": target.location}


def active_equations(host, equation_id=None, equation=None, *, format_size=None):
    if sys.platform != "win32":
        raise ValueError("--active requires Windows desktop Office.")
    import pythoncom
    from win32com.client import GetActiveObject

    application = "Word" if host == "word" else "PowerPoint"
    pythoncom.CoInitialize()
    try:
        try:
            app = GetActiveObject(application + ".Application")
        except pythoncom.com_error as error:
            raise ValueError(f"No running {application} session is available.") from error
        if not app.Windows.Count:
            raise ValueError(f"Open a document in {application} to use --active.")
        if format_size is not None:
            from .styles import read_style
            style = read_style({"fontSize": format_size}, new_equation=True)
            bridge = _bridge(app)
            try:
                bridge._oleobj_.GetIDsOfNames("FormatAllEquations")
            except pythoncom.com_error as error:
                raise ValueError("Reload the Formula Editor add-in to use format-all.") from error
            count = bridge.FormatAllEquations(style["fontSize"])
            return {"host": host, "count": count, **style}
        return (_word if host == "word" else _powerpoint)(app, equation_id, equation)
    except pythoncom.com_error as error:
        detail = error.excepinfo[2] if error.excepinfo else error.strerror
        raise ValueError(f"{application} could not access the active document. {detail}") from error
    finally:
        pythoncom.CoUninitialize()


def active_word_action(action, **kwargs):
    """Run chapter-break, cross-reference insertion, or number/reference refresh on active Word."""
    if sys.platform != "win32":
        raise ValueError("--active requires Windows desktop Office.")
    import pythoncom
    from win32com.client import GetActiveObject
    from .word import normalize_bookmark_name

    pythoncom.CoInitialize()
    try:
        try:
            app = GetActiveObject("Word.Application")
        except pythoncom.com_error as error:
            raise ValueError("No running Word session is available.") from error
        if not app.Windows.Count:
            raise ValueError("Open a document in Word to use --active.")
        doc = app.ActiveDocument
        if action == "chapter-break":
            chapter = kwargs.get("chapter")
            point = app.Selection.Range.Duplicate
            point.Collapse(0)
            instr = f"Chapter \\r {chapter} \\h" if chapter is not None else r"Chapter \h"
            f1 = point.Fields.Add(point, 12, instr, False)  # wdFieldSequence = 12
            # Place reset field strictly AFTER f1's closing field delimiter (never inside f1.Result).
            after_pos = min(int(f1.Result.End) + 1, int(point.StoryLength) - 1)
            next_point = point.Duplicate
            next_point.SetRange(after_pos, after_pos)
            next_point.Fields.Add(next_point, 12, r"Equation \r 0 \h", False)
            for first in doc.StoryRanges:
                story = first
                while story is not None:
                    story.Fields.Update()
                    story = story.NextStoryRange
            return {"host": "word", "chapter": chapter}
        if action == "refresh-numbers":
            updated = 0
            for first in doc.StoryRanges:
                story = first
                while story is not None:
                    for field in story.Fields:
                        if field.Type in (12, 3, 10) and not field.Locked:  # SEQ=12, REF=3, STYLEREF=10
                            field.Update()
                            updated += 1
                    story = story.NextStoryRange
            return {"host": "word", "updatedFields": updated}
        if action == "ref":
            target = str(kwargs.get("target") or "").strip()
            prefix = kwargs.get("prefix") or ""
            if not target:
                raise ValueError("Specify --target bookmark name for active Word cross-reference.")
            bookmark = None
            for cand in (target, normalize_bookmark_name(target)):
                if doc.Bookmarks.Exists(cand):
                    bookmark = cand
                    break
            if bookmark is None:
                raise ValueError(f"Bookmark '{target}' was not found in the active Word document.")
            point = app.Selection.Range.Duplicate
            point.Collapse(0)
            if prefix:
                point.InsertAfter(prefix)
                point.Collapse(0)
            fld = point.Fields.Add(point, 3, f"{bookmark} \\h \\* MERGEFORMAT", True)  # wdFieldRef = 3
            fld.Update()
            return {"host": "word", "bookmark": bookmark, "display": fld.Result.Text.strip(), "prefix": prefix}
        raise ValueError(f"Unknown active Word action: {action}")
    except pythoncom.com_error as error:
        detail = error.excepinfo[2] if error.excepinfo else error.strerror
        raise ValueError(f"Word could not complete {action}. {detail}") from error
    finally:
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    # The PowerPoint Ribbon pins its own COM instance and document before dispatch.
    import pythoncom
    from win32com.client import Dispatch

    try:
        moniker = pythoncom.CreateItemMoniker("!", sys.argv[1])
        obj = pythoncom.GetRunningObjectTable().GetObject(moniker)
        bridge = Dispatch(obj.QueryInterface(pythoncom.IID_IDispatch))
        print(bridge.FormatWindowEquations(int(sys.argv[2]), float(sys.argv[3])))
    except pythoncom.com_error as exc:
        print(exc.excepinfo[2] if exc.excepinfo and exc.excepinfo[2] else str(exc), file=sys.stderr)
        sys.exit(1)
