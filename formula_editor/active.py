import sys
from pathlib import Path
from tempfile import TemporaryDirectory

from .office import insert_equation


def insert_word(app, path):
    point = app.Selection.Range.Duplicate
    point.Collapse(0)  # wdCollapseEnd: preserve selected text.
    sample = app.Documents.Open(str(path), ReadOnly=True, AddToRecentFiles=False, Visible=False)
    try:
        point.FormattedText = sample.OMaths.Item(1).Range.FormattedText
    finally:
        sample.Close(0)


def insert_powerpoint(app, path):
    slide = app.ActiveWindow.View.Slide
    sample = app.Presentations.Open(str(path), ReadOnly=True, WithWindow=False)
    try:
        sample.Slides.Item(1).Shapes.Item(1).Copy()
        slide.Shapes.Paste()
    finally:
        sample.Close()


def insert_active(host, equation, *, font=None, font_size=None, layout=None, numbered=False,
                  chapter=None, chapter_sep=".", label=None):
    if sys.platform != "win32":
        raise ValueError("Active insertion requires Windows desktop Office.")
    import pythoncom
    from win32com.client import GetActiveObject

    word = host == "word"
    if not word and (layout is not None or numbered or chapter is not None or label is not None):
        raise ValueError("--layout, --numbered, --chapter and --label apply only to Word.")
    application = "Word" if word else "PowerPoint"
    structured_word = word and (layout is not None or numbered or chapter is not None or label is not None)
    with TemporaryDirectory() as folder:
        path = Path(folder) / ("formula.docx" if word else "formula.pptx")
        insert_equation(None, path, equation, font=font, font_size=font_size)
        pythoncom.CoInitialize()
        try:
            app = GetActiveObject(application + ".Application")
            if structured_word:
                from .active_edit import _bridge
                from .word import _parse_chapter_option, normalize_bookmark_name
                parsed_chapter = _parse_chapter_option(chapter)
                if parsed_chapter is not None:
                    numbered = True
                chosen_layout = layout or ("chapter" if parsed_chapter is not None else "numbered" if numbered else "inline")
                if numbered and chosen_layout == "display":
                    chosen_layout = "chapter" if parsed_chapter is not None else "numbered"
                if numbered and chosen_layout == "inline":
                    raise ValueError("--numbered requires a display equation.")
                chap_mode = ""
                if parsed_chapter is not None:
                    chap_mode = str(parsed_chapter)
                bm = normalize_bookmark_name(label) if label else ""
                bridge = _bridge(app)
                try:
                    bridge._oleobj_.GetIDsOfNames("InsertWordEquation")
                except pythoncom.com_error as err:
                    raise ValueError(
                        "Structured --active word insertion requires the updated Formula Editor add-in. "
                        "Run office-ribbon/setup.ps1 -ReloadRunning."
                    ) from err
                created_bm = bridge.InsertWordEquation(str(path), chosen_layout, chap_mode, chapter_sep or ".", bm)
                return created_bm or None
            if word:
                insert_word(app, path)
            else:
                insert_powerpoint(app, path)
            return None
        except pythoncom.com_error as error:
            detail = error.excepinfo[2] if error.excepinfo else error.strerror
            raise ValueError(f"Open an editable {application} document and select the destination. {detail}") from error
        finally:
            pythoncom.CoUninitialize()
