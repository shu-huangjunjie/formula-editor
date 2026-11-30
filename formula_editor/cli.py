import argparse
import json
import math
import sys
from pathlib import Path
from zipfile import BadZipFile

from lxml.etree import LxmlError

from .equations import to_office_math
from .office import insert_equation
from .styles import DEFAULT_STYLE


def coordinate(text):
    value = float(text)
    if not math.isfinite(value) or value < 0:
        raise argparse.ArgumentTypeError("Expected a finite nonnegative coordinate in inches.")
    return value


def add_source(parser):
    inputs = parser.add_mutually_exclusive_group(required=True)
    inputs.add_argument("--latex", help="LaTeX math expression (supports \\ce{...} and \\pu{...}).")
    inputs.add_argument("--chem", help="ChemType / mhchem chemical formula expression (e.g. '2H2 + O2 -> 2H2O').")
    inputs.add_argument("--mathml", help="Presentation MathML.")
    inputs.add_argument("--stdin", choices=["latex", "mathml", "chem"], help="Read UTF-8 input from stdin.")


def read_equation(args):
    if args.stdin:
        return to_office_math(sys.stdin.buffer.read().decode("utf-8-sig"), args.stdin)
    if args.mathml is not None:
        return to_office_math(args.mathml, "mathml")
    if getattr(args, "chem", None) is not None:
        return to_office_math(args.chem, "chem")
    return to_office_math(args.latex, "latex")


def main():
    parser = argparse.ArgumentParser(
        prog="formula",
        description="List, insert, edit, format, OCR, and diagnose native Office equations.",
    )
    commands = parser.add_subparsers(dest="command", required=True)

    # ui
    ui = commands.add_parser("ui", help="Launch the local visual editor.")
    ui.add_argument("--port", type=int, default=48765, help="Local port (default: 48765, use 0 for an available port).")
    ui.add_argument("--no-browser", action="store_true", help="Print URL without opening a browser.")

    # insert
    insert = commands.add_parser("insert", help="Create or extend a Word document or PowerPoint deck.")
    insert.add_argument("--file", type=Path, help="Existing input .docx or .pptx.")
    insert.add_argument("--active", choices=["word", "powerpoint"], help="Insert into the active desktop document.")
    insert.add_argument("--output", type=Path, help="New file to create (default: INPUT.formula.EXT).")
    add_source(insert)
    insert.add_argument("--paragraph", type=int, help="Word file: target a body paragraph (1-based).")
    insert.add_argument("--layout", choices=["inline", "display"],
                        help="Word file: append inline to the paragraph or place a centered display after it.")
    insert.add_argument("--numbered", action="store_true",
                        help="Word file: add a right-aligned SEQ Equation field to a display equation.")
    insert.add_argument("--chapter",
                        help="Word file: chapter-based numbering (e.g. '1', 'auto', 'seq', 'heading', 'heading1').")
    insert.add_argument("--chapter-sep", default=".", choices=[".", "-", "–"],
                        help="Word file: separator between chapter and equation number (default: '.').")
    insert.add_argument("--label", help="Word file: bookmark name for cross-referencing (e.g. 'eq:gauss').")
    insert.add_argument("--font", default=DEFAULT_STYLE["font"],
                        help="Equation font family for Word or PowerPoint (default: %(default)s).")
    insert.add_argument("--font-size", type=float, metavar="PT", default=DEFAULT_STYLE["fontSize"],
                        help="Equation size in points, from 1 to 1638 in half-point steps (default: %(default)s).")
    insert.add_argument("--slide", type=int, help="PowerPoint: slide number, starting at 1.")
    insert.add_argument("--x", type=coordinate, help="PowerPoint: left offset in inches (default 0.5).")
    insert.add_argument("--y", type=coordinate, help="PowerPoint: top offset in inches (default 0.5).")

    # list / edit / format-all
    listing = commands.add_parser("list", help="List native equations, IDs, locations, numbers, and LaTeX as JSON.")
    edit = commands.add_parser("edit", help="Replace a listed equation in place without opening the editor.")
    batch = commands.add_parser("format-all", help="Format all native equations using the Times/Symbol/MT Extra rules.")
    batch.add_argument("--font", default=DEFAULT_STYLE["font"],
                       help="Equation font family (default: %(default)s).")
    batch.add_argument("--font-size", type=float, default=DEFAULT_STYLE["fontSize"], metavar="PT",
                       help="Base size in points (default: %(default)s, half-point steps).")
    batch.add_argument("--refresh-numbers", action="store_true",
                       help="Word file/dir: also refresh chapter, equation, and cross-reference field caches.")

    for command in (listing, edit):
        target = command.add_mutually_exclusive_group(required=True)
        target.add_argument("--file", type=Path, help="Path to an existing .docx or .pptx.")
        target.add_argument("--active", choices=["word", "powerpoint"], help="Use the open desktop document.")

    batch_target = batch.add_mutually_exclusive_group(required=True)
    batch_target.add_argument("--file", type=Path, help="Path to an existing .docx or .pptx.")
    batch_target.add_argument("--dir", type=Path, help="Process all .docx and .pptx files in a directory.")
    batch_target.add_argument("--active", choices=["word", "powerpoint"], help="Use the open desktop document.")
    batch.add_argument("--output-dir", type=Path, help="Directory mode: write copies into this directory.")
    batch.add_argument("--recursive", action="store_true", help="Directory mode: recurse into subdirectories.")

    edit.add_argument("--id", required=True, help="Equation ID returned by list for this document.")
    for command in (edit, batch):
        command.add_argument("--output", type=Path, help="Write a new copy instead of updating the input file.")
    add_source(edit)

    # chapter-break
    chap_break = commands.add_parser("chapter-break", help="Insert a hidden Word chapter break and reset equation numbering.")
    cb_target = chap_break.add_mutually_exclusive_group(required=True)
    cb_target.add_argument("--file", type=Path, help="Path to a Word .docx file.")
    cb_target.add_argument("--active", choices=["word"], help="Insert at cursor in the active Word document.")
    chap_break.add_argument("--output", type=Path, help="Write a new copy instead of updating the input file.")
    chap_break.add_argument("--paragraph", type=int, help="Word file: 1-based paragraph to host the hidden chapter break.")
    chap_break.add_argument("--chapter", type=int, help="Explicit chapter number (>= 1). Omit to auto-increment.")

    # ref (cross-reference)
    ref = commands.add_parser("ref", help="Insert a live clickable Word cross-reference (REF field) to an equation.")
    ref_target = ref.add_mutually_exclusive_group(required=True)
    ref_target.add_argument("--file", type=Path, help="Path to a Word .docx file.")
    ref_target.add_argument("--active", choices=["word"], help="Insert at cursor in the active Word document.")
    ref.add_argument("--output", type=Path, help="Write a new copy instead of updating the input file.")
    ref.add_argument("--paragraph", type=int, help="Word file: 1-based paragraph to append the reference.")
    ref_pick = ref.add_mutually_exclusive_group(required=True)
    ref_pick.add_argument("--target", help="Bookmark name, displayed number like '(1.1)', or 1-based numbered index.")
    ref_pick.add_argument("--id", help="Word file: equation ID returned by 'formula list'.")
    ref.add_argument("--prefix", default="", help="Optional prefix text before the reference (e.g. '式 ').")
    ref.add_argument("--font", help="Optional font family for the reference text.")
    ref.add_argument("--font-size", type=float, metavar="PT", help="Optional font size in points for the reference text.")

    # refresh-numbers
    refresh = commands.add_parser("refresh-numbers", help="Recalculate Word chapter, equation, and REF cross-reference fields.")
    rf_target = refresh.add_mutually_exclusive_group(required=True)
    rf_target.add_argument("--file", type=Path, help="Path to a Word .docx file.")
    rf_target.add_argument("--active", choices=["word"], help="Refresh fields in the active Word document.")
    refresh.add_argument("--output", type=Path, help="Write a new copy instead of updating the input file.")

    # diagnose (alias check)
    diag = commands.add_parser("diagnose", aliases=["check"],
                               help="Inspect Word/PowerPoint documents for equation style, legacy OLE, numbering, and ref issues.")
    dg_target = diag.add_mutually_exclusive_group(required=True)
    dg_target.add_argument("--file", type=Path, help="Path to an existing .docx or .pptx.")
    dg_target.add_argument("--dir", type=Path, help="Inspect all .docx and .pptx files in a directory.")
    dg_target.add_argument("--active", choices=["word", "powerpoint"], help="Inspect the currently open Office document.")
    diag.add_argument("--recursive", action="store_true", help="Directory mode: recurse into subdirectories.")
    diag.add_argument("--font", default=DEFAULT_STYLE["font"], help="Expected equation font (default: %(default)s).")
    diag.add_argument("--font-size", type=float, default=DEFAULT_STYLE["fontSize"], metavar="PT",
                      help="Expected equation size in points (default: %(default)s).")
    diag.add_argument("--fix", action="store_true", help="Repair auto-fixable style, spacing, and numbering issues.")
    diag.add_argument("--output", type=Path, help="File mode with --fix: write repaired copy instead of updating in place.")
    diag.add_argument("--output-dir", type=Path, help="Directory mode with --fix: write repaired copies into this directory.")

    # ocr
    ocr = commands.add_parser("ocr", help="Recognize a mathematical formula image, clipboard screenshot, or Windows Ink.")
    ocr_src = ocr.add_mutually_exclusive_group(required=True)
    ocr_src.add_argument("--image", type=Path, help="Path to a formula image (PNG/JPG/BMP/WebP).")
    ocr_src.add_argument("--clipboard", action="store_true", help="Read a screenshot image from the system clipboard.")
    ocr_src.add_argument("--ink", action="store_true", help="Open the Windows native handwriting Math Input Control.")
    ocr.add_argument("--handwriting", action="store_true", help="Optimize preprocessing for handwritten strokes.")
    ocr.add_argument("--engine", choices=["local", "vision"], default="local",
                     help="Recognition backend: local ONNX (default) or configured vision API.")
    ocr.add_argument("--insert-active", choices=["word", "powerpoint"],
                     help="Optionally insert the recognized equation directly into active Word or PowerPoint.")
    ocr.add_argument("--font", default=DEFAULT_STYLE["font"], help="Font when using --insert-active.")
    ocr.add_argument("--font-size", type=float, default=DEFAULT_STYLE["fontSize"], metavar="PT",
                     help="Font size when using --insert-active.")

    # version / update
    commands.add_parser("version", help="Print the installed Formula Editor version and update repository.")
    upd = commands.add_parser("update", help="Check GitHub Releases and apply a verified in-place update.")
    upd.add_argument("--check", action="store_true", help="Only check whether a newer release is available.")
    upd.add_argument("--repo", help="GitHub repository slug (owner/repo, default: shu-huangjunjie/formula-editor).")
    upd.add_argument("--bundle", type=Path, help="Apply an already-downloaded local release .zip bundle.")
    upd.add_argument("--no-ribbon", action="store_true", help="Skip recompiling/reloading the Office Ribbon add-in.")
    upd.add_argument("--force", action="store_true", help="Reinstall even if remote version matches current version.")

    args = parser.parse_args()
    try:
        if args.command == "version":
            from . import __version__
            from .updater import get_update_repo
            print(json.dumps({"ok": True, "version": __version__, "repo": get_update_repo()}, ensure_ascii=False))
            return 0

        if args.command == "update":
            from .updater import apply_update, check_update, save_update_repo
            if args.repo:
                save_update_repo(args.repo)
            if args.check:
                result = check_update(args.repo)
            else:
                result = apply_update(
                    args.repo, reload_ribbon=not args.no_ribbon, force=args.force,
                    download_url=str(args.bundle) if args.bundle else None,
                )
            print(json.dumps({"ok": True, **result}, ensure_ascii=False))
            return 0

        if args.command == "ui":
            from .server import serve
            serve(args.port, not args.no_browser)
            return 0

        if args.command == "ocr":
            from .ocr import open_windows_math_input, read_clipboard_image, recognize_file, recognize_image
            if args.ink:
                result = open_windows_math_input()
            elif args.clipboard:
                result = recognize_image(read_clipboard_image(), is_handwriting=args.handwriting, engine=args.engine)
            else:
                result = recognize_file(args.image, is_handwriting=args.handwriting, engine=args.engine)
            if args.insert_active and result.get("latex"):
                from .active import insert_active
                eq = to_office_math(result["latex"], "latex")
                insert_active(args.insert_active, eq, font=args.font, font_size=args.font_size)
                result["insertedHost"] = args.insert_active
            print(json.dumps({"ok": True, **result}, ensure_ascii=False))
            return 0

        if args.command in ("diagnose", "check"):
            from .diagnose import batch_directory, diagnose_active, diagnose_directory, diagnose_file, repair_file
            if args.active:
                if args.fix or args.output or args.output_dir:
                    raise ValueError("--fix and --output apply only to --file or --dir. Use 'format-all --active' for live docs.")
                result = diagnose_active(args.active, target_font=args.font, target_size=args.font_size)
            elif args.dir:
                if args.output:
                    raise ValueError("Use --output-dir with --dir.")
                if args.fix:
                    result = batch_directory(args.dir, args.output_dir, recursive=args.recursive,
                                             font=args.font, font_size=args.font_size, refresh_numbers=True)
                else:
                    result = diagnose_directory(args.dir, recursive=args.recursive,
                                                target_font=args.font, target_size=args.font_size)
            else:
                if args.output_dir:
                    raise ValueError("Use --output with --file.")
                if args.fix:
                    result = repair_file(args.file, args.output, font=args.font, font_size=args.font_size,
                                         refresh_numbers=True)
                else:
                    result = diagnose_file(args.file, target_font=args.font, target_size=args.font_size)
            print(json.dumps({"ok": True, **result}, ensure_ascii=False))
            return 0

        if args.command == "chapter-break":
            if args.active:
                if args.output is not None or args.paragraph is not None:
                    raise ValueError("--output and --paragraph apply only to --file.")
                from .active_edit import active_word_action
                result = active_word_action("chapter-break", chapter=args.chapter)
            else:
                from .file_edit import chapter_break_file
                result = chapter_break_file(args.file, args.output, paragraph=args.paragraph, chapter=args.chapter)
            print(json.dumps({"ok": True, **result}, ensure_ascii=False))
            return 0

        if args.command == "ref":
            if args.active:
                if args.output is not None or args.paragraph is not None or args.id is not None:
                    raise ValueError("--output, --paragraph, and --id apply only to --file.")
                from .active_edit import active_word_action
                result = active_word_action("ref", target=args.target, prefix=args.prefix)
            else:
                from .file_edit import insert_reference_file
                result = insert_reference_file(args.file, args.output, target=args.target, equation_id=args.id,
                                               paragraph=args.paragraph, prefix=args.prefix,
                                               font=args.font, font_size=args.font_size)
            print(json.dumps({"ok": True, **result}, ensure_ascii=False))
            return 0

        if args.command == "refresh-numbers":
            if args.active:
                if args.output is not None:
                    raise ValueError("--output applies only to --file.")
                from .active_edit import active_word_action
                result = active_word_action("refresh-numbers")
            else:
                from .file_edit import refresh_numbers_file
                result = refresh_numbers_file(args.file, args.output)
            print(json.dumps({"ok": True, **result}, ensure_ascii=False))
            return 0

        if args.command in ("list", "edit", "format-all"):
            if args.active and (getattr(args, "output", None) is not None or getattr(args, "output_dir", None) is not None):
                raise ValueError("--output is available only with --file or --dir.")
            equation = read_equation(args) if args.command == "edit" else None
            if args.command == "format-all":
                if getattr(args, "dir", None) is not None:
                    if args.output is not None:
                        raise ValueError("Use --output-dir with --dir.")
                    from .diagnose import batch_directory
                    result = batch_directory(args.dir, args.output_dir, recursive=args.recursive,
                                             font=args.font, font_size=args.font_size,
                                             refresh_numbers=args.refresh_numbers)
                elif args.active:
                    from .active_edit import active_equations
                    result = active_equations(args.active, format_size=args.font_size)
                else:
                    if args.refresh_numbers or args.font.casefold() != DEFAULT_STYLE["font"].casefold():
                        from .diagnose import repair_file
                        result = repair_file(args.file, args.output, font=args.font, font_size=args.font_size,
                                             refresh_numbers=args.refresh_numbers)
                    else:
                        from .batch import format_all_file
                        result = format_all_file(args.file, args.output, args.font_size)
            elif args.active:
                from .active_edit import active_equations
                result = active_equations(args.active, getattr(args, "id", None), equation)
            elif args.command == "list":
                from .file_edit import list_file
                result = list_file(args.file)
            else:
                from .file_edit import edit_file
                result = edit_file(args.file, args.output, args.id, equation)
            print(json.dumps({"ok": True, **result}, ensure_ascii=False))
            return 0

        # insert
        output = args.output
        if args.active and any(v is not None for v in
                               (args.file, output, args.paragraph, args.slide, args.x, args.y)):
            raise ValueError("--active uses the current selection. Omit file and positioning options.")
        if args.active == "powerpoint" and (
                args.numbered or args.layout is not None or args.chapter is not None or args.label is not None):
            raise ValueError("--layout, --numbered, --chapter and --label require Word (.docx or --active word).")
        if output is None and not args.active:
            if args.file is None:
                raise ValueError("Specify --output to create a document or --file to extend one.")
            output = args.file.with_suffix(".formula" + args.file.suffix)
        equation = read_equation(args)
        if args.active:
            from .active import insert_active
            bookmark = insert_active(
                args.active, equation, font=args.font, font_size=args.font_size,
                layout=args.layout, numbered=args.numbered,
                chapter=args.chapter, chapter_sep=args.chapter_sep, label=args.label,
            )
            payload = {"ok": True, "host": args.active}
            if bookmark:
                payload["bookmark"] = bookmark
            print(json.dumps(payload, ensure_ascii=False))
            return 0
        bookmark = insert_equation(
            args.file, output, equation, slide=args.slide, paragraph=args.paragraph,
            x=args.x, y=args.y, layout=args.layout, numbered=args.numbered,
            font=args.font, font_size=args.font_size,
            chapter=args.chapter, chapter_sep=args.chapter_sep, label=args.label,
        )
        payload = {"ok": True, "output": str(output.resolve())}
        if bookmark:
            payload["bookmark"] = bookmark
        print(json.dumps(payload, ensure_ascii=False))
        return 0
    except (ValueError, OSError, BadZipFile, KeyError, LxmlError) as error:
        print(json.dumps({"ok": False, "error": str(error)}, ensure_ascii=False), file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
