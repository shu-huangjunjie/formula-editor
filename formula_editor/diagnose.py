"""Document formula diagnostics, audit, and one-click repair for Word (.docx) and PowerPoint (.pptx)."""
import re
from collections import Counter
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile

from docx.oxml.ns import qn
from lxml import etree as ET

from .batch import format_all_file
from .catalog import latex_previews, package_entries
from .equations import parse_xml
from .file_edit import _base_style, _host, file_scope, package_update
from .font_fallback import PRIMARY
from .office import NS, related_part, slide_math, tag
from .styles import DEFAULT_STYLE, read_style
from .symbol_fonts import STYLE_FACES
from .word import (_CHAPTER_SEQUENCE, _EQUATION_SEQUENCE, _REF_FIELD, _STYLEREF_FIELD,
                   _bookmark_display_map, _fields, _is_hidden_field, _visible_label_text,
                   equation_number_info, equation_number_location, format_math,
                   format_right_number, refresh_word_numbers)
from .word_fonts import semantic_run_text

_OLE_NS = "urn:schemas-microsoft-com:office:office"
_VML_NS = "urn:schemas-microsoft-com:vml"
_DRAWING_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_EQUATION_PROGID = re.compile(r"(?:equation|mathtype)", re.I)
_IMAGE_EQ_HINT = re.compile(r"(?:mathtype|equation|formula|公式)", re.I)
_STYLEREF_ERR = re.compile(r"(?:Error!\s*No text of specified style|错误!\s*文档中没有指定样式)", re.I)
_PARSED_NUM = re.compile(r"^[(\（]\s*(?:(\d+)[.\-–])?(\d+)\s*[)\）]$")


def _detect_word_legacy(root, part):
    """Detect legacy MathType/MS Equation OLE objects and suspicious equation images in a Word part."""
    ole_issues = []
    img_issues = []
    paragraphs = {p: i for i, p in enumerate(root.iter(tag("w:p")), 1)}

    for obj in root.iter(tag("w:object")):
        ole = obj.find(f".//{{{_OLE_NS}}}OLEObject")
        prog_id = ole.get("ProgID", "") if ole is not None else ""
        if prog_id and _EQUATION_PROGID.search(prog_id):
            p = next(obj.iterancestors(tag("w:p")), None)
            ole_issues.append({
                "severity": "warning",
                "code": "LEGACY_OLE_EQUATION",
                "message": f"检测到旧版 {prog_id} 对象，不是 Office 原生公式（批量排版不会修改它）。",
                "location": {"part": part, "paragraph": paragraphs.get(p, 0), "progId": prog_id},
                "equationId": None,
                "autoFixable": False,
            })

    # Detect embedded images explicitly named as equations/MathType or placed inside numbered equation rows
    for drawing in root.iter(tag("w:drawing")):
        doc_pr = drawing.find(f".//{{{_DRAWING_WP_NS}}}docPr")
        name = (doc_pr.get("name", "") if doc_pr is not None else "") + " " + (
            doc_pr.get("descr", "") if doc_pr is not None else ""
        )
        p = next(drawing.iterancestors(tag("w:p")), None)
        in_numbered_row = False
        cell = next(drawing.iterancestors(tag("w:tc")), None)
        if cell is not None:
            cells = cell.getparent().findall(tag("w:tc"))
            if len(cells) in (2, 3) and cells[-2] is cell:
                right_text = _visible_label_text(cells[-1])
                if re.fullmatch(r"(?:\(\s*\d+(?:[.\-–]\d+)*\s*\)|（\s*\d+(?:[.\-–]\d+)*\s*）)", right_text):
                    in_numbered_row = True
        if _IMAGE_EQ_HINT.search(name) or in_numbered_row:
            img_issues.append({
                "severity": "info",
                "code": "IMAGE_EQUATION_HINT",
                "message": "检测到疑似公式图片（不可直接原位编辑，可使用本工具图片 OCR 识别转为原生公式）。",
                "location": {"part": part, "paragraph": paragraphs.get(p, 0)},
                "equationId": None,
                "autoFixable": False,
            })
    return ole_issues, img_issues


def _detect_slide_legacy(root, slide_num, slide_id):
    """Detect legacy MathType/Equation OLE objects and equation image hints in a PowerPoint slide."""
    ole_issues = []
    img_issues = []
    for ole in root.iter(tag("p:oleObj")):
        prog_id = ole.get("progId", "") or ole.get("name", "")
        if _EQUATION_PROGID.search(prog_id):
            ole_issues.append({
                "severity": "warning",
                "code": "LEGACY_OLE_EQUATION",
                "message": f"第 {slide_num} 页检测到旧版 {prog_id} 对象，不是原生公式。",
                "location": {"slide": slide_num, "slideId": slide_id, "progId": prog_id},
                "equationId": None,
                "autoFixable": False,
            })
    for pic in root.iter(tag("p:pic")):
        props = pic.find("p:nvPicPr/p:cNvPr", NS)
        label = ((props.get("name", "") if props is not None else "") + " " +
                 (props.get("descr", "") if props is not None else ""))
        if _IMAGE_EQ_HINT.search(label):
            img_issues.append({
                "severity": "info",
                "code": "IMAGE_EQUATION_HINT",
                "message": f"第 {slide_num} 页检测到疑似公式图片（{props.get('name', '') if props is not None else ''}），可用 OCR 识别为原生公式。",
                "location": {"slide": slide_num, "slideId": slide_id},
                "equationId": None,
                "autoFixable": False,
            })
    return ole_issues, img_issues


def _equation_style_info(node, host):
    """Extract logical base font family and point size from a native equation node."""
    word = host == "word"
    runs = list(node.iter(tag("m:r")))
    scripts = {tag("m:" + name) for name in ("sub", "sup", "deg", "lim")}
    baseline = [r for r in runs if not any(p.tag in scripts for p in r.iterancestors())] or runs
    ordinary = [r for r in baseline if r.find("m:rPr/m:nor", NS) is not None]
    family, raw_size = _base_style(ordinary + baseline, word)
    points = round(float(raw_size) / (2 if word else 100), 2) if raw_size else None
    return family, points


def _spacing_signature(node):
    """Return a compact structural signature of operator spacing (opEmu boxes + spacing delimiters)."""
    boxes = sum(1 for b in node.iter(qn("m:box"))
                if b.find("m:boxPr/m:opEmu", NS) is not None)
    delims = []
    for d in node.iter(qn("m:d")):
        beg = d.find("m:dPr/m:begChr", NS)
        end = d.find("m:dPr/m:endChr", NS)
        bv = beg.get(qn("m:val")) if beg is not None else None
        ev = end.get(qn("m:val")) if end is not None else None
        if bv in ("", "\u2009", "\u205f", "\u200a") and ev in ("", "\u2009", "\u205f", "\u200a") and (bv or ev):
            delims.append((bv, ev))
    return boxes, len(delims)


def _needs_style_or_spacing(node, host, target_font, target_size):
    """Compare an equation against freshly formatted output to detect font, size, and spacing drift."""
    font_mismatch = False
    size_mismatch = False
    spacing_mismatch = False

    family, points = _equation_style_info(node, host)
    if target_font and (not family or family.casefold() != target_font.casefold()):
        font_mismatch = True
    if target_size is not None and (points is None or abs(points - target_size) > 0.05):
        size_mismatch = True

    # Check if Times New Roman symbol-font rules (Symbol/MT Extra) or spacing are missing.
    formatter = format_math if host == "word" else slide_math
    try:
        ideal = formatter(deepcopy(node), target_font, target_size)
    except ValueError:
        return font_mismatch, size_mismatch, spacing_mismatch, family, points

    if _spacing_signature(node) != _spacing_signature(ideal):
        spacing_mismatch = True

    if not font_mismatch and target_font and target_font.casefold() == PRIMARY.casefold():
        # Check physical fonts on runs vs ideal (catches equations formatted with plain Times without Symbol/MT Extra)
        prop_path = "w:rPr/w:rFonts" if host == "word" else "a:rPr/a:latin"
        attr = qn("w:ascii") if host == "word" else "typeface"
        actual_faces = Counter(
            r.find(prop_path, NS).get(attr)
            for r in node.iter(qn("m:r"))
            if r.find(prop_path, NS) is not None and r.find(prop_path, NS).get(attr)
        )
        ideal_faces = Counter(
            r.find(prop_path, NS).get(attr)
            for r in ideal.iter(qn("m:r"))
            if r.find(prop_path, NS) is not None and r.find(prop_path, NS).get(attr)
        )
        if any(ideal_faces[f] > actual_faces[f] for f in STYLE_FACES):
            font_mismatch = True

    return font_mismatch, size_mismatch, spacing_mismatch, family, points


def _check_word_number_and_refs(root, target_font, target_size):
    """Audit Word numbering fields (stale caches, locked fields) and cross-references (broken/stale)."""
    issues = []
    body = root.find(qn("w:body"))
    if body is None:
        return issues, 0

    # Compare current cached field values against a deep-copied refreshed document.
    refreshed_root = deepcopy(root)
    refresh_word_numbers(refreshed_root)
    refreshed_body = refreshed_root.find(qn("w:body"))

    before_fields = list(_fields(body))
    after_fields = list(_fields(refreshed_body))
    bookmarks_after = _bookmark_display_map(refreshed_body)
    ref_count = 0

    for (fld_b, instr_b, res_b), (_, _, res_a) in zip(before_fields, after_fields):
        locked = fld_b.get(qn("w:fldLock"), "").lower() in ("true", "1", "on")
        cached_b = "".join(t.text or "" for t in res_b).strip()
        cached_a = "".join(t.text or "" for t in res_a).strip()

        ref_m = _REF_FIELD.match(instr_b)
        if ref_m:
            ref_count += 1
            bm = ref_m.group(1)
            if bm not in bookmarks_after:
                issues.append({
                    "severity": "error",
                    "code": "BROKEN_CROSS_REFERENCE",
                    "message": f"交叉引用指向不存在的书签 '{bm}'。",
                    "location": {"bookmark": bm, "cached": cached_b},
                    "equationId": None,
                    "autoFixable": False,
                })
            elif cached_b != cached_a and not locked:
                issues.append({
                    "severity": "warning",
                    "code": "STALE_CROSS_REFERENCE",
                    "message": f"交叉引用 '{bm}' 缓存显示为 {cached_b or '(空)'}，应更新为 {cached_a}。",
                    "location": {"bookmark": bm, "cached": cached_b, "expected": cached_a},
                    "equationId": None,
                    "autoFixable": True,
                })
            continue

        if _EQUATION_SEQUENCE.match(instr_b) or _CHAPTER_SEQUENCE.match(instr_b) or _STYLEREF_FIELD.match(instr_b):
            if _STYLEREF_FIELD.match(instr_b) and _STYLEREF_ERR.search(cached_b):
                issues.append({
                    "severity": "error",
                    "code": "HEADING_NUMBER_MISSING",
                    "message": "章节编号引用标题 1 失败（文档缺少带自动编号的标题 1 样式），请为标题 1 启用多级编号或改用手动章节分隔模式。",
                    "location": {"field": instr_b.strip(), "cached": cached_b},
                    "equationId": None,
                    "autoFixable": False,
                })
                continue
            if locked:
                issues.append({
                    "severity": "info",
                    "code": "LOCKED_NUMBER_FIELD",
                    "message": f"编号域 ({instr_b.strip()}) 已锁定（w:fldLock），自动重排将跳过它。",
                    "location": {"field": instr_b.strip(), "cached": cached_b},
                    "equationId": None,
                    "autoFixable": False,
                })
            elif not _is_hidden_field(instr_b) and cached_b != cached_a:
                issues.append({
                    "severity": "warning",
                    "code": "STALE_NUMBER_CACHE",
                    "message": f"公式编号域缓存值为 '{cached_b}'，按文档顺序应为 '{cached_a}'（可执行刷新编号修复）。",
                    "location": {"field": instr_b.strip(), "cached": cached_b, "expected": cached_a},
                    "equationId": None,
                    "autoFixable": True,
                })
    return issues, ref_count


def _check_number_label_style(node, target_font, target_size):
    """Check whether a Word equation's right-side number matches target font and size."""
    loc = equation_number_location(node)
    if loc is None:
        return False
    kind, container, nodes = loc
    runs = list(container.iter(qn("w:r"))) if kind == "cell" else [r for n in nodes for r in n.iter(qn("w:r"))]
    expected_hp = str(int(target_size * 2)) if target_size is not None else None
    for run in runs:
        if not "".join(run.itertext(qn("w:t"))).strip():
            continue
        rpr = run.find(qn("w:rPr"))
        if rpr is None:
            return True
        if target_font:
            fonts = rpr.find(qn("w:rFonts"))
            face = (fonts.get(qn("w:ascii")) or fonts.get(qn("w:hAnsi")) or fonts.get(qn("w:eastAsia"))) if fonts is not None else None
            if not face or face.casefold() != target_font.casefold():
                return True
        if expected_hp:
            sz = rpr.find(qn("w:sz"))
            if sz is None:
                sz = rpr.find(qn("w:szCs"))
            if sz is None or sz.get(qn("w:val")) != expected_hp:
                return True
    return False


def _check_number_sequence_anomalies(eq_rows):
    """Detect duplicate equation numbers and skipped sequence numbers in Word document order."""
    issues = []
    seen = {}
    last_by_chapter = {}
    for row in eq_rows:
        num = row.get("number")
        if not num:
            continue
        norm = re.sub(r"\s+", "", num).replace("（", "(").replace("）", ")")
        if norm in seen:
            issues.append({
                "severity": "warning",
                "code": "DUPLICATE_EQUATION_NUMBER",
                "message": f"公式编号 {num} 重复出现（首次出现在其他位置），请检查静态编号或重复重置域。",
                "location": row["location"],
                "equationId": row["id"],
                "autoFixable": False,
            })
            continue
        seen[norm] = row["id"]
        m = _PARSED_NUM.match(norm)
        if not m:
            continue
        chap = m.group(1) or ""
        seq = int(m.group(2))
        prev = last_by_chapter.get(chap, 0)
        if seq > prev + 1:
            expected_label = f"({chap}.{prev + 1})" if chap else f"({prev + 1})"
            issues.append({
                "severity": "warning",
                "code": "NUMBER_SEQUENCE_GAP",
                "message": f"公式编号出现跳号：预期 {expected_label}，实际为 {num}。",
                "location": row["location"],
                "equationId": row["id"],
                "autoFixable": False,
            })
        last_by_chapter[chap] = max(prev, seq)
    return issues


def diagnose_file(path, *, target_font=DEFAULT_STYLE["font"], target_size=DEFAULT_STYLE["fontSize"],
                  scope=None, include_latex=True):
    """Run a comprehensive formula audit on a single .docx or .pptx file."""
    file_path = Path(path).resolve(strict=True)
    host = _host(file_path)
    style = read_style({"font": target_font, "fontSize": target_size}, new_equation=True)
    t_font, t_size = style["font"], style["fontSize"]

    issues = []
    eq_rows = []
    font_dist = Counter()
    size_dist = Counter()
    legacy_ole_count = 0
    image_hint_count = 0
    numbered_count = 0
    cross_ref_count = 0

    with ZipFile(file_path) as package:
        entries = list(package_entries(package, host, scope or file_scope(file_path)))
        previews = latex_previews([e.node for e in entries]) if include_latex else [None] * len(entries)

        # Legacy object / image scan & Word numbering/cross-ref audit
        main = related_part(package, "", rel_type="officeDocument")
        main_root = parse_xml(package.read(main))
        if host == "word":
            ole_list, img_list = _detect_word_legacy(main_root, main)
            legacy_ole_count += len(ole_list)
            image_hint_count += len(img_list)
            issues.extend(ole_list)
            issues.extend(img_list)
            ref_issues, cross_ref_count = _check_word_number_and_refs(main_root, t_font, t_size)
            issues.extend(ref_issues)
        else:
            for s_idx, sld in enumerate(main_root.findall("p:sldIdLst/p:sldId", NS), 1):
                s_id = int(sld.attrib["id"])
                part = related_part(package, main, rel_id=sld.attrib[tag("r:id")])
                s_root = parse_xml(package.read(part))
                ole_list, img_list = _detect_slide_legacy(s_root, s_idx, s_id)
                legacy_ole_count += len(ole_list)
                image_hint_count += len(img_list)
                issues.extend(ole_list)
                issues.extend(img_list)

        for entry, latex in zip(entries, previews):
            node = entry.node
            eq_issue_codes = []
            text = "".join(semantic_run_text(r) for r in node.iter(tag("m:r")))
            font_mm, size_mm, space_mm, actual_font, actual_size = _needs_style_or_spacing(
                node, host, t_font, t_size
            )
            font_dist[actual_font or "(默认/未指定)"] += 1
            size_dist[f"{actual_size:g}pt" if actual_size is not None else "(继承)"] += 1

            layout = "display" if node.getparent() is not None and node.getparent().tag == tag("m:oMathPara") else "inline"
            num_info = equation_number_info(node) if host == "word" else None
            if num_info is not None:
                numbered_count += 1
                if not num_info["isField"]:
                    eq_issue_codes.append("STATIC_NUMBER_LABEL")
                    issues.append({
                        "severity": "info",
                        "code": "STATIC_NUMBER_LABEL",
                        "message": f"公式编号 {num_info['number']} 是纯文本而非自动编号域，调整公式顺序时不会自动更新。",
                        "location": entry.location,
                        "equationId": entry.id,
                        "autoFixable": False,
                    })
                if _check_number_label_style(node, t_font, t_size):
                    eq_issue_codes.append("NUMBER_STYLE_MISMATCH")
                    issues.append({
                        "severity": "warning",
                        "code": "NUMBER_STYLE_MISMATCH",
                        "message": f"右侧编号 {num_info['number']} 的字体或字号与目标样式（{t_font} {t_size:g}pt）不一致。",
                        "location": entry.location,
                        "equationId": entry.id,
                        "autoFixable": True,
                    })

            if include_latex and latex is None:
                eq_issue_codes.append("LATEX_READBACK_FAILED")
                issues.append({
                    "severity": "warning",
                    "code": "LATEX_READBACK_FAILED",
                    "message": "该公式无法反向读取为 LaTeX，请检查是否存在特殊嵌套结构。",
                    "location": entry.location,
                    "equationId": entry.id,
                    "autoFixable": False,
                })
            if font_mm:
                eq_issue_codes.append("FONT_MISMATCH")
                issues.append({
                    "severity": "warning",
                    "code": "FONT_MISMATCH",
                    "message": f"字体为 {actual_font or '未指定'}，未按 {t_font}（+ Symbol / MT Extra）规则排版。",
                    "location": entry.location,
                    "equationId": entry.id,
                    "autoFixable": True,
                })
            if size_mm:
                eq_issue_codes.append("SIZE_MISMATCH")
                actual_str = f"{actual_size:g}pt" if actual_size is not None else "继承"
                issues.append({
                    "severity": "warning",
                    "code": "SIZE_MISMATCH",
                    "message": f"字号为 {actual_str}，与目标字号 {t_size:g}pt 不一致。",
                    "location": entry.location,
                    "equationId": entry.id,
                    "autoFixable": True,
                })
            if space_mm:
                eq_issue_codes.append("MISSING_OPERATOR_SPACING")
                issues.append({
                    "severity": "warning",
                    "code": "MISSING_OPERATOR_SPACING",
                    "message": "主公式中的等号或二元运算符（+、−、·、×）缺少 MathType 风格自动留白。",
                    "location": entry.location,
                    "equationId": entry.id,
                    "autoFixable": True,
                })

            row = {
                "id": entry.id,
                "location": entry.location,
                "latex": latex,
                "text": text,
                "layout": layout,
                "font": actual_font,
                "fontSize": actual_size,
                "issues": eq_issue_codes,
            }
            if num_info is not None:
                row["number"] = num_info["number"]
                if num_info["bookmark"]:
                    row["bookmark"] = num_info["bookmark"]
            eq_rows.append(row)

    if host == "word":
        seq_issues = _check_number_sequence_anomalies(eq_rows)
        issues.extend(seq_issues)
        by_id = {row["id"]: row for row in eq_rows}
        for item in seq_issues:
            if item["equationId"] in by_id:
                by_id[item["equationId"]]["issues"].append(item["code"])

    sev_counts = Counter(item["severity"] for item in issues)
    return {
        "file": str(file_path),
        "host": host,
        "targetStyle": style,
        "summary": {
            "nativeEquations": len(eq_rows),
            "legacyOleEquations": legacy_ole_count,
            "imageEquationHints": image_hint_count,
            "numberedEquations": numbered_count,
            "crossReferences": cross_ref_count,
            "errors": sev_counts["error"],
            "warnings": sev_counts["warning"],
            "info": sev_counts["info"],
            "autoFixable": sum(1 for item in issues if item["autoFixable"]),
            "fontDistribution": dict(font_dist),
            "sizeDistribution": dict(size_dist),
        },
        "equations": eq_rows,
        "issues": issues,
    }


def _collect_office_files(directory, *, recursive=False):
    root = Path(directory).resolve(strict=True)
    if not root.is_dir():
        raise ValueError(f"Not a directory: {directory}")
    iterator = root.rglob("*") if recursive else root.iterdir()
    files = sorted(
        p for p in iterator
        if p.is_file() and p.suffix.lower() in (".docx", ".pptx") and not p.name.startswith("~$")
    )
    return root, files


def diagnose_directory(directory, *, recursive=False, target_font=DEFAULT_STYLE["font"],
                       target_size=DEFAULT_STYLE["fontSize"]):
    """Audit all .docx and .pptx files in a directory."""
    root, files = _collect_office_files(directory, recursive=recursive)
    reports = []
    totals = Counter()
    for path in files:
        try:
            report = diagnose_file(path, target_font=target_font, target_size=target_size)
            s = report["summary"]
            for key in ("nativeEquations", "legacyOleEquations", "imageEquationHints",
                        "errors", "warnings", "info", "autoFixable"):
                totals[key] += s[key]
            reports.append({
                "file": report["file"],
                "host": report["host"],
                "ok": True,
                "summary": s,
                "issues": report["issues"],
            })
        except Exception as error:
            totals["failedFiles"] += 1
            reports.append({"file": str(path), "ok": False, "error": str(error)})
    return {
        "directory": str(root),
        "fileCount": len(files),
        "totals": dict(totals),
        "files": reports,
    }


def repair_file(source, output=None, *, font=DEFAULT_STYLE["font"], font_size=DEFAULT_STYLE["fontSize"],
                refresh_numbers=True):
    """Apply uniform typography, operator spacing, and Word number/cross-reference refresh."""
    before = diagnose_file(source, target_font=font, target_size=font_size, include_latex=False)
    style = read_style({"font": font, "fontSize": font_size}, new_equation=True)
    t_font, t_size = style["font"], style["fontSize"]

    if t_font and t_font.casefold() == PRIMARY.casefold():
        res = format_all_file(source, output, t_size)
        destination = Path(res["output"])
        count = res["count"]
        host = res["host"]
    else:
        # Custom non-Times font batch formatting
        with package_update(Path(source), Path(output) if output else None) as (package, host, destination, changes):
            entries = list(package_entries(package, host, file_scope(Path(source))))
            for entry in entries:
                node = entry.node
                changes[entry.part] = node.getroottree().getroot()
                if host == "word":
                    format_right_number(node, t_font, t_size)
                formatter = format_math if host == "word" else slide_math
                formatted = formatter(node, t_font, t_size)
                formatted.tail = node.tail
                node.getparent().replace(node, formatted)
            count = len(entries)

    # Refresh Word sequence and REF cross-reference caches in place on the destination archive.
    if host == "word" and refresh_numbers:
        with package_update(destination, None) as (package, _, _, changes):
            main = related_part(package, "", rel_type="officeDocument")
            root = parse_xml(package.read(main))
            refresh_word_numbers(root)
            changes[main] = root

    after = diagnose_file(destination, target_font=t_font, target_size=t_size, include_latex=False)
    return {
        "host": host,
        "count": count,
        **style,
        "output": str(destination),
        "beforeIssues": len(before["issues"]),
        "afterIssues": len(after["issues"]),
        "fixedIssues": max(0, len(before["issues"]) - len(after["issues"])),
        "summary": after["summary"],
    }


def batch_directory(directory, output_dir=None, *, recursive=False, font=DEFAULT_STYLE["font"],
                    font_size=DEFAULT_STYLE["fontSize"], refresh_numbers=True):
    """Batch format/repair all .docx and .pptx files in a directory."""
    root, files = _collect_office_files(directory, recursive=recursive)
    out_root = Path(output_dir).resolve() if output_dir else None
    results = []
    total_equations = 0
    total_fixed = 0
    for path in files:
        dest = None
        if out_root is not None:
            rel = path.relative_to(root)
            dest = out_root / rel
            dest.parent.mkdir(parents=True, exist_ok=True)
        try:
            res = repair_file(path, dest, font=font, font_size=font_size, refresh_numbers=refresh_numbers)
            total_equations += res["count"]
            total_fixed += res["fixedIssues"]
            results.append({"file": str(path), "ok": True, **res})
        except Exception as error:
            results.append({"file": str(path), "ok": False, "error": str(error)})
    return {
        "directory": str(root),
        "outputDirectory": str(out_root) if out_root else None,
        "fileCount": len(files),
        "processedFiles": sum(1 for r in results if r["ok"]),
        "failedFiles": sum(1 for r in results if not r["ok"]),
        "totalEquations": total_equations,
        "totalFixedIssues": total_fixed,
        "files": results,
    }


def diagnose_active(host, *, target_font=DEFAULT_STYLE["font"], target_size=DEFAULT_STYLE["fontSize"]):
    """Snapshot the active Word or PowerPoint document (without modifying it) and run diagnostics."""
    import sys
    import tempfile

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
            raise ValueError(f"Open a document in {application} to diagnose.")
        with tempfile.TemporaryDirectory() as folder:
            if host == "word":
                doc = app.ActiveDocument
                full = Path(doc.FullName) if doc.FullName else None
                if doc.Saved and full is not None and full.is_file() and full.suffix.lower() == ".docx":
                    return diagnose_file(full, target_font=target_font, target_size=target_size)
                snapshot = Path(folder) / "snapshot.docx"
                scratch = app.Documents.Add(Visible=False)
                try:
                    scratch.Content.InsertXML(doc.Content.WordOpenXML)
                    scratch.SaveAs2(str(snapshot), FileFormat=16)  # wdFormatDocumentDefault
                finally:
                    scratch.Close(0)
                report = diagnose_file(snapshot, target_font=target_font, target_size=target_size)
                report["file"] = doc.FullName or doc.Name
                return report
            else:
                deck = app.ActivePresentation
                snapshot = Path(folder) / "snapshot.pptx"
                deck.SaveCopyAs(str(snapshot), 24)  # ppSaveAsOpenXMLPresentation
                report = diagnose_file(snapshot, target_font=target_font, target_size=target_size)
                report["file"] = deck.FullName or deck.Name
                return report
    except pythoncom.com_error as error:
        detail = error.excepinfo[2] if error.excepinfo else error.strerror
        raise ValueError(f"{application} could not be inspected. {detail}") from error
    finally:
        pythoncom.CoUninitialize()
