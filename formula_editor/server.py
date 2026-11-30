import base64
import math
import sqlite3
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Timer
from urllib.parse import urlsplit
import webbrowser
from zipfile import BadZipFile, ZipFile

from flask import Flask, abort, jsonify, request, send_file
from werkzeug.serving import make_server

from . import __version__
from .styles import delete_template, installed_fonts, read_style, style_database, templates


def _xml_error_types():
    from lxml.etree import LxmlError
    return (ValueError, OSError, KeyError, BadZipFile, LxmlError)


def number(key, converter):
    value = request.form.get(key)
    if not value:
        return None
    result = converter(value)
    if not math.isfinite(result) or result < 0:
        raise ValueError(f"Invalid {key}.")
    return result


def create_app():
    assets = Path(__file__).parent / "static"
    app = Flask(__name__, static_folder=str(assets), static_url_path="")
    app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024
    app.config["STYLE_DATABASE"] = style_database()

    @app.before_request
    def local_only():
        host = urlsplit(request.host_url)
        if host.hostname not in ("127.0.0.1", "localhost"):
            abort(403)
        if request.method in ("POST", "DELETE", "PUT"):
            if request.headers.get("X-Formula-Editor") != "1":
                abort(403)
            if (origin := request.headers.get("Origin")) and origin != request.host_url.rstrip("/"):
                abort(403)

    @app.after_request
    def cache_static_assets(response):
        path = request.path
        if path.startswith(("/assets/", "/fonts/", "/sounds/")):
            response.headers["Cache-Control"] = "public, max-age=31536000, immutable"
        return response

    @app.get("/")
    def index():
        return app.send_static_file("index.html")

    @app.route("/api/styles", methods=["GET", "POST"])
    def styles():
        database = app.config["STYLE_DATABASE"]
        try:
            if request.method == "GET":
                return jsonify(fonts=installed_fonts(), templates=templates(database))
            saved = templates(database, request.form.get("name", ""), read_style(request.form))
            return jsonify(template=saved), 201
        except sqlite3.IntegrityError:
            return jsonify(error="已有同名模板，请使用其他名称。"), 409
        except ValueError as error:
            return jsonify(error=str(error)), 400
        except (OSError, sqlite3.Error):
            return jsonify(error="无法读写本机的公式样式模板。"), 500

    @app.delete("/api/styles/<name>")
    def remove_style(name):
        database = app.config["STYLE_DATABASE"]
        try:
            deleted = delete_template(database, name)
            return jsonify(ok=True, deleted=deleted)
        except KeyError:
            return jsonify(error="未找到指定名称的模板。"), 404
        except ValueError as error:
            return jsonify(error=str(error)), 400
        except (OSError, sqlite3.Error):
            return jsonify(error="无法删除模板。"), 500

    @app.get("/api/ocr/status")
    def get_ocr_status():
        from .ocr import ocr_status
        return jsonify(ok=True, **ocr_status())

    @app.post("/api/mathml")
    def convert_to_mathml():
        from .equations import to_mathml
        try:
            latex = (request.form.get("latex") or "").strip()
            return jsonify(ok=True, mathml=to_mathml(latex, "latex"))
        except ValueError as error:
            return jsonify(ok=False, error=str(error)), 400

    @app.post("/api/ocr/ink")
    def ocr_windows_ink():
        from .ocr import open_windows_math_input
        try:
            return jsonify(ok=True, **open_windows_math_input())
        except (ValueError, OSError) as error:
            return jsonify(ok=False, error=str(error)), 400
        except Exception as error:
            return jsonify(ok=False, error=f"手写识别失败：{error}"), 500

    @app.get("/api/update/info")
    def update_info():
        from .updater import get_update_repo
        return jsonify(ok=True, version=__version__, repo=get_update_repo())

    @app.get("/api/update/check")
    def update_check():
        from .updater import check_update
        try:
            repo = request.args.get("repo") or None
            return jsonify(ok=True, **check_update(repo))
        except ValueError as error:
            return jsonify(ok=False, error=str(error)), 400

    @app.post("/api/update/config")
    def update_config():
        from .updater import save_update_repo
        try:
            repo = save_update_repo(request.form.get("repo", ""))
            return jsonify(ok=True, repo=repo)
        except ValueError as error:
            return jsonify(ok=False, error=str(error)), 400

    @app.post("/api/update/apply")
    def update_apply():
        from .updater import apply_update
        try:
            repo = request.form.get("repo") or None
            force = request.form.get("force") in ("1", "true")
            result = apply_update(repo, reload_ribbon=True, force=force)
            return jsonify(ok=True, **result)
        except (ValueError, OSError, BadZipFile) as error:
            return jsonify(ok=False, error=str(error)), 400

    @app.post("/api/batch-inspect")
    def batch_inspect_documents():
        from .diagnose import diagnose_file
        try:
            uploads = [f for f in request.files.getlist("files") if f and f.filename]
            if not uploads:
                raise ValueError("请至少选择一个 .docx 或 .pptx 文档。")
            style = read_style(request.form, new_equation=True)
            reports = []
            totals = {"nativeEquations": 0, "errors": 0, "warnings": 0, "autoFixable": 0, "legacyOleEquations": 0}
            with TemporaryDirectory() as folder:
                for idx, upload in enumerate(uploads):
                    suffix = Path(upload.filename).suffix.lower()
                    if suffix not in (".docx", ".pptx"):
                        reports.append({"file": upload.filename, "ok": False, "error": "仅支持 .docx 或 .pptx 格式。"})
                        continue
                    src = Path(folder) / f"in_{idx}{suffix}"
                    upload.save(src)
                    try:
                        rep = diagnose_file(src, target_font=style["font"], target_size=style["fontSize"],
                                            scope="upload:" + Path(upload.filename).name)
                        rep["file"] = upload.filename
                        s = rep["summary"]
                        for k in totals:
                            totals[k] += s.get(k, 0)
                        reports.append({"ok": True, **rep})
                    except Exception as err:
                        reports.append({"file": upload.filename, "ok": False, "error": str(err)})
            return jsonify(ok=True, fileCount=len(uploads), totals=totals, files=reports)
        except (ValueError, OSError) as error:
            return jsonify(ok=False, error=str(error)), 400

    @app.post("/api/batch-repair")
    def batch_repair_documents():
        from .diagnose import repair_file
        try:
            uploads = [f for f in request.files.getlist("files") if f and f.filename]
            if not uploads:
                raise ValueError("请至少选择一个 .docx 或 .pptx 文档。")
            style = read_style(request.form, new_equation=True)
            refresh = request.form.get("refreshNumbers", "1") not in ("0", "false")
            archive_buf = BytesIO()
            with TemporaryDirectory() as folder, ZipFile(archive_buf, "w") as out_zip:
                used_names = set()
                for idx, upload in enumerate(uploads):
                    suffix = Path(upload.filename).suffix.lower()
                    if suffix not in (".docx", ".pptx"):
                        continue
                    src = Path(folder) / f"in_{idx}{suffix}"
                    dst = Path(folder) / f"out_{idx}{suffix}"
                    upload.save(src)
                    repair_file(src, dst, font=style["font"], font_size=style["fontSize"], refresh_numbers=refresh)
                    base = Path(upload.filename).stem + ".formatted" + suffix
                    arc_name = base if base not in used_names else f"{Path(upload.filename).stem}_{idx + 1}.formatted{suffix}"
                    used_names.add(arc_name)
                    out_zip.writestr(arc_name, dst.read_bytes())
            archive_buf.seek(0)
            return send_file(archive_buf, as_attachment=True, download_name="formula-editor-repaired.zip",
                             mimetype="application/zip")
        except _xml_error_types() as error:
            return jsonify(ok=False, error=str(error)), 400

    @app.post("/api/ocr")
    def ocr_endpoint():
        from .ocr import recognize_image
        try:
            raw_bytes = None
            upload = request.files.get("image")
            if upload:
                raw_bytes = upload.read()
            else:
                data_url = (request.form.get("imageData") or "").strip()
                if data_url:
                    if "," in data_url and data_url.startswith("data:"):
                        data_url = data_url.split(",", 1)[1]
                    raw_bytes = base64.b64decode(data_url)
            if not raw_bytes:
                raise ValueError("请上传公式图片、粘贴截图或在手写画板上绘制公式。")
            is_hw = request.form.get("handwriting") in ("1", "true", "yes")
            engine = request.form.get("engine") or "local"
            api_url = request.form.get("apiUrl") or None
            api_key = request.form.get("apiKey") or None
            model = request.form.get("model") or None
            result = recognize_image(
                raw_bytes, is_handwriting=is_hw, engine=engine,
                api_url=api_url, api_key=api_key, model=model,
            )
            return jsonify(ok=True, **result)
        except (ValueError, OSError) as error:
            return jsonify(ok=False, error=str(error)), 400
        except Exception as error:
            return jsonify(ok=False, error=f"识别失败：{error}"), 500

    @app.post("/api/chem/preview")
    def chem_preview():
        from .chemistry import chem_to_latex, expand_chemistry
        from .equations import to_office_math
        try:
            raw = (request.form.get("chem") or "").strip()
            if not raw:
                return jsonify(ok=True, latex="", expanded="")
            if r"\ce{" in raw or r"\pu{" in raw:
                expanded = expand_chemistry(raw)
                latex = raw
            else:
                expanded = chem_to_latex(raw)
                latex = r"\ce{" + raw + "}"
            # Validate conversion to Office Math
            to_office_math(expanded, "latex")
            return jsonify(ok=True, latex=latex, expanded=expanded)
        except ValueError as error:
            return jsonify(ok=False, error=str(error)), 400

    @app.post("/api/inspect")
    def inspect_document():
        from .diagnose import diagnose_file
        try:
            upload = request.files.get("file")
            if not upload or not upload.filename:
                raise ValueError("请选择一个 .docx 或 .pptx 文档。")
            suffix = Path(upload.filename).suffix.lower()
            if suffix not in (".docx", ".pptx"):
                raise ValueError("仅支持排查 .docx 或 .pptx 文档。")
            style = read_style(request.form, new_equation=True)
            with TemporaryDirectory() as folder:
                src = Path(folder) / ("input" + suffix)
                upload.save(src)
                report = diagnose_file(src, target_font=style["font"], target_size=style["fontSize"],
                                       scope="upload:" + Path(upload.filename).name)
                report["file"] = upload.filename
                return jsonify(ok=True, **report)
        except _xml_error_types() as error:
            return jsonify(ok=False, error=str(error)), 400

    @app.post("/api/repair")
    def repair_document():
        from .diagnose import repair_file
        try:
            upload = request.files.get("file")
            if not upload or not upload.filename:
                raise ValueError("请选择一个 .docx 或 .pptx 文档。")
            suffix = Path(upload.filename).suffix.lower()
            if suffix not in (".docx", ".pptx"):
                raise ValueError("仅支持批量修复 .docx 或 .pptx 文档。")
            style = read_style(request.form, new_equation=True)
            refresh = request.form.get("refreshNumbers", "1") not in ("0", "false")
            with TemporaryDirectory() as folder:
                src = Path(folder) / ("input" + suffix)
                out = Path(folder) / ("repaired" + suffix)
                upload.save(src)
                repair_file(src, out, font=style["font"], font_size=style["fontSize"], refresh_numbers=refresh)
                download_name = Path(upload.filename).stem + ".formatted" + suffix
                return send_file(BytesIO(out.read_bytes()), as_attachment=True, download_name=download_name)
        except _xml_error_types() as error:
            return jsonify(ok=False, error=str(error)), 400

    @app.post("/api/file-edit")
    def file_edit_endpoint():
        from .equations import to_office_math
        from .file_edit import edit_file
        try:
            upload = request.files.get("file")
            if not upload or not upload.filename:
                raise ValueError("请选择要修改的 .docx 或 .pptx 文档。")
            suffix = Path(upload.filename).suffix.lower()
            if suffix not in (".docx", ".pptx"):
                raise ValueError("仅支持编辑 .docx 或 .pptx 文档。")
            eq_id = (request.form.get("id") or "").strip()
            latex = request.form.get("latex", "")
            if not eq_id:
                raise ValueError("缺少公式 ID。")
            equation = to_office_math(latex, "latex")
            with TemporaryDirectory() as folder:
                src = Path(folder) / ("input" + suffix)
                out = Path(folder) / ("edited" + suffix)
                upload.save(src)
                edit_file(src, out, eq_id, equation, scope="upload:" + Path(upload.filename).name)
                download_name = Path(upload.filename).stem + ".edited" + suffix
                return send_file(BytesIO(out.read_bytes()), as_attachment=True, download_name=download_name)
        except _xml_error_types() as error:
            return jsonify(ok=False, error=str(error)), 400

    @app.post("/api/insert")
    @app.post("/api/active")
    def insert():
        from .active import insert_active
        from .equations import to_office_math
        from .office import insert_equation
        try:
            host = request.form.get("host")
            if host not in ("word", "powerpoint"):
                raise ValueError("Choose Word or PowerPoint.")
            style = read_style(request.form, new_equation=True)
            equation = to_office_math(request.form.get("latex", ""), "latex")
            if request.path == "/api/active":
                insert_active(host, equation, font=style["font"], font_size=style["fontSize"])
                return jsonify(ok=True)
            suffix = ".docx" if host == "word" else ".pptx"
            layout = request.form.get("layout") or None
            numbered = request.form.get("numbered") in ("1", "true", "yes")
            chapter = request.form.get("chapter") or None
            chapter_sep = request.form.get("chapterSep") or "."
            label = request.form.get("label") or None
            with TemporaryDirectory() as folder:
                source = None
                upload = request.files.get("file")
                if upload:
                    if Path(upload.filename).suffix.lower() != suffix:
                        raise ValueError(f"Choose a {suffix} file.")
                    source = Path(folder) / ("input" + suffix)
                    upload.save(source)
                output = Path(folder) / ("formula" + suffix)
                insert_equation(
                    source, output, equation, paragraph=number("paragraph", int),
                    slide=number("slide", int), x=number("x", float), y=number("y", float),
                    layout=layout, numbered=numbered,
                    font=style["font"], font_size=style["fontSize"],
                    chapter=chapter, chapter_sep=chapter_sep, label=label,
                )
                download_name = Path(upload.filename).stem + ".formula" + suffix if upload else output.name
                return send_file(BytesIO(output.read_bytes()), as_attachment=True, download_name=download_name)
        except _xml_error_types() as error:
            return jsonify(ok=False, error=str(error)), 400

    @app.errorhandler(413)
    def too_large(error):
        return jsonify(ok=False, error="The file exceeds the 100 MiB upload limit."), 413

    return app


def serve(port, launch):
    app = create_app()
    if not (Path(app.static_folder) / "index.html").exists():
        raise ValueError("Build the editor first: from web run pnpm install and pnpm build.")
    server = make_server("127.0.0.1", port, app, threaded=True)
    url = f"http://127.0.0.1:{server.server_port}"
    print(url, flush=True)
    if launch:
        Timer(0.3, webbrowser.open, args=(url,)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
