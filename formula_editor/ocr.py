"""Local offline formula image & handwriting OCR (RapidLaTeXOCR ONNX + optional Vision API)."""
import base64
import io
import json
import os
import re
import sys
import threading
import time
import urllib.request
import warnings
from pathlib import Path

from PIL import Image, ImageOps

from .catalog import latex_previews
from .equations import to_office_math

_LOCK = threading.Lock()
_ENGINE = None
_MATH_INPUT_CLSID = "{C561816C-14D8-4090-830C-98D994B21C7B}"


def windows_ink_available():
    """Return True if Microsoft's native MathInputControl (micaut.dll) is registered."""
    if sys.platform != "win32":
        return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, rf"CLSID\{_MATH_INPUT_CLSID}\InprocServer32"):
            return True
    except OSError:
        return False


def ocr_status():
    """Report availability of the local ONNX LaTeX OCR engine, Windows Ink, and optional Vision API."""
    local_ok = False
    local_error = None
    try:
        import rapid_latex_ocr  # noqa: F401
        import onnxruntime  # noqa: F401
        local_ok = True
    except Exception as error:
        local_error = str(error)
    vision_configured = bool(os.environ.get("FORMULA_OCR_API_URL") and os.environ.get("FORMULA_OCR_API_KEY"))
    return {
        "localAvailable": local_ok,
        "localEngine": "rapid-latex-ocr",
        "localError": local_error,
        "windowsInkAvailable": windows_ink_available(),
        "visionConfigured": vision_configured,
    }


def _get_local_engine():
    global _ENGINE
    with _LOCK:
        if _ENGINE is None:
            try:
                from rapid_latex_ocr import LaTeXOCR
            except ImportError as error:
                raise ValueError(
                    "本机未安装 rapid-latex-ocr / onnxruntime，无法使用离线图片识别。"
                ) from error
            _ENGINE = LaTeXOCR()
        return _ENGINE


def preprocess_formula_image(image_bytes, *, is_handwriting=False):
    """Normalize screenshots or canvas ink into a clean, tightly-cropped black-on-white PNG."""
    if not image_bytes:
        raise ValueError("图片数据为空。")
    try:
        img = Image.open(io.BytesIO(image_bytes))
        img.load()
    except Exception as error:
        raise ValueError("无法解析图片文件，请提供 PNG / JPG / WebP / BMP 格式。") from error

    # Composite transparency onto white background (essential for HTML5 Canvas & transparent PNGs).
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        rgba = img.convert("RGBA")
        bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[3])
        rgb = bg.convert("RGB")
    else:
        rgb = img.convert("RGB")

    gray = ImageOps.grayscale(rgb)
    # Detect dark-mode screenshots (light formula on dark background) and invert.
    hist = gray.histogram()
    total = sum(hist) or 1
    mean_luma = sum(i * c for i, c in enumerate(hist)) / total
    if mean_luma < 110:
        gray = ImageOps.invert(gray)
        rgb = ImageOps.invert(rgb)

    # Locate ink bounding box (pixels noticeably darker than background).
    threshold = 235 if is_handwriting else 242
    mask = gray.point(lambda p: 255 if p < threshold else 0)
    bbox = mask.getbbox()
    if bbox is None:
        raise ValueError("画布或图片中未检测到公式内容，请重新绘制或选择清晰图片。")

    x0, y0, x1, y1 = bbox
    cropped = rgb.crop((x0, y0, x1, y1))
    w, h = cropped.size

    # Normalize extreme resolutions so ViT resizer works cleanly on both tiny crops and 4K captures.
    target_min_h = 48 if not is_handwriting else 64
    target_max_h = 220 if is_handwriting else 360
    if h < target_min_h:
        scale = target_min_h / h
        cropped = cropped.resize((max(1, round(w * scale)), max(1, round(h * scale))), Image.Resampling.LANCZOS)
    elif h > target_max_h:
        scale = target_max_h / h
        cropped = cropped.resize((max(1, round(w * scale)), max(1, round(h * scale))), Image.Resampling.LANCZOS)

    if is_handwriting:
        cropped = ImageOps.autocontrast(cropped, cutoff=1)

    pad = max(14, round(cropped.height * 0.16))
    padded = ImageOps.expand(cropped, border=pad, fill=(255, 255, 255))
    buf = io.BytesIO()
    padded.save(buf, format="PNG")
    return buf.getvalue()


def clean_ocr_latex(raw):
    """Strip display wrappers and tidy minor OCR LaTeX quirks."""
    text = (raw or "").strip()
    # Strip markdown code fences if returned by a vision model
    if text.startswith("```"):
        lines = [line for line in text.splitlines() if not line.strip().startswith("```")]
        text = "\n".join(lines).strip()
    for left, right in (("$$", "$$"), (r"\[", r"\]"), (r"\(", r"\)"), ("$", "$")):
        if text.startswith(left) and text.endswith(right) and len(text) > len(left) + len(right):
            text = text[len(left):-len(right)].strip()
            break
    text = re.sub(r"\\(?:displaystyle|textstyle)\b\s*", "", text)
    text = re.sub(r"[ \t]{2,}", " ", text).strip()
    return text


def _recognize_vision_api(png_bytes, *, api_url=None, api_key=None, model=None):
    url = (api_url or os.environ.get("FORMULA_OCR_API_URL") or "").strip()
    key = (api_key or os.environ.get("FORMULA_OCR_API_KEY") or "").strip()
    mdl = (model or os.environ.get("FORMULA_OCR_MODEL") or "gpt-4o-mini").strip()
    if not url or not key:
        raise ValueError("未配置视觉模型 API（需设置 FORMULA_OCR_API_URL 与 FORMULA_OCR_API_KEY）。")
    b64 = base64.b64encode(png_bytes).decode("ascii")
    payload = {
        "model": mdl,
        "temperature": 0,
        "messages": [
            {
                "role": "user",
                "content": [
                    {
                        "type": "text",
                        "text": (
                            "Transcribe the mathematical or chemical formula in this image into clean LaTeX. "
                            "Output ONLY the raw LaTeX expression without $ delimiters, explanations, or markdown."
                        ),
                    },
                    {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{b64}"}},
                ],
            }
        ],
    }
    req = urllib.request.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json", "Authorization": f"Bearer {key}"},
        method="POST",
    )
    t0 = time.perf_counter()
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    elapsed = time.perf_counter() - t0
    content = data["choices"][0]["message"]["content"]
    return clean_ocr_latex(content), elapsed


def recognize_image(image_bytes, *, is_handwriting=False, engine="local",
                    api_url=None, api_key=None, model=None):
    """Recognize a formula from raw image bytes into LaTeX."""
    png_bytes = preprocess_formula_image(image_bytes, is_handwriting=is_handwriting)
    chosen = (engine or "local").strip().lower()
    if chosen == "vision":
        latex, elapsed = _recognize_vision_api(png_bytes, api_url=api_url, api_key=api_key, model=model)
        used = "vision"
    elif chosen in ("local", "auto"):
        ocr = _get_local_engine()
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", DeprecationWarning)
            raw, elapsed = ocr(png_bytes)
        latex = clean_ocr_latex(raw)
        used = "rapid-latex-ocr"
    else:
        raise ValueError(f"不支持的识别引擎：{engine}")

    valid_omml = False
    if latex:
        try:
            to_office_math(latex, "latex")
            valid_omml = True
        except ValueError:
            valid_omml = False
    return {
        "latex": latex,
        "engine": used,
        "elapsed": round(float(elapsed), 3),
        "validOmml": valid_omml,
    }


def recognize_file(path, *, is_handwriting=False, engine="local"):
    file_path = Path(path)
    if not file_path.is_file():
        raise FileNotFoundError(f"找不到图片文件：{file_path}")
    return recognize_image(file_path.read_bytes(), is_handwriting=is_handwriting, engine=engine)


def read_clipboard_image():
    """Read an image from the system clipboard as PNG bytes (Windows/macOS)."""
    from PIL import ImageGrab

    item = ImageGrab.grabclipboard()
    if isinstance(item, Image.Image):
        buf = io.BytesIO()
        item.save(buf, format="PNG")
        return buf.getvalue()
    if isinstance(item, list) and item:
        candidate = Path(item[0])
        if candidate.is_file():
            return candidate.read_bytes()
    raise ValueError("剪贴板中没有图片，请先截图或复制公式图片。")


def mathml_to_latex(mathml):
    """Convert Presentation MathML (e.g. from Windows MathInputControl) into LaTeX via OMML + Pandoc."""
    raw = (mathml or "").strip()
    if not raw:
        raise ValueError("未收到有效的 MathML 公式内容。")
    # Strip optional XML prolog or MathML wrapper namespace quirks
    raw = re.sub(r"^\s*<\?xml[^>]*\?>", "", raw).strip()
    if "<math" in raw and "xmlns=" not in raw.split(">", 1)[0]:
        raw = raw.replace("<math", '<math xmlns="http://www.w3.org/1998/Math/MathML"', 1)
    omml = to_office_math(raw, "mathml")
    latex = latex_previews([omml])[0]
    if not latex:
        raise ValueError("已识别 MathML，但无法转换为 LaTeX，请重试或简化笔迹。")
    return clean_ocr_latex(latex)


def open_windows_math_input(timeout=180):
    """Open Windows native MathInputControl handwriting panel and return recognized LaTeX & MathML."""
    if not windows_ink_available():
        raise ValueError("当前系统未安装 Windows 原生数学输入控件（micaut.dll）。")
    result_box = {"done": False, "cancelled": False, "mathml": None, "error": None}

    def _sta_worker():
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        mic = None
        try:
            class _Events:
                def OnInsert(self, reco_result):
                    result_box["mathml"] = str(reco_result or "")
                    result_box["done"] = True
                    try:
                        mic.Hide()
                    except Exception:
                        pass

                def OnClose(self):
                    result_box["cancelled"] = True
                    result_box["done"] = True

            mic = win32com.client.DispatchWithEvents(_MATH_INPUT_CLSID, _Events)
            try:
                mic.SetCaptionText("手写数学输入 · Formula Editor")
                mic.EnableExtendedButtons(True)
                mic.EnableAutoGrow(True)
            except Exception:
                pass
            mic.Show()
            deadline = time.monotonic() + max(5, float(timeout))
            while not result_box["done"] and time.monotonic() < deadline:
                pythoncom.PumpWaitingMessages()
                try:
                    if not mic.IsVisible() and not result_box["done"]:
                        result_box["cancelled"] = True
                        result_box["done"] = True
                        break
                except Exception:
                    pass
                time.sleep(0.05)
            if not result_box["done"]:
                result_box["cancelled"] = True
                try:
                    mic.Hide()
                except Exception:
                    pass
        except Exception as exc:
            result_box["error"] = str(exc)
        finally:
            mic = None
            pythoncom.CoUninitialize()

    t0 = time.perf_counter()
    worker = threading.Thread(target=_sta_worker, daemon=True)
    worker.start()
    worker.join(timeout=max(10, float(timeout) + 5))
    elapsed = round(time.perf_counter() - t0, 3)

    if result_box["error"]:
        raise ValueError(f"无法打开 Windows 手写数学面板：{result_box['error']}")
    if result_box["cancelled"] or not result_box["mathml"]:
        return {"cancelled": True, "latex": "", "mathml": "", "engine": "windows-ink", "elapsed": elapsed, "validOmml": False}
    latex = mathml_to_latex(result_box["mathml"])
    return {
        "cancelled": False,
        "latex": latex,
        "mathml": result_box["mathml"],
        "engine": "windows-ink",
        "elapsed": elapsed,
        "validOmml": True,
    }
