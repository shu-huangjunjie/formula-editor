"""Tests for image & handwriting formula OCR preprocessing and local ONNX inference."""
import io
import unittest

from PIL import Image, ImageDraw, ImageFont

from formula_editor.ocr import (clean_ocr_latex, ocr_status, preprocess_formula_image,
                                recognize_image)


def _render_sample_png(text, *, bg="white", fg="black", transparent=False):
    mode = "RGBA" if transparent else "RGB"
    fill_bg = (255, 255, 255, 0) if transparent else bg
    img = Image.new(mode, (420, 140), fill_bg)
    draw = ImageDraw.Draw(img)
    try:
        font = ImageFont.truetype("C:/Windows/Fonts/timesi.ttf", 48)
    except OSError:
        font = ImageFont.load_default()
    draw.text((60, 40), text, fill=fg, font=font)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


class FormulaOcrTests(unittest.TestCase):
    def test_clean_ocr_latex_strips_wrappers(self):
        self.assertEqual(clean_ocr_latex(r"$$ \displaystyle x^2 + y^2 = 1 $$"), "x^2 + y^2 = 1")
        self.assertEqual(clean_ocr_latex("```latex\n\\frac{a}{b}\n```"), r"\frac{a}{b}")
        self.assertEqual(clean_ocr_latex(r"\(a + b\)"), "a + b")

    def test_preprocess_crops_transparent_and_dark_images_and_rejects_blank(self):
        blank = Image.new("RGBA", (200, 100), (255, 255, 255, 0))
        buf = io.BytesIO()
        blank.save(buf, format="PNG")
        with self.assertRaises(ValueError):
            preprocess_formula_image(buf.getvalue(), is_handwriting=True)

        # Transparent canvas PNG (like HTML5 canvas) should composite to white and crop tightly
        trans = _render_sample_png("a + b = c", fg=(0, 0, 0, 255), transparent=True)
        out = preprocess_formula_image(trans, is_handwriting=True)
        result = Image.open(io.BytesIO(out))
        self.assertEqual(result.mode, "RGB")
        self.assertEqual(result.getpixel((0, 0)), (255, 255, 255))
        self.assertLess(result.width, 420)

        # Dark-mode screenshot (white text on black bg) should invert to white background
        dark = _render_sample_png("x + y = z", bg="black", fg="white")
        out_dark = preprocess_formula_image(dark)
        res_dark = Image.open(io.BytesIO(out_dark))
        self.assertEqual(res_dark.getpixel((0, 0)), (255, 255, 255))

    def test_local_onnx_recognition_runs_end_to_end(self):
        status = ocr_status()
        self.assertTrue(status["localAvailable"], status)
        png = _render_sample_png("a + b = c")
        res = recognize_image(png)
        self.assertEqual(res["engine"], "rapid-latex-ocr")
        self.assertTrue(res["latex"])
        self.assertIn("=", res["latex"])
        self.assertGreaterEqual(res["elapsed"], 0)


if __name__ == "__main__":
    unittest.main()
