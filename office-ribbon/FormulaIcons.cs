using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Windows.Forms;

namespace FormulaEditor {
    // High-DPI Microsoft Fluent-style icons for the Office Ribbon (4x supersampled 256x256 -> 64x64).
    internal sealed class FormulaIcons : AxHost {
        private FormulaIcons() : base("") {}

        internal static object Create(string id) {
            int size = id == "FormulaEditorChapterBreak" ? 32 : 64;
            using (var image = RenderBitmap(id, size)) {
                return GetIPictureDispFromPicture(image);
            }
        }

        internal static Bitmap RenderBitmap(string id, int outputSize) {
            const int S = 256;
            using (var hi = new Bitmap(S, S, PixelFormat.Format32bppArgb)) {
                using (var g = Graphics.FromImage(hi)) {
                    g.SmoothingMode = SmoothingMode.HighQuality;
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    g.CompositingQuality = CompositingQuality.HighQuality;
                    g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                    g.Clear(Color.Transparent);

                    if (id == "FormulaEditorPptInsert") {
                        DrawBrandSigmaTile(g);
                    } else if (id == "FormulaEditorChapterBreak") {
                        DrawChapterBreakSmall(g);
                    } else {
                        DrawDocumentCard(g);
                        if (id == "FormulaEditorInsert") {
                            DrawInlineFormula(g);
                        } else if (id == "FormulaEditorDisplay") {
                            DrawDisplayFormula(g);
                        } else if (id == "FormulaEditorNumbered") {
                            DrawNumberedFormula(g);
                        } else if (id == "FormulaEditorChapter") {
                            DrawChapterFormula(g);
                        } else {
                            DrawDisplayFormula(g);
                        }
                    }
                }

                if (outputSize == S) {
                    return (Bitmap)hi.Clone();
                }
                var dst = new Bitmap(outputSize, outputSize, PixelFormat.Format32bppArgb);
                using (var g = Graphics.FromImage(dst)) {
                    g.SmoothingMode = SmoothingMode.HighQuality;
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    g.CompositingQuality = CompositingQuality.HighQuality;
                    g.Clear(Color.Transparent);
                    g.DrawImage(hi, new Rectangle(0, 0, outputSize, outputSize), new Rectangle(0, 0, S, S), GraphicsUnit.Pixel);
                }
                return dst;
            }
        }

        private static GraphicsPath RoundedRect(RectangleF rect, float radius) {
            float d = radius * 2f;
            var path = new GraphicsPath();
            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        private static void FillRoundedRect(Graphics g, Brush brush, RectangleF rect, float radius) {
            using (var path = RoundedRect(rect, radius)) {
                g.FillPath(brush, path);
            }
        }

        private static void DrawRoundedRect(Graphics g, Pen pen, RectangleF rect, float radius) {
            using (var path = RoundedRect(rect, radius)) {
                g.DrawPath(pen, path);
            }
        }

        private static void DrawTextLine(Graphics g, float x, float y, float w, float h, Color color) {
            using (var brush = new SolidBrush(color)) {
                FillRoundedRect(g, brush, new RectangleF(x, y, w, h), h / 2f);
            }
        }

        private static void DrawCenteredGlyph(Graphics g, string text, Font font, Color color, RectangleF box, float xOffset, float yOffset) {
            using (var brush = new SolidBrush(color))
            using (var fmt = new StringFormat(StringFormatFlags.NoClip)) {
                fmt.Alignment = StringAlignment.Center;
                fmt.LineAlignment = StringAlignment.Center;
                var adjusted = new RectangleF(box.X + xOffset, box.Y + yOffset, box.Width, box.Height);
                g.DrawString(text, font, brush, adjusted, fmt);
            }
        }

        private static void DrawDocumentCard(Graphics g) {
            // Subtle bottom shadow matching Office 365 Fluent depth
            var shadowRect = new RectangleF(16, 22, 224, 222);
            using (var shadow = new SolidBrush(Color.FromArgb(24, 15, 23, 42))) {
                FillRoundedRect(g, shadow, shadowRect, 34);
            }
            // Crisp white-to-ice-blue Fluent document card
            var cardRect = new RectangleF(14, 14, 228, 224);
            using (var bg = new LinearGradientBrush(cardRect, Color.FromArgb(255, 255, 255), Color.FromArgb(244, 248, 254), 90f)) {
                FillRoundedRect(g, bg, cardRect, 32);
            }
            using (var border = new Pen(Color.FromArgb(100, 116, 139), 6.5f)) {
                DrawRoundedRect(g, border, cardRect, 32);
            }
        }

        private static void DrawBrandSigmaTile(Graphics g) {
            var shadowRect = new RectangleF(18, 22, 220, 220);
            using (var shadow = new SolidBrush(Color.FromArgb(34, 15, 23, 42))) {
                FillRoundedRect(g, shadow, shadowRect, 46);
            }
            var tile = new RectangleF(16, 14, 224, 224);
            using (var bg = new LinearGradientBrush(tile, Color.FromArgb(30, 64, 175), Color.FromArgb(19, 32, 51), 135f)) {
                FillRoundedRect(g, bg, tile, 46);
            }
            using (var accent = new SolidBrush(Color.FromArgb(59, 130, 246))) {
                FillRoundedRect(g, accent, new RectangleF(56, 202, 144, 14), 7);
            }
            using (var font = new Font("Cambria", 136f, FontStyle.Bold, GraphicsUnit.Pixel)) {
                DrawCenteredGlyph(g, "\u2211", font, Color.White, new RectangleF(16, 14, 224, 192), 0f, 2f);
            }
        }

        private static void DrawInlineFormula(Graphics g) {
            Color lineColor = Color.FromArgb(148, 163, 184);
            // Top & bottom prose lines
            DrawTextLine(g, 42, 48, 172, 15, lineColor);
            DrawTextLine(g, 42, 190, 134, 15, lineColor);

            // Middle prose bars on both sides of the inline math pill
            DrawTextLine(g, 42, 119, 34, 15, lineColor);
            DrawTextLine(g, 180, 119, 34, 15, lineColor);

            // Sleek vibrant blue inline pill with italic math "x"
            var pill = new RectangleF(84, 88, 88, 78);
            using (var fill = new LinearGradientBrush(pill, Color.FromArgb(59, 130, 246), Color.FromArgb(29, 78, 216), 90f)) {
                FillRoundedRect(g, fill, pill, 20);
            }
            using (var font = new Font("Times New Roman", 66f, FontStyle.Bold | FontStyle.Italic, GraphicsUnit.Pixel)) {
                DrawCenteredGlyph(g, "x", font, Color.White, pill, -2f, -3f);
            }
        }

        private static void DrawDisplayFormula(Graphics g) {
            Color lineColor = Color.FromArgb(148, 163, 184);
            DrawTextLine(g, 42, 42, 172, 14, lineColor);
            DrawTextLine(g, 42, 196, 134, 14, lineColor);

            // Centered wide display equation highlight band
            var band = new RectangleF(32, 74, 192, 104);
            using (var fill = new LinearGradientBrush(band, Color.FromArgb(239, 246, 255), Color.FromArgb(219, 234, 254), 90f)) {
                FillRoundedRect(g, fill, band, 22);
            }
            using (var border = new Pen(Color.FromArgb(59, 130, 246), 6.5f)) {
                DrawRoundedRect(g, border, band, 22);
            }
            using (var font = new Font("Cambria", 82f, FontStyle.Bold, GraphicsUnit.Pixel)) {
                DrawCenteredGlyph(g, "\u2211", font, Color.FromArgb(29, 78, 216), band, 0f, 3f);
            }
        }

        private static void DrawNumberedFormula(Graphics g) {
            Color lineColor = Color.FromArgb(148, 163, 184);
            DrawTextLine(g, 42, 42, 172, 14, lineColor);
            DrawTextLine(g, 42, 196, 134, 14, lineColor);

            // Soft formula band
            var band = new RectangleF(32, 76, 192, 100);
            using (var fill = new SolidBrush(Color.FromArgb(239, 246, 255))) {
                FillRoundedRect(g, fill, band, 20);
            }
            // Left/center crisp Sigma glyph
            using (var sigmaFont = new Font("Cambria", 78f, FontStyle.Bold, GraphicsUnit.Pixel)) {
                DrawCenteredGlyph(g, "\u2211", sigmaFont, Color.FromArgb(30, 58, 138), new RectangleF(34, 76, 86, 100), 0f, 2f);
            }
            // Right vivid blue pill "(1)" — crisp & legible even at 32px
            var badge = new RectangleF(118, 90, 102, 72);
            using (var fill = new LinearGradientBrush(badge, Color.FromArgb(37, 99, 235), Color.FromArgb(29, 78, 216), 90f)) {
                FillRoundedRect(g, fill, badge, 20);
            }
            using (var numFont = new Font("Segoe UI", 48f, FontStyle.Bold, GraphicsUnit.Pixel)) {
                DrawCenteredGlyph(g, "(1)", numFont, Color.White, badge, 0f, -3f);
            }
        }

        private static void DrawChapterFormula(Graphics g) {
            Color lineColor = Color.FromArgb(148, 163, 184);
            // Top indigo-to-blue chapter heading ribbon inside card
            var chapBar = new RectangleF(32, 34, 192, 30);
            using (var fill = new LinearGradientBrush(chapBar, Color.FromArgb(79, 70, 229), Color.FromArgb(37, 99, 235), 0f)) {
                FillRoundedRect(g, fill, chapBar, 12);
            }
            using (var white = new SolidBrush(Color.FromArgb(235, 255, 255, 255))) {
                FillRoundedRect(g, white, new RectangleF(46, 44, 24, 10), 5);
                FillRoundedRect(g, white, new RectangleF(80, 44, 96, 10), 5);
            }

            DrawTextLine(g, 42, 196, 134, 14, lineColor);

            // Soft indigo formula band
            var band = new RectangleF(32, 80, 192, 98);
            using (var fill = new SolidBrush(Color.FromArgb(238, 242, 255))) {
                FillRoundedRect(g, fill, band, 20);
            }
            // Left crisp Sigma glyph
            using (var sigmaFont = new Font("Cambria", 74f, FontStyle.Bold, GraphicsUnit.Pixel)) {
                DrawCenteredGlyph(g, "\u2211", sigmaFont, Color.FromArgb(49, 46, 129), new RectangleF(32, 80, 74, 98), 0f, 2f);
            }
            // Right vivid indigo pill "1.1" — bold & crystal-clear even at 32px
            var badge = new RectangleF(106, 93, 114, 72);
            using (var fill = new LinearGradientBrush(badge, Color.FromArgb(99, 102, 241), Color.FromArgb(67, 56, 202), 90f)) {
                FillRoundedRect(g, fill, badge, 20);
            }
            using (var numFont = new Font("Segoe UI", 48f, FontStyle.Bold, GraphicsUnit.Pixel)) {
                DrawCenteredGlyph(g, "1.1", numFont, Color.White, badge, 0f, -2f);
            }
        }

        private static void DrawChapterBreakSmall(Graphics g) {
            // Top page half
            var topCard = new RectangleF(24, 16, 208, 86);
            using (var fill = new SolidBrush(Color.White)) {
                FillRoundedRect(g, fill, topCard, 18);
            }
            using (var border = new Pen(Color.FromArgb(100, 116, 139), 12f)) {
                DrawRoundedRect(g, border, topCard, 18);
            }
            DrawTextLine(g, 52, 48, 128, 18, Color.FromArgb(148, 163, 184));

            // Vivid indigo dashed chapter break line across center
            using (var dashBrush = new SolidBrush(Color.FromArgb(79, 70, 229))) {
                FillRoundedRect(g, dashBrush, new RectangleF(16, 120, 48, 18), 9);
                FillRoundedRect(g, dashBrush, new RectangleF(80, 120, 96, 18), 9);
                FillRoundedRect(g, dashBrush, new RectangleF(192, 120, 48, 18), 9);
            }

            // Bottom chapter card with indigo heading strip
            var botCard = new RectangleF(24, 156, 208, 86);
            using (var fill = new SolidBrush(Color.White)) {
                FillRoundedRect(g, fill, botCard, 18);
            }
            using (var border = new Pen(Color.FromArgb(79, 70, 229), 12f)) {
                DrawRoundedRect(g, border, botCard, 18);
            }
            using (var hdr = new SolidBrush(Color.FromArgb(79, 70, 229))) {
                FillRoundedRect(g, hdr, new RectangleF(52, 188, 148, 22), 11);
            }
        }
    }
}
