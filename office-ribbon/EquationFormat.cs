using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using Office = Microsoft.Office.Core;
using Ppt = Microsoft.Office.Interop.PowerPoint;
using Word = Microsoft.Office.Interop.Word;

namespace FormulaEditor {
    internal static class EquationFormat {
        private static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace A14 = "http://schemas.microsoft.com/office/drawing/2010/main";
        private static readonly XNamespace Pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";

        private static bool SameFamily(string left, string right) {
            return string.Equals(left, right, StringComparison.OrdinalIgnoreCase);
        }

        private const string Primary = "Times New Roman";
        private const string Companion = "STIX Two Math";

        private static bool IsSymbolFamily(string face) {
            return SameFamily(face, "Symbol") || SameFamily(face, "MT Extra") || SameFamily(face, Companion);
        }

        private static string PrimaryFamily(string western, string complexScript) {
            return IsSymbolFamily(western) && SameFamily(complexScript, Primary) ? Primary : western;
        }

        internal static XElement WordEquation(XDocument package) {
            var part = package.Root.Elements(Pkg + "part").Single(p => (string)p.Attribute(Pkg + "name") == "/word/document.xml");
            return part.Descendants(W + "body").Single().Descendants(M + "oMath").Single();
        }

        internal static void ReplaceWordMath(Word.Range target, string expectedPackage, string replacement) {
            var current = XDocument.Parse(target.WordOpenXML, LoadOptions.PreserveWhitespace);
            var original = WordEquation(current);
            if (!XNode.DeepEquals(original, WordEquation(XDocument.Parse(expectedPackage, LoadOptions.PreserveWhitespace))))
                throw new InvalidOperationException("The equation changed. Run formula list again.");
            var updated = XElement.Parse(replacement, LoadOptions.PreserveWhitespace);
            if (updated.Name != M + "oMath") throw new InvalidDataException("Expected an Office equation.");
            original.ReplaceWith(updated);
            var donor = target.Application.Documents.Add(Visible: false);
            try {
                donor.Content.InsertXML(current.ToString(SaveOptions.DisableFormatting));
                if (donor.OMaths.Count != 1) throw new InvalidDataException("Word could not load the equation.");
                target.FormattedText = donor.OMaths[1].Range.FormattedText;
            } finally { ((Word._Document)donor).Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
        }

        internal static float? ValidSize(float size) {
            return size >= 1 && size <= 1638 ? (float?)size : null;
        }

        internal static float? GetWordSize(Word.Range range) {
            var size = ValidSize(range.Font.Size);
            if (size.HasValue) return size;
            // A subscript can carry its own explicit size. Use a baseline run for the label.
            var equation = WordEquation(XDocument.Parse(range.WordOpenXML));
            foreach (var run in equation.Descendants(M + "r")) {
                if (run.Ancestors().Any(e => e.Name == M + "sub" || e.Name == M + "sup" ||
                                             e.Name == M + "deg" || e.Name == M + "lim")) continue;
                var points = run.Elements(W + "rPr").Elements(W + "sz").FirstOrDefault();
                int? halfPoints = points == null ? null : (int?)points.Attribute(W + "val");
                if (halfPoints.HasValue) return ValidSize(halfPoints.Value / 2f);
            }
            return ValidSize(range.Characters.First.Font.Size);
        }

        internal static string GetWordFamily(Word.Range nativeMathRange, bool uniformOnly = false) {
            string uniform = nativeMathRange.Font.Name;
            if (!string.IsNullOrEmpty(uniform)) return PrimaryFamily(uniform, nativeMathRange.Font.NameBi);
            var equation = WordEquation(XDocument.Parse(nativeMathRange.WordOpenXML));
            string baseline = null;
            bool hasCompanion = false, allPrimary = true, legacyCompanion = false;
            foreach (var run in equation.Descendants(M + "r")) {
                var fonts = run.Elements(W + "rPr").Elements(W + "rFonts").FirstOrDefault();
                var math = run.Element(M + "rPr");
                bool normal = math != null && math.Element(M + "nor") != null;
                bool marked = normal && math.Element(M + "lit") != null;
                string western = fonts == null ? null : (string)fonts.Attribute(W + "ascii") ?? (string)fonts.Attribute(W + "hAnsi");
                if (marked && western == null && fonts != null) western = (string)fonts.Attribute(W + "eastAsia");
                string name = PrimaryFamily(western, fonts == null ? null : (string)fonts.Attribute(W + "cs"));
                hasCompanion |= IsSymbolFamily(western) && SameFamily(name, Primary);
                allPrimary &= SameFamily(name, Primary);
                if (baseline == null && normal && name != null) {
                    baseline = name;
                    legacyCompanion = marked && SameFamily(name, Companion);
                } else if (legacyCompanion && name != null && !SameFamily(name, Companion)) {
                    if (SameFamily(name, Primary)) baseline = Primary;
                    legacyCompanion = false;
                }
            }
            return uniformOnly ? (hasCompanion && allPrimary ? Primary : null) : baseline;
        }

        internal static string GetPowerPointFamily(Office.TextRange2 nativeMathZone, bool uniformOnly = false) {
            string uniform = nativeMathZone.Font.Name;
            if (!string.IsNullOrEmpty(uniform)) return PrimaryFamily(uniform, nativeMathZone.Font.NameComplexScript);
            string text = nativeMathZone.Text;
            string fallback = null;
            bool hasCompanion = false, allPrimary = true;
            // PowerPoint's indices count UTF-16 code units, including mathematical alphabet characters.
            for (int index = 0; index < text.Length; index++) {
                char character = text[index];
                if (char.IsWhiteSpace(character) || char.IsControl(character) || char.IsLowSurrogate(character)) continue;
                int length = char.IsSurrogatePair(text, index) ? 2 : 1;
                var font = nativeMathZone.get_Characters(index + 1, length).Font;
                string western = font.Name;
                string name = IsSymbolFamily(western) ? PrimaryFamily(western, font.NameComplexScript) : western;
                if (string.IsNullOrEmpty(name)) continue;
                if (!uniformOnly && !SameFamily(name, "Cambria Math")) return name;
                hasCompanion |= IsSymbolFamily(western) && SameFamily(name, Primary);
                allPrimary &= SameFamily(name, Primary);
                fallback = name;
            }
            return uniformOnly ? (hasCompanion && allPrimary ? Primary : null) : fallback;
        }

        internal static XElement RunFormatter(string arguments, XElement request) {
            string root = Ribbon.ProjectRoot;
            var start = new ProcessStartInfo(Path.Combine(root, @".venv\Scripts\python.exe"), arguments) {
                WorkingDirectory = root, UseShellExecute = false, CreateNoWindow = true,
                RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8
            };
            start.EnvironmentVariables["PYTHONUTF8"] = "1";
            using (var process = Process.Start(start)) {
                var output = process.StandardOutput.ReadToEndAsync();
                var errors = process.StandardError.ReadToEndAsync();
                byte[] input = Encoding.UTF8.GetBytes(request.ToString(SaveOptions.DisableFormatting));
                process.StandardInput.BaseStream.Write(input, 0, input.Length);
                process.StandardInput.Close();
                process.WaitForExit();
                if (process.ExitCode != 0) throw new InvalidOperationException("公式排版失败。" + errors.Result.Trim());
                return XElement.Parse(output.Result, LoadOptions.PreserveWhitespace);
            }
        }

        // The file CLI and both hosts use the same OMML rules for ordinary fonts and math alphabets.
        private static XElement FormatFragment(XElement equation, string family, float? size, bool powerPoint = false) {
            var request = new XElement("request", new XAttribute("font", family), equation);
            if (powerPoint) request.SetAttributeValue("host", "powerpoint");
            if (size.HasValue) request.SetAttributeValue("size", size.Value.ToString(CultureInfo.InvariantCulture));
            var formatted = RunFormatter("-m formula_editor.word --format-fragment", request);
            if (formatted.Name != M + "oMath") throw new InvalidDataException("格式化结果缺少原生公式。");
            var families = powerPoint
                ? formatted.Descendants(A + "rPr").Select(p => PrimaryFamily(
                    (string)p.Elements(A + "latin").Attributes("typeface").FirstOrDefault(),
                    (string)p.Elements(A + "cs").Attributes("typeface").FirstOrDefault()))
                : formatted.Descendants(W + "rFonts").Select(f =>
                    PrimaryFamily((string)f.Attribute(W + "ascii"), (string)f.Attribute(W + "cs")));
            if (!families.Any(name => SameFamily(name, family)))
                throw new InvalidOperationException("未能将所选字体写入公式。");
            return formatted;
        }

        internal static void ApplyWord(Word.Range nativeMathRange, string family, float? size) {
            if (string.IsNullOrWhiteSpace(family) && !size.HasValue) return;
            if (nativeMathRange.OMaths.Count != 1) throw new InvalidOperationException("请选择一个 Word 原生公式。");
            Word.Range math = nativeMathRange.OMaths[1].Range;
            if (string.IsNullOrWhiteSpace(family)) {
                if (size.HasValue) math.Font.Size = size.Value;
                return;
            }
            var package = XDocument.Parse(math.WordOpenXML, LoadOptions.PreserveWhitespace);
            var original = WordEquation(package);
            original.ReplaceWith(FormatFragment(original, family, size));
            // Inserting Flat OPC directly at the selection would also insert its paragraph mark.
            var donor = math.Application.Documents.Add(Visible: false);
            try {
                donor.Content.InsertXML(package.ToString(SaveOptions.DisableFormatting));
                if (donor.OMaths.Count != 1) throw new InvalidDataException("Word 无法读取格式化后的公式。");
                math.FormattedText = donor.OMaths[1].Range.FormattedText;
            } finally { ((Word._Document)donor).Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
        }

        private static void FormatSlide(string path, int zoneIndex, string family) {
            using (var file = File.Open(path, FileMode.Open, FileAccess.ReadWrite))
            using (var zip = new ZipArchive(file, ZipArchiveMode.Update))
            using (var stream = zip.GetEntry("ppt/slides/slide1.xml").Open()) {
                var slide = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
                var original = slide.Descendants(M + "oMath").ElementAt(zoneIndex - 1);
                var wrapper = original.Ancestors(A14 + "m").First();
                original.ReplaceWith(FormatFragment(original, family, null, true));
                // PowerPoint otherwise copies the paragraph break along with a standalone math zone.
                var boundary = new XElement(A + "r", new XElement(A + "t", "|"));
                wrapper.AddBeforeSelf(new XElement(boundary));
                wrapper.AddAfterSelf(boundary);
                stream.Position = 0;
                stream.SetLength(0);
                slide.Save(stream, SaveOptions.DisableFormatting);
            }
        }

        private static void CopyPowerPoint(Office.TextRange2 source) {
            for (int attempt = 0; ; attempt++) {
                try {
                    source.Copy();
                    // PowerPoint renders its native clipboard data on demand.
                    System.Windows.Forms.Clipboard.GetData("Art::Text ClipFormat");
                    return;
                } catch (System.Runtime.InteropServices.ExternalException ex) {
                    if (ex.ErrorCode != unchecked((int)0x800401D0) || attempt >= 5) throw;
                    System.Threading.Thread.Sleep(40 << attempt);
                }
            }
        }

        private static int PowerPointZoneIndex(Office.TextRange2 text, int start) {
            int previous = 0;
            for (int index = 1; ; index++) {
                var zone = text.get_MathZones(index, 1);
                if (zone.Start == start) return index;
                if (zone.Start > start || zone.Start <= previous) throw new InvalidOperationException("无法定位选中的 PowerPoint 公式。");
                previous = zone.Start;
            }
        }

        private static bool MatchesPowerPoint(Office.TextRange2 range, string content, string family, float size) {
            return range.Text == content && (string.IsNullOrEmpty(family) || SameFamily(GetPowerPointFamily(range), family)) &&
                (size <= 0 || Math.Abs(range.Font.Size - size) < 0.01f);
        }

        private static bool PasteBoundedMath(Office.TextRange2 destination, Office.TextRange2 source) {
            var donor = ((Ppt.TextFrame2)source.Parent).TextRange;
            int offset = source.Start - donor.Start;
            string donorText = donor.Text;
            if (offset < 1 || offset + source.Length >= donorText.Length ||
                donorText[offset - 1] != '|' || donorText[offset + source.Length] != '|') return false;

            var frame = (Ppt.TextFrame2)destination.Parent;
            string before = frame.TextRange.Text;
            int left = destination.Start - frame.TextRange.Start;
            string prefix = before.Substring(0, left);
            string suffix = before.Substring(left + destination.Length);
            string content = source.Text;
            // Copying a mixture of ordinary text and math makes PowerPoint preserve the
            // native math runs, including a single character in a symbol-encoded font.
            destination.Select();
            CopyPowerPoint(donor.get_Characters(offset, source.Length + 2));
            destination.PasteSpecial(Office.MsoClipboardFormat.msoClipboardFormatNative);
            string pasted = frame.TextRange.Text;
            bool exact = pasted == prefix + "|" + content + "|" + suffix;
            if (exact || (pasted != before && pasted.Length >= prefix.Length + suffix.Length + 2 &&
                pasted.StartsWith(prefix + "|", StringComparison.Ordinal) &&
                pasted.EndsWith("|" + suffix, StringComparison.Ordinal))) {
                frame.TextRange.get_Characters(pasted.Length - suffix.Length, 1).Delete();
                frame.TextRange.get_Characters(left + 1, 1).Delete();
            }
            return exact;
        }

        private static void SetPowerPointSize(Office.TextRange2 zone, float size) {
            var frame = (Ppt.TextFrame2)zone.Parent;
            int index = PowerPointZoneIndex(frame.TextRange, zone.Start);
            zone.Font.Size = size;
            var actual = frame.TextRange.get_MathZones(index, 1);
            if (Math.Abs(actual.Font.Size - size) < 0.01f) return;

            // At the theme's default size PowerPoint removes the run's size, which
            // can expose a different paragraph default. A whole native paragraph
            // carries its default on paste; a math zone copied by itself does not.
            var app = (Ppt.Application)zone.Application;
            var shape = (Ppt.Shape)frame.Parent;
            int paragraph = 1 + frame.TextRange.Text.Take(actual.Start - frame.TextRange.Start).Count(c => c == '\r');
            string path = Path.Combine(Path.GetTempPath(), "FormulaEditor-size-" + Guid.NewGuid().ToString("N") + ".pptx");
            try {
                var scratch = app.Presentations.Add(Office.MsoTriState.msoFalse);
                try {
                    var slide = scratch.Slides.Add(1, Ppt.PpSlideLayout.ppLayoutBlank);
                    shape.Copy();
                    slide.Shapes.Paste();
                    scratch.SaveCopyAs(path, Ppt.PpSaveAsFileType.ppSaveAsOpenXMLPresentation);
                } finally { scratch.Close(); }
                SetDrawingParagraphSize(path, index, size, actual.Font.Size);
                var donor = app.Presentations.Open(path, Office.MsoTriState.msoTrue, Office.MsoTriState.msoFalse, Office.MsoTriState.msoFalse);
                try {
                    var source = donor.Slides[1].Shapes[1].TextFrame2.TextRange;
                    string original = frame.TextRange.Text;
                    if ((source.Text != original && source.Text != original + "\r|") ||
                        Math.Abs(source.get_MathZones(index, 1).Font.Size - size) >= 0.01f)
                        throw new InvalidOperationException("PowerPoint 未能读取段落中的公式字号。");
                    CopyPowerPoint(source.get_Paragraphs(paragraph, 1));
                    var destination = frame.TextRange.get_Paragraphs(paragraph, 1);
                    if (destination.Text == original) destination = frame.TextRange;
                    destination.PasteSpecial(Office.MsoClipboardFormat.msoClipboardFormatNative);
                } finally { donor.Close(); }
                if (Math.Abs(frame.TextRange.get_MathZones(index, 1).Font.Size - size) >= 0.01f)
                    throw new InvalidOperationException("PowerPoint 未能应用所选公式字号。");
            } finally {
                try { File.Delete(path); } catch (IOException) {}
            }
        }

        private static void SetDrawingParagraphSize(string path, int index, float size, float inherited) {
            using (var file = File.Open(path, FileMode.Open, FileAccess.ReadWrite))
            using (var zip = new ZipArchive(file, ZipArchiveMode.Update))
            using (var stream = zip.GetEntry("ppt/slides/slide1.xml").Open()) {
                var slide = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
                var math = slide.Descendants(M + "oMath").ElementAt(index - 1);
                var paragraph = math.Ancestors(A + "p").First();
                var properties = paragraph.Element(A + "pPr");
                if (properties == null) { properties = new XElement(A + "pPr"); paragraph.AddFirst(properties); }
                var defaults = properties.Element(A + "defRPr");
                if (defaults == null) {
                    defaults = new XElement(A + "defRPr");
                    var extension = properties.Element(A + "extLst");
                    if (extension == null) properties.Add(defaults); else extension.AddBeforeSelf(defaults);
                }
                int previous = (int?)defaults.Attribute("sz") ?? (int)Math.Round(inherited * 100);
                int points = (int)Math.Round(size * 100);
                defaults.SetAttributeValue("sz", points);
                // Keep adjacent text and other equations that inherited the old default.
                foreach (var run in paragraph.Descendants().Where(e => e.Name == A + "r" || e.Name == A + "fld" ||
                    e.Name == A + "br" || e.Name == M + "r" || e.Name == M + "ctrlPr").ToList()) {
                    var props = run.Element(A + "rPr");
                    if (props == null) {
                        props = new XElement(A + "rPr");
                        var mathProperties = run.Element(M + "rPr");
                        if (mathProperties == null) run.AddFirst(props); else mathProperties.AddAfterSelf(props);
                    }
                    if (run.Ancestors().Contains(math)) props.SetAttributeValue("sz", points);
                    else if (props.Attribute("sz") == null) props.SetAttributeValue("sz", previous);
                }
                // A trailing delimiter makes the scratch paragraph's formatting part
                // of PowerPoint's clipboard item, even for the last paragraph in a frame.
                if (!paragraph.ElementsAfterSelf(A + "p").Any())
                    paragraph.AddAfterSelf(new XElement(A + "p", new XElement(A + "r", new XElement(A + "t", "|"))));
                stream.Position = 0;
                stream.SetLength(0);
                slide.Save(stream, SaveOptions.DisableFormatting);
            }
        }

        internal static Office.TextRange2 ReplacePowerPoint(Office.TextRange2 destination, Office.TextRange2 source,
                                                            Ppt.Application app) {
            var frame = (Ppt.TextFrame2)destination.Parent;
            var text = frame.TextRange;
            int zoneIndex = PowerPointZoneIndex(text, destination.Start);
            string content = source.Text;
            string family = GetPowerPointFamily(source);
            float points = source.Font.Size;
            int left = destination.Start - text.Start;
            int right = text.Length - left - destination.Length;
            string original = text.Text;
            bool spaceBefore = left > 0 && original[left - 1] == ' ';
            bool spaceAfter = right > 0 && original[original.Length - right] == ' ';
            // PowerPoint's smart paste removes an adjacent space on each side. Keep the
            // original runs in the text frame so they retain their own character formatting.
            try {
                if (spaceAfter) text.get_Characters(text.Length - right + 1, 1).Text = "|";
                if (spaceBefore) text.get_Characters(left, 1).Text = "|";
                bool bounded = PasteBoundedMath(destination, source);
                var current = frame.TextRange.get_MathZones(zoneIndex, 1);
                if (!bounded || !MatchesPowerPoint(current, content, family, 0)) {
                    current.Select();
                    CopyPowerPoint(source);
                    app.CommandBars.ExecuteMso("Paste");
                    current = frame.TextRange.get_MathZones(zoneIndex, 1);
                }
                if (points > 0 && MatchesPowerPoint(current, content, family, 0)) {
                    SetPowerPointSize(current, points);
                    current = frame.TextRange.get_MathZones(zoneIndex, 1);
                }
                if (!MatchesPowerPoint(current, content, family, points)) {
                    // With the whole shape selected, Office sometimes pastes its old native
                    // clipboard item. PowerPoint's HTML contains the complete editable OMML.
                    CopyPowerPoint(source);
                    current.PasteSpecial(Office.MsoClipboardFormat.msoClipboardFormatHTML);
                    current = frame.TextRange.get_MathZones(zoneIndex, 1);
                    if (points > 0) {
                        SetPowerPointSize(current, points);
                        current = frame.TextRange.get_MathZones(zoneIndex, 1);
                    }
                    if (!MatchesPowerPoint(current, content, family, points))
                        throw new InvalidOperationException(String.Format(
                            "PowerPoint 未能保留公式的{0}。目标为 {1} {2} 磅，粘贴结果为 {3} {4} 磅。",
                            current.Text == content ? "字体或字号" : "内容", family, points,
                            GetPowerPointFamily(current), current.Font.Size));
                }
            } finally {
                var restored = frame.TextRange;
                if (spaceAfter && restored.Text[restored.Length - right] == '|')
                    restored.get_Characters(restored.Length - right + 1, 1).Text = " ";
                if (spaceBefore && restored.Text[left - 1] == '|')
                    restored.get_Characters(left, 1).Text = " ";
            }
            return frame.TextRange.get_MathZones(zoneIndex, 1);
        }

        internal static void ApplyPowerPoint(Office.TextRange2 nativeMathZone, string family, float? size) {
            if (string.IsNullOrWhiteSpace(family) && !size.HasValue) return;
            if (string.IsNullOrWhiteSpace(family)) {
                if (size.HasValue) SetPowerPointSize(nativeMathZone, size.Value);
                return;
            }
            var app = (Ppt.Application)nativeMathZone.Application;
            var frame = (Ppt.TextFrame2)nativeMathZone.Parent;
            var shape = (Ppt.Shape)frame.Parent;
            int index = PowerPointZoneIndex(frame.TextRange, nativeMathZone.Start);
            string path = Path.Combine(Path.GetTempPath(), "FormulaEditor-font-" + Guid.NewGuid().ToString("N") + ".pptx");
            try {
                var sample = app.Presentations.Add(Office.MsoTriState.msoFalse);
                try {
                    var slide = sample.Slides.Add(1, Ppt.PpSlideLayout.ppLayoutBlank);
                    // A single symbol copied as text can lose its math zone. Cloning
                    // the text box keeps the OMML and all of its run properties.
                    shape.Copy();
                    var box = slide.Shapes.Paste()[1];
                    var copied = box.TextFrame2.TextRange.get_MathZones(index, 1);
                    float points = size ?? nativeMathZone.Font.Size;
                    if (points > 0 && copied.Font.Size != points) SetPowerPointSize(copied, points);
                    sample.SaveCopyAs(path, Ppt.PpSaveAsFileType.ppSaveAsOpenXMLPresentation);
                } finally { sample.Close(); }
                FormatSlide(path, index, family);
                var donor = app.Presentations.Open(path, Office.MsoTriState.msoTrue, Office.MsoTriState.msoFalse, Office.MsoTriState.msoFalse);
                try {
                    var replacement = donor.Slides[1].Shapes[1].TextFrame2.TextRange.get_MathZones(index, 1);
                    if (!SameFamily(GetPowerPointFamily(replacement), family))
                        throw new InvalidOperationException("PowerPoint 未能载入所选公式字体。");
                    var result = ReplacePowerPoint(nativeMathZone, replacement, app);
                    if (!SameFamily(GetPowerPointFamily(result), family))
                        throw new InvalidOperationException("PowerPoint 未能应用所选公式字体。");
                } finally { donor.Close(); }
            } finally {
                try { File.Delete(path); } catch (IOException) {}
            }
        }
    }
}
