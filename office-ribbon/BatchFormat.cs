using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using System.Windows.Forms;
using System.Xml.Linq;
using Office = Microsoft.Office.Core;
using Ppt = Microsoft.Office.Interop.PowerPoint;
using Word = Microsoft.Office.Interop.Word;

namespace FormulaEditor {
    public sealed partial class Ribbon {
        private int formattingAll;
        private int lastFormatCount, lastFormatWindow;
        private Timer batchFeedback, pendingBatch;
        private Process batchClient;
        private IRunningObjectTable batchTable;
        private int batchCookie;
        private Ppt.Presentation batchPresentation;
        private static readonly XNamespace WordNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly XNamespace MathNs = "http://schemas.openxmlformats.org/officeDocument/2006/math";

        public string BatchLabel(Office.IRibbonControl control) {
            if (batchFeedback != null) {
                try { if (lastFormatWindow == DocumentWindowHandle()) return "已排版 " + lastFormatCount + " 个公式"; }
                catch (COMException) { } // The last window may already have closed.
            }
            return "一键批量排版";
        }

        public void BatchFormat(Office.IRibbonControl control) {
            try {
                if (pendingBatch != null || formattingAll != 0) return;
                var defaults = ReadDefaultStyle(ProjectRoot);
                float points = (pointSize ?? defaults.fontSize).Value;
                int window = DocumentWindowHandle();
                if (application is Ppt.Application) {
                    StartSlideBatch(window, points);
                    return;
                }
                pendingBatch = new Timer { Interval = 80 };
                pendingBatch.Tick += delegate {
                    CancelPendingBatch();
                    try {
                        if (DocumentWindowHandle() != window) return;
                        ShowBatchCount(window, FormatAllEquations(points));
                    } catch (Exception ex) { Report(ex); }
                };
                pendingBatch.Start();
            } catch (Exception ex) { Report(ex); }
        }

        private void ShowBatchCount(int window, int count) {
            lastFormatCount = count; lastFormatWindow = window;
            ClearBatchFeedback();
            batchFeedback = new Timer { Interval = 5000 };
            batchFeedback.Tick += delegate { ClearBatchFeedback(); };
            batchFeedback.Start();
            if (ribbon != null) ribbon.InvalidateControl("FormulaEditorBatchFormat");
        }

        [DllImport("ole32.dll", PreserveSig = false)]
        private static extern void GetRunningObjectTable(int reserved, out IRunningObjectTable table);
        [DllImport("ole32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
        private static extern void CreateItemMoniker(string separator, string name, out IMoniker moniker);

        private void StartSlideBatch(int window, float points) {
            // PowerPoint can reserve its clipboard while executing a Ribbon callback.
            // A headless automation client invokes the same in-place operation as the CLI.
            // The one-use moniker binds it to this add-in even with several Office instances.
            string name = "FormulaEditor.Batch." + Guid.NewGuid().ToString("N");
            try {
                IMoniker moniker;
                CreateItemMoniker("!", name, out moniker);
                GetRunningObjectTable(0, out batchTable);
                batchCookie = batchTable.Register(1, this, moniker);
                batchPresentation = ((Ppt.Application)application).ActivePresentation;
                string psCmd = "$o=[Runtime.InteropServices.Marshal]::BindToMoniker('!" + name +
                    "'); [Console]::Out.Write($o.FormatWindowEquations(" + window + "," +
                    points.ToString(CultureInfo.InvariantCulture) + "))";
                var start = new ProcessStartInfo("powershell.exe",
                    "-NoProfile -NonInteractive -STA -Command \"" + psCmd + "\"") {
                    WorkingDirectory = ProjectRoot, UseShellExecute = false, CreateNoWindow = true,
                    RedirectStandardOutput = true, RedirectStandardError = true,
                    StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8
                };
                batchClient = Process.Start(start);
                var output = batchClient.StandardOutput.ReadToEndAsync();
                var errors = batchClient.StandardError.ReadToEndAsync();
                pendingBatch = new Timer { Interval = 150 };
                pendingBatch.Tick += delegate {
                    if (batchClient == null || !batchClient.HasExited) return;
                    pendingBatch.Stop();
                    try {
                        int count;
                        if (batchClient.ExitCode != 0 || !Int32.TryParse(output.Result.Trim(), out count))
                            throw new InvalidOperationException("批量排版失败。" + errors.Result.Trim());
                        ShowBatchCount(window, count);
                    } catch (Exception ex) { Report(ex); }
                    finally { CancelPendingBatch(); }
                };
                pendingBatch.Start();
            } catch { CancelPendingBatch(); throw; }
        }

        public int FormatWindowEquations(int expectedWindow, float points) {
            if (batchPresentation == null) throw new InvalidOperationException("此次批量排版已结束。");
            if (expectedWindow != DocumentWindowHandle()) throw new InvalidOperationException("当前演示窗口已切换，请重新排版。");
            // COM can hand a different RCW for the same presentation to the automation apartment.
            if (!String.Equals(((Ppt.Application)application).ActivePresentation.FullName,
                               batchPresentation.FullName, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("窗口中的演示文稿已切换，请重新排版。");
            return FormatAllEquations(points);
        }

        private void CancelPendingBatch() {
            if (pendingBatch != null) { pendingBatch.Stop(); pendingBatch.Dispose(); pendingBatch = null; }
            if (batchClient != null) { batchClient.Dispose(); batchClient = null; }
            if (batchTable != null) {
                if (batchCookie != 0) batchTable.Revoke(batchCookie);
                batchCookie = 0; batchTable = null;
            }
            batchPresentation = null;
        }

        private void ClearBatchFeedback() {
            if (batchFeedback == null) return;
            batchFeedback.Stop();
            batchFeedback.Dispose();
            batchFeedback = null;
            if (ribbon != null) ribbon.InvalidateControl("FormulaEditorBatchFormat");
        }

        // Headless API used by formula format-all --active. It does not save the user's document.
        public int FormatAllEquations(float points) {
            if (!(points >= 1 && points <= 1638 && points * 2 == Math.Truncate(points * 2)))
                throw new ArgumentException("字号须为 1 到 1638 磅，最小步长为 0.5 磅。");
            if (editor != null || System.Threading.Interlocked.CompareExchange(ref formattingAll, 1, 0) != 0)
                throw new InvalidOperationException("请先完成正在进行的公式编辑。");
            try {
                return application is Word.Application ? FormatWordDocument((Word.Application)application, points)
                    : FormatPresentation((Ppt.Application)application, points);
            } finally { System.Threading.Interlocked.Exchange(ref formattingAll, 0); }
        }

        private static XElement BatchRequest(string host, float points) {
            return new XElement("batch", new XAttribute("host", host),
                new XAttribute("size", points.ToString(CultureInfo.InvariantCulture)));
        }

        private static void AddTextFrames(Word.Shape shape, List<Word.Range> stories) {
            if (shape.Type == Office.MsoShapeType.msoGroup) {
                foreach (Word.Shape child in shape.GroupItems) AddTextFrames(child, stories);
            } else if (shape.Type == Office.MsoShapeType.msoCanvas) {
                foreach (Word.Shape child in shape.CanvasItems) AddTextFrames(child, stories);
            } else {
                try { if (shape.TextFrame.HasText == 0) return; }
                catch (COMException) { return; } // Pictures and other non-text shapes.
                var frame = shape.TextFrame.ContainingRange;
                if (frame.OMaths.Count != 0 && !stories.Any(s => s.IsEqual(frame))) stories.Add(frame);
            }
        }

        private static List<Word.Range> WordStories(Word.Document document) {
            var stories = new List<Word.Range>();
            foreach (Word.Range first in document.StoryRanges)
                for (Word.Range story = first; story != null; story = story.NextStoryRange)
                    if (!stories.Any(s => s.IsEqual(story))) stories.Add(story.Duplicate);
            // Word omits some text-frame stories, including boxes anchored in a header.
            for (int i = 0; i < stories.Count; i++)
                foreach (Word.Shape shape in stories[i].ShapeRange) AddTextFrames(shape, stories);
            return stories;
        }

        public object[] GetWordEquationStories() {
            return WordStories(((Word.Application)application).ActiveDocument).Cast<object>().ToArray();
        }

        private static int FormatWordDocument(Word.Application app, float points) {
            var document = app.ActiveDocument;
            var ranges = new List<Word.Range>();
            var source = BatchRequest("word", points);
            var paragraphs = new List<XElement>();
            XDocument template = null;
            foreach (var story in WordStories(document)) {
                foreach (Word.OMath math in story.OMaths) {
                    var range = math.Range.Duplicate;
                    var xml = XDocument.Parse(range.WordOpenXML, LoadOptions.PreserveWhitespace);
                    var equation = EquationFormat.WordEquation(xml);
                    if (template == null) template = xml;
                    ranges.Add(range);
                    source.Add(new XElement(equation));
                    var display = equation.Parent.Name == MathNs + "oMathPara" ? equation.Parent : null;
                    paragraphs.Add(display == null ? new XElement(WordNs + "p")
                        : new XElement(WordNs + "p", new XElement(MathNs + "oMathPara", display.Element(MathNs + "oMathParaPr"))));
                }
            }
            if (ranges.Count == 0) return 0;
            var equations = EquationFormat.RunFormatter("-m formula_editor.batch", source).Elements(MathNs + "oMath").ToArray();
            if (equations.Length != ranges.Count) throw new InvalidDataException("公式数量不匹配，无法批量排版。");
            var body = EquationFormat.WordEquation(template).Ancestors(WordNs + "body").First();
            for (int i = 0; i < equations.Length; i++) {
                var p = paragraphs[i];
                if (p.HasElements) p.Elements().Single().Add(equations[i]);
                else p.Add(new XElement(WordNs + "r", new XElement(WordNs + "t", "|")), equations[i],
                           new XElement(WordNs + "r", new XElement(WordNs + "t", "|")));
            }
            body.ReplaceNodes(paragraphs);
            var donor = app.Documents.Add(Visible: false);
            try {
                donor.Content.InsertXML(template.ToString(SaveOptions.DisableFormatting));
                if (donor.OMaths.Count != ranges.Count) throw new InvalidDataException("Word 无法载入全部排版后的公式。");
                var originals = source.Elements().ToArray();
                for (int i = 0; i < ranges.Count; i++) {
                    var current = XDocument.Parse(ranges[i].WordOpenXML, LoadOptions.PreserveWhitespace);
                    if (!XNode.DeepEquals(EquationFormat.WordEquation(current), originals[i]))
                        throw new InvalidOperationException("准备排版时公式已发生变化，请重新排版。");
                }
                var undo = app.UndoRecord;
                bool ownsRecord = !undo.IsRecordingCustomRecord;
                bool changed = false, completed = false;
                undo.StartCustomRecord("批量排版公式");
                try {
                    for (int i = ranges.Count - 1; i >= 0; i--) {
                        ranges[i].FormattedText = donor.OMaths[i + 1].Range.FormattedText;
                        changed = true;
                        WordLayout.SyncNumber(ranges[i], "Times New Roman", points);
                    }
                    completed = true;
                } finally {
                    undo.EndCustomRecord();
                    if (!completed && changed && ownsRecord) document.Undo();
                }
            } finally { ((Word._Document)donor).Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
            return ranges.Count;
        }

        private static void IndexShape(Ppt.Shape shape, Dictionary<int, Ppt.Shape> index) {
            index[shape.Id] = shape;
            if (shape.Type == Office.MsoShapeType.msoGroup)
                foreach (Ppt.Shape child in shape.GroupItems) IndexShape(child, index);
        }

        private static Dictionary<int, Ppt.Shape> IndexSlide(Ppt.Slide slide) {
            var index = new Dictionary<int, Ppt.Shape>();
            foreach (Ppt.Shape shape in slide.Shapes) IndexShape(shape, index);
            return index;
        }

        private sealed class SlideItem {
            public XElement Address;
            public Ppt.Slide Slide;
            public Ppt.Shape Shape, Source, Owner;
            public string OriginalText;
            public float Left, Top, Width, Height;
            public bool IsEquation { get { return Address.Name == "equation"; } }
            public int Zone { get { return (int?)Address.Attribute("equation") ?? 0; } }

            public Ppt.Shape Resolve(Dictionary<int, Ppt.Shape> index) {
                var parent = index[(int)Address.Attribute("shapeId")];
                int row = (int?)Address.Attribute("row") ?? 0;
                return row > 0 ? parent.Table.Cell(row, (int)Address.Attribute("column")).Shape : parent;
            }

            public void RestoreBounds() {
                if (Math.Abs(Owner.Width - Width) > 0.01f) Owner.Width = Width;
                if (Math.Abs(Owner.Height - Height) > 0.01f) Owner.Height = Height;
                if (Math.Abs(Owner.Left - Left) > 0.01f) Owner.Left = Left;
                if (Math.Abs(Owner.Top - Top) > 0.01f) Owner.Top = Top;
            }

            public Office.TextRange2 Label(Ppt.Shape shape, bool guarded) {
                var text = shape.TextFrame2.TextRange;
                if (Zone == 0) return text;
                var math = text.get_MathZones(Zone, 1);
                int start = math.Start + math.Length - text.Start + 1 + (guarded ? 1 : 0);
                var suffix = text.get_Characters(start, Address.Value.Length);
                if (suffix.Text != Address.Value) throw new InvalidDataException("无法定位公式右侧编号。");
                return suffix;
            }

            public string TargetText(Ppt.Shape shape) {
                return IsEquation ? shape.TextFrame2.TextRange.get_MathZones(Zone, 1).Text : Label(shape, false).Text;
            }

            public void Apply(Ppt.Application app, Ppt.Shape from, bool restoring) {
                if (IsEquation) {
                    var text = Shape.TextFrame2.TextRange;
                    var zone = text.get_MathZones(Zone, 1);
                    var donor = from.TextFrame2.TextRange.get_MathZones(Zone, 1);
                    var expected = text.Text.Remove(zone.Start - text.Start, zone.Length)
                        .Insert(zone.Start - text.Start, donor.Text);
                    EquationFormat.ReplacePowerPoint(zone, donor, app);
                    if (Shape.TextFrame2.TextRange.Text != expected)
                        throw new InvalidOperationException("PowerPoint 修改了公式以外的文字。");
                } else {
                    var label = Label(Shape, false);
                    var original = Label(from, true);
                    if (label.Text != original.Text) throw new InvalidDataException("公式编号已改变。");
                    if (restoring) {
                        for (int i = 1; i <= label.Length; i++) {
                            var dest = label.get_Characters(i, 1).Font;
                            var src = original.get_Characters(i, 1).Font;
                            dest.Name = src.Name; dest.Size = src.Size;
                        }
                    } else {
                        label.Font.Name = "Times New Roman";
                        label.Font.Size = original.Font.Size;
                    }
                }
                RestoreBounds();
            }
        }

        private static List<SlideItem> SlideItems(Ppt.Presentation deck, Ppt.Presentation donor, Ppt.Presentation baseline, XElement manifest) {
            var items = new List<SlideItem>();
            foreach (var group in manifest.Elements().GroupBy(x => (int)x.Attribute("slideId"))) {
                var slide = deck.Slides.FindBySlideID(group.Key);
                var targets = IndexSlide(slide);
                var sources = IndexSlide(donor.Slides.FindBySlideID(group.Key));
                var originals = IndexSlide(baseline.Slides.FindBySlideID(group.Key));
                foreach (var place in group) {
                    var item = new SlideItem { Address = place, Slide = slide, Owner = targets[(int)place.Attribute("shapeId")] };
                    item.Shape = item.Resolve(targets); item.Source = item.Resolve(sources);
                    item.OriginalText = item.TargetText(item.Resolve(originals));
                    item.Left = item.Owner.Left; item.Top = item.Owner.Top;
                    item.Width = item.Owner.Width; item.Height = item.Owner.Height;
                    if (item.IsEquation) {
                        if (item.Shape.TextFrame2.TextRange.get_MathZones(item.Zone, 1) == null ||
                            item.Source.TextFrame2.TextRange.get_MathZones(item.Zone, 1) == null)
                            throw new InvalidDataException("PowerPoint 无法定位原生公式。");
                    } else if (item.Label(item.Shape, false).Text != item.Label(item.Source, true).Text) {
                        throw new InvalidDataException("PowerPoint 无法定位公式编号。");
                    }
                    items.Add(item);
                }
            }
            return items;
        }

        private static void ActivateSlide(Ppt.DocumentWindow window, Ppt.Slide slide) {
            if (((Ppt.Slide)window.View.Slide).SlideID != slide.SlideID) window.View.GotoSlide(slide.SlideIndex);
        }

        private static Action BatchSlideView(Ppt.DocumentWindow window) {
            var previous = window.ViewType;
            if (previous == Ppt.PpViewType.ppViewNormal || previous == Ppt.PpViewType.ppViewSlide)
                return CaptureSelection(window);
            var selected = window.Selection.Type == Ppt.PpSelectionType.ppSelectionSlides ? window.Selection.SlideRange : null;
            window.ViewType = Ppt.PpViewType.ppViewNormal;
            return delegate {
                window.Activate();
                window.ViewType = previous;
                if (selected != null) selected.Select();
            };
        }

        private static int FormatPresentation(Ppt.Application app, float points) {
            var window = app.ActiveWindow;
            var deck = window.Presentation;
            if (deck.Slides.Count == 0) return 0;
            Action restoreSelection = null;
            string work = Path.Combine(Path.GetTempPath(), "FormulaEditor-batch-" + Guid.NewGuid().ToString("N"));
            string snapshot = Path.Combine(work, "source.pptx"), formatted = Path.Combine(work, "formatted.pptx");
            bool keepSnapshot = false;
            Directory.CreateDirectory(work);
            try {
                deck.SaveCopyAs(snapshot, Ppt.PpSaveAsFileType.ppSaveAsOpenXMLPresentation);
                var request = BatchRequest("powerpoint", points);
                request.SetAttributeValue("source", snapshot); request.SetAttributeValue("output", formatted);
                var manifest = EquationFormat.RunFormatter("-m formula_editor.batch", request);
                int count = manifest.Elements("equation").Count();
                if (count == 0) return 0;
                restoreSelection = BatchSlideView(window);
                var donor = app.Presentations.Open(formatted, Office.MsoTriState.msoTrue, Office.MsoTriState.msoFalse, Office.MsoTriState.msoFalse);
                try {
                    List<SlideItem> items;
                    var baseline = app.Presentations.Open(snapshot, Office.MsoTriState.msoTrue, Office.MsoTriState.msoFalse, Office.MsoTriState.msoFalse);
                    try { items = SlideItems(deck, donor, baseline, manifest); }
                    finally { baseline.Close(); }
                    var touched = new List<SlideItem>();
                    app.StartNewUndoEntry();
                    try {
                        foreach (var item in items) {
                            ActivateSlide(window, item.Slide);
                            if (item.TargetText(item.Shape) != item.OriginalText)
                                throw new InvalidOperationException("准备排版时公式或编号已被修改，请重新排版。");
                            touched.Add(item);
                            item.Apply(app, item.Source, false);
                        }
                    } catch (Exception cause) {
                        if (touched.Count == 0) throw;
                        // The snapshot also contains unsaved edits. Restore only the touched
                        // zones and labels, without using the user's previous Undo entry.
                        keepSnapshot = true;
                        string recovery = Path.Combine(work, "original.pptx");
                        request.SetAttributeValue("output", recovery); request.SetAttributeValue("original", 1);
                        EquationFormat.RunFormatter("-m formula_editor.batch", request);
                        var original = app.Presentations.Open(recovery, Office.MsoTriState.msoTrue, Office.MsoTriState.msoFalse, Office.MsoTriState.msoFalse);
                        var errors = new List<string>();
                        try {
                            foreach (var group in touched.AsEnumerable().Reverse().GroupBy(x => x.Slide.SlideID)) {
                                var index = IndexSlide(original.Slides.FindBySlideID(group.Key));
                                foreach (var item in group) {
                                    try {
                                        ActivateSlide(window, item.Slide);
                                        item.Apply(app, item.Resolve(index), true);
                                    } catch (Exception ex) { errors.Add(ex.Message); }
                                }
                            }
                        } finally { original.Close(); }
                        if (errors.Count > 0) throw new InvalidOperationException(cause.Message + " 还原时遇到错误。" + errors[0], cause);
                        keepSnapshot = false;
                        throw;
                    } finally { app.StartNewUndoEntry(); }
                } finally { donor.Close(); }
                return count;
            } catch (Exception ex) {
                if (keepSnapshot) throw new InvalidOperationException(ex.Message + " 排版前的完整副本保存在 " + snapshot, ex);
                throw;
            } finally {
                try { if (restoreSelection != null) restoreSelection(); }
                finally {
                    try {
                        File.Delete(formatted); File.Delete(Path.Combine(work, "original.pptx"));
                        if (!keepSnapshot) { File.Delete(snapshot); Directory.Delete(work); }
                    } catch (IOException) { } // Office may release its read-only donor asynchronously.
                }
            }
        }
    }
}
