using System;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.IO;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using System.Web.Script.Serialization;
using Extensibility;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;
using Ppt = Microsoft.Office.Interop.PowerPoint;

[assembly: ComVisible(false)]
[assembly: AssemblyVersion("0.2.0.0")]

namespace FormulaEditor {
    [ComVisible(true), Guid("75611092-BD0A-4FC4-B98E-070FB9DCEB87"),
     InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface ICommands {
        [DispId(1)] void InsertFormula(Office.IRibbonControl control);
        [DispId(2)] void EditFormula(Office.IRibbonControl control);
        [DispId(3)] void InsertDisplay(Office.IRibbonControl control);
        [DispId(4)] void InsertNumbered(Office.IRibbonControl control);
        [DispId(5)] void RefreshNumbers(Office.IRibbonControl control);
        [DispId(6)] void SetFamily(Office.IRibbonControl control, string text);
        [DispId(7)] void SetSize(Office.IRibbonControl control, string text);
        [DispId(8)] string FormatValue(Office.IRibbonControl control);
        [DispId(9)] void ApplyFormat(Office.IRibbonControl control);
        [DispId(10)] void OnRibbonLoad(Office.IRibbonUI ui);
        [DispId(11)] object ButtonImage(Office.IRibbonControl control);
        [DispId(12)] void ReplaceWordMath(object range, string expectedPackage, string replacement);
        [DispId(13)] void ReplaceSlideMath(object shape, int slideId, int zoneIndex, string expectedText,
                                           int start, string presentation, string donorPath);
        [DispId(14)] int DocumentWindowHandle();
        [DispId(15)] void BatchFormat(Office.IRibbonControl control);
        [DispId(16)] int FormatAllEquations(float points);
        [DispId(17)] string BatchLabel(Office.IRibbonControl control);
        [DispId(18)] object[] GetWordEquationStories();
        [DispId(19)] int FormatWindowEquations(int expectedWindow, float points);
        [DispId(20)] void InsertChapterNumbered(Office.IRibbonControl control);
        [DispId(21)] void InsertChapterBreak(Office.IRibbonControl control);
        [DispId(22)] void InsertCrossRef(Office.IRibbonControl control);
        [DispId(23)] void DiagnoseDocument(Office.IRibbonControl control);
        [DispId(24)] string InsertWordEquation(string donorPath, string layout, string chapterMode, string sep, string label);
        [DispId(25)] void CheckUpdates(Office.IRibbonControl control);
    }

    [ComVisible(true), ClassInterface(ClassInterfaceType.None),
     ComDefaultInterface(typeof(ICommands))]
    public sealed partial class Ribbon : IDTExtensibility2, Office.IRibbonExtensibility, ICommands {
        private object application;
        private System.Windows.Forms.Timer timer;
        private Process editor;
        private bool sessionActive;
        private int activeDaemonPid;
        private Process daemonProcess;
        private IntPtr owner;
        private string folder;
        private Action<string, EditorStyle> commit;
        private string suffix;
        private string family;
        private float? pointSize;
        private bool headingChapter;
        private string chapterSep = ".";
        private Office.IRibbonUI ribbon;
        private const string KeepFormat = "保留原格式";

        internal static string ProjectRoot {
            get {
                string bin = Path.GetDirectoryName(typeof(Ribbon).Assembly.Location);
                return File.ReadAllText(Path.Combine(bin, "project-root.txt")).Trim();
            }
        }

        [DllImport("user32.dll")] private static extern bool EnableWindow(IntPtr hwnd, bool enable);
        [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr hwnd, uint flags);

        private static string SettingsPath {
            get {
                return Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "Formula Editor", "ribbon-settings.json");
            }
        }

        private void LoadRibbonSettings() {
            try {
                if (!File.Exists(SettingsPath)) return;
                var data = new JavaScriptSerializer().Deserialize<System.Collections.Generic.Dictionary<string, object>>(
                    File.ReadAllText(SettingsPath, Encoding.UTF8));
                if (data == null) return;
                if (data.ContainsKey("headingChapter")) headingChapter = Convert.ToBoolean(data["headingChapter"]);
                if (data.ContainsKey("chapterSep")) {
                    string s = Convert.ToString(data["chapterSep"]);
                    if (s == "." || s == "-") chapterSep = s;
                }
            } catch (Exception) { }
        }

        private void SaveRibbonSettings() {
            try {
                Directory.CreateDirectory(Path.GetDirectoryName(SettingsPath));
                var payload = new { headingChapter = headingChapter, chapterSep = chapterSep };
                File.WriteAllText(SettingsPath, new JavaScriptSerializer().Serialize(payload), new UTF8Encoding(false));
            } catch (IOException) { }
        }

        public void OnConnection(object app, ext_ConnectMode mode, object instance, ref Array custom) {
            application = app;
            var defaults = EditorStyle.Read(Path.Combine(ProjectRoot, "formula_editor", "default_style.json"));
            family = defaults.font;
            pointSize = defaults.fontSize;
            LoadRibbonSettings();
            ((Office.COMAddIn)instance).Object = this;
            PrewarmDaemonAsync();
        }
        public void OnDisconnection(ext_DisconnectMode mode, ref Array custom) {
            ribbon = null; CancelPendingBatch(); ClearBatchFeedback(); Finish(false); application = null;
        }
        public void OnStartupComplete(ref Array custom) { PrewarmDaemonAsync(); }
        public void OnAddInsUpdate(ref Array custom) {}
        public void OnBeginShutdown(ref Array custom) { Finish(false); }

        public void OnRibbonLoad(Office.IRibbonUI ui) { ribbon = ui; }

        public string GetCustomUI(string ribbonID) {
            bool word = application is Word.Application;
            string insert = word ? @"
              <button id='FormulaEditorInsert' size='large' label='行内公式' screentip='在光标处插入行内公式' getImage='ButtonImage' onAction='InsertFormula'/>
              <button id='FormulaEditorDisplay' size='large' label='段间公式' screentip='另起一行，居中排版' getImage='ButtonImage' onAction='InsertDisplay'/>
              <button id='FormulaEditorNumbered' size='large' label='右编号公式' screentip='居中公式，右侧自动顺序编号 (1)' getImage='ButtonImage' onAction='InsertNumbered'/>
              <button id='FormulaEditorChapter' size='large' label='章节编号公式' screentip='居中公式，右侧自动章节编号 (1.1)' getImage='ButtonImage' onAction='InsertChapterNumbered'/>"
              : "<button id='FormulaEditorPptInsert' size='large' label='插入公式' getImage='ButtonImage' onAction='InsertFormula'/>";
            string numbering = word ? @"
              <group id='FormulaEditorNumberingGroup' label='编号与引用'>
                <button id='FormulaEditorChapterBreak' label='章节分隔与设置' getImage='ButtonImage' onAction='InsertChapterBreak' screentip='插入隐藏章节分隔并重置公式序号，或设置标题联动与分隔符'/>
                <button id='FormulaEditorCrossRef' label='插入交叉引用' imageMso='CrossReferenceInsert' onAction='InsertCrossRef' screentip='引用已有编号公式，编号变化时自动更新'/>
                <button id='FormulaEditorRenumber' label='更新编号与引用' imageMso='RefreshAll' onAction='RefreshNumbers' screentip='更新全部章节、公式编号域与交叉引用'/>
              </group>" : "";
            return @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnRibbonLoad'>
              <ribbon><tabs><tab id='FormulaEditorTab' label='Formula Editor'>
              <group id='FormulaEditorGroup' label='插入'>" + insert + @"</group>
              <group id='FormulaEditorEditGroup' label='编辑'>
              <button id='FormulaEditorEdit' size='large' label='编辑选中公式' imageMso='EditDocument' onAction='EditFormula'/>
              </group>" + numbering + @"
              <group id='FormulaEditorFormat' label='公式格式与排查'>
              <comboBox id='FormulaEditorFont' label='字体' sizeString='Cambria Math WWW' onChange='SetFamily' getText='FormatValue' screentip='新公式字体，可输入本机字体名称'>
                <item id='FontKeep' label='保留原格式'/><item id='FontCambria' label='Cambria Math'/>
                <item id='FontTimes' label='Times New Roman'/><item id='FontArial' label='Arial'/>
              </comboBox>
              <comboBox id='FormulaEditorSize' label='字号 (pt)' sizeString='Cambria Math W' onChange='SetSize' getText='FormatValue'>
                <item id='SizeKeep' label='保留原格式'/><item id='Size10' label='10.5'/><item id='Size12' label='12'/>
                <item id='Size14' label='14'/><item id='Size16' label='16'/><item id='Size18' label='18'/>
                <item id='Size24' label='24'/><item id='Size32' label='32'/>
              </comboBox>
              <button id='FormulaEditorApplyFormat' label='应用到选中公式' onAction='ApplyFormat' imageMso='FormatPainter'/>
              <button id='FormulaEditorBatchFormat' getLabel='BatchLabel' size='large' imageMso='FormatPainter'
                      onAction='BatchFormat' screentip='一键批量排版公式'
                      supertip='按 Times New Roman、Symbol 和 MT Extra 字体规则重排当前文档或演示文稿中的全部原生公式。沿用当前字号（默认 12 磅），保留右侧编号。'/>
              <button id='FormulaEditorDiagnose' size='large' label='文档体检' imageMso='ReviewTrackChanges'
                      onAction='DiagnoseDocument' screentip='排查当前文档的公式样式、编号、交叉引用与旧版 MathType 对象'/>
              <button id='FormulaEditorUpdate' label='检查更新' imageMso='SyncNow'
                      onAction='CheckUpdates' screentip='检查 GitHub Releases 新版本并支持本地一键更新'/>
              </group></tab></tabs></ribbon></customUI>";
        }
        public object ButtonImage(Office.IRibbonControl control) { return FormulaIcons.Create(control.Id); }
        public void InsertFormula(Office.IRibbonControl control) { Open(false, "inline"); }
        public void InsertDisplay(Office.IRibbonControl control) { Open(false, "display"); }
        public void InsertNumbered(Office.IRibbonControl control) { Open(false, "numbered"); }
        public void InsertChapterNumbered(Office.IRibbonControl control) { Open(false, "chapter"); }
        public void EditFormula(Office.IRibbonControl control) { Open(true, ""); }

        public void InsertChapterBreak(Office.IRibbonControl control) {
            try {
                var app = application as Word.Application;
                if (app == null) return;
                using (var form = new Form {
                    Text = "章节编号设置与章节分隔 · Formula Editor",
                    Width = 440, Height = 290,
                    StartPosition = FormStartPosition.CenterScreen,
                    FormBorderStyle = FormBorderStyle.FixedDialog,
                    MaximizeBox = false, MinimizeBox = false,
                    Font = new System.Drawing.Font("Microsoft YaHei UI", 9.5f),
                }) {
                    var rbSeq = new RadioButton { Text = "手动章节分隔模式（SEQ Chapter，适用于无自动编号标题）", Left = 16, Top = 16, Width = 400, Checked = !headingChapter };
                    var rbHead = new RadioButton { Text = "标题 1 自动联动模式（STYLEREF 1 \\s，需标题 1 带多级编号）", Left = 16, Top = 44, Width = 400, Checked = headingChapter };

                    var lblSep = new Label { Text = "章节分隔符：", Left = 16, Top = 82, Width = 100 };
                    var cbSep = new ComboBox { Left = 120, Top = 78, Width = 120, DropDownStyle = ComboBoxStyle.DropDownList };
                    cbSep.Items.AddRange(new object[] { ".", "-" });
                    cbSep.SelectedItem = chapterSep == "-" ? "-" : ".";

                    var chkInsert = new CheckBox { Text = "同时在光标处插入新的章节分隔（重置公式序号为 1）", Left = 16, Top = 118, Width = 390, Checked = true };
                    var lblChap = new Label { Text = "指定章节号（0 表示自动递增 +1）：", Left = 34, Top = 152, Width = 235 };
                    var numChap = new NumericUpDown { Left = 275, Top = 148, Width = 80, Minimum = 0, Maximum = 999, Value = 0 };

                    rbHead.CheckedChanged += delegate {
                        chkInsert.Enabled = !rbHead.Checked;
                        numChap.Enabled = !rbHead.Checked && chkInsert.Checked;
                    };
                    chkInsert.CheckedChanged += delegate {
                        numChap.Enabled = !rbHead.Checked && chkInsert.Checked;
                    };

                    var ok = new Button { Text = "确定", DialogResult = DialogResult.OK, Left = 225, Top = 205, Width = 88, Height = 30 };
                    var cancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 320, Top = 205, Width = 88, Height = 30 };
                    form.AcceptButton = ok; form.CancelButton = cancel;
                    form.Controls.AddRange(new Control[] { rbSeq, rbHead, lblSep, cbSep, chkInsert, lblChap, numChap, ok, cancel });
                    if (form.ShowDialog() != DialogResult.OK) return;

                    headingChapter = rbHead.Checked;
                    chapterSep = cbSep.SelectedItem as string ?? ".";
                    SaveRibbonSettings();
                    if (!headingChapter && chkInsert.Checked) {
                        int val = (int)numChap.Value;
                        WordLayout.InsertChapterBreak(app, val > 0 ? (int?)val : null);
                    }
                }
            } catch (Exception ex) { Report(ex); }
        }

        public void InsertCrossRef(Office.IRibbonControl control) {
            try {
                var app = application as Word.Application;
                if (app == null) return;
                WordLayout.ShowCrossReferenceDialog(app);
            } catch (Exception ex) { Report(ex); }
        }

        // Headless COM bridge for CLI `formula insert --active word --layout/--numbered/--chapter/--label`.
        public string InsertWordEquation(string donorPath, string layout, string chapterMode, string sep, string label) {
            var app = application as Word.Application;
            if (app == null) throw new InvalidOperationException("InsertWordEquation applies only to Word.");
            Word.Range target = app.ActiveWindow.Selection.Range.Duplicate;
            target.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            bool useHeading = !string.IsNullOrEmpty(chapterMode) &&
                chapterMode.StartsWith("heading", StringComparison.OrdinalIgnoreCase);
            int parsedChapter;
            int? explicitChap = int.TryParse(chapterMode, out parsedChapter) && parsedChapter > 0
                ? (int?)parsedChapter : null;
            Word.Document donor = app.Documents.Open(donorPath, ReadOnly: true, AddToRecentFiles: false, Visible: false);
            try {
                return WordLayout.Insert(
                    app, target, donor.OMaths[1].Range, layout,
                    useHeading, string.IsNullOrEmpty(sep) ? "." : sep,
                    explicitChap, string.IsNullOrEmpty(label) ? null : label) ?? "";
            } finally { ((Word._Document)donor).Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
        }

        private string RunPythonCli(string arguments, out int exitCode, out string stderr) {
            string root = ProjectRoot;
            var start = new ProcessStartInfo(Path.Combine(root, @".venv\Scripts\python.exe"), arguments) {
                WorkingDirectory = root, UseShellExecute = false, CreateNoWindow = true,
                RedirectStandardOutput = true, RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8
            };
            start.EnvironmentVariables["PYTHONUTF8"] = "1";
            using (var proc = Process.Start(start)) {
                var o = proc.StandardOutput.ReadToEndAsync();
                var e = proc.StandardError.ReadToEndAsync();
                proc.WaitForExit();
                exitCode = proc.ExitCode;
                stderr = e.Result;
                return o.Result;
            }
        }

        public void CheckUpdates(Office.IRibbonControl control) {
            Cursor previous = Cursor.Current;
            try {
                Cursor.Current = Cursors.WaitCursor;
                int code; string err;
                string stdout = RunPythonCli("-m formula_editor.cli update --check", out code, out err);
                Cursor.Current = previous;
                if (code != 0) {
                    string msg = err.Trim();
                    try {
                        var parsedErr = new JavaScriptSerializer().Deserialize<System.Collections.Generic.Dictionary<string, object>>(msg);
                        if (parsedErr != null && parsedErr.ContainsKey("error")) msg = Convert.ToString(parsedErr["error"]);
                    } catch { }
                    throw new InvalidOperationException(msg);
                }
                var data = new JavaScriptSerializer().Deserialize<System.Collections.Generic.Dictionary<string, object>>(stdout);
                bool available = Convert.ToBoolean(data["updateAvailable"]);
                string curVer = Convert.ToString(data["currentVersion"]);
                string latVer = Convert.ToString(data["latestVersion"]);
                string repo = Convert.ToString(data["repo"]);
                string notes = Convert.ToString(data["notes"]);
                if (!available) {
                    MessageBox.Show(
                        string.Format("当前已是最新版本 v{0}（仓库：{1}）。", curVer, repo),
                        "检查更新 · Formula Editor", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                var answer = MessageBox.Show(
                    string.Format("发现新版本 v{0}（当前 v{1}）！\n\n更新说明：\n{2}\n\n是否立即下载、校验 SHA-256 并本地更新？",
                        latVer, curVer, string.IsNullOrWhiteSpace(notes) ? "详见 GitHub Releases" : notes),
                    "发现新版本 · Formula Editor", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
                if (answer != DialogResult.Yes) return;
                Cursor.Current = Cursors.WaitCursor;
                string applyOut = RunPythonCli("-m formula_editor.cli update --no-ribbon", out code, out err);
                Cursor.Current = previous;
                if (code != 0) throw new InvalidOperationException("更新失败：" + err.Trim());
                var applied = new JavaScriptSerializer().Deserialize<System.Collections.Generic.Dictionary<string, object>>(applyOut);
                MessageBox.Show(
                    Convert.ToString(applied["message"]) + "\n\n请保存文档并重启 Word / PowerPoint（或运行 office-ribbon\\setup.ps1）以载入新版功能区。",
                    "更新完成 · Formula Editor", MessageBoxButtons.OK, MessageBoxIcon.Information);
            } catch (Exception ex) {
                Cursor.Current = previous;
                Report(ex);
            }
        }

        public void DiagnoseDocument(Office.IRibbonControl control) {
            string work = null;
            Cursor previous = Cursor.Current;
            try {
                Cursor.Current = Cursors.WaitCursor;
                bool isWord = application is Word.Application;
                work = Path.Combine(Path.GetTempPath(), "FormulaEditor-diag-" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(work);
                string snapshot = Path.Combine(work, isWord ? "snapshot.docx" : "snapshot.pptx");
                string docLabel;
                if (isWord) {
                    var wordApp = (Word.Application)application;
                    var doc = wordApp.ActiveDocument;
                    docLabel = doc.Name;
                    if (doc.Saved && File.Exists(doc.FullName) && doc.FullName.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)) {
                        File.Copy(doc.FullName, snapshot, true);
                    } else {
                        var scratch = wordApp.Documents.Add(Visible: false);
                        try {
                            // doc.WordOpenXML captures full Flat OPC (including headers/footers & styles).
                            try { scratch.Content.InsertXML(doc.WordOpenXML); }
                            catch (COMException) { scratch.Content.InsertXML(doc.Content.WordOpenXML); }
                            scratch.SaveAs2(snapshot, Word.WdSaveFormat.wdFormatXMLDocument);
                        } finally { ((Word._Document)scratch).Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    }
                } else {
                    var pptApp = (Ppt.Application)application;
                    var deck = pptApp.ActivePresentation;
                    docLabel = deck.Name;
                    deck.SaveCopyAs(snapshot, Ppt.PpSaveAsFileType.ppSaveAsOpenXMLPresentation);
                }

                var defaults = EditorStyle.Read(Path.Combine(ProjectRoot, "formula_editor", "default_style.json"));
                string targetFont = family ?? defaults.font ?? "Times New Roman";
                float targetSize = (pointSize ?? defaults.fontSize ?? 12f);

                int code; string stderr;
                string stdout = RunPythonCli(
                    "-m formula_editor.cli diagnose --file \"" + snapshot + "\" --font \"" + targetFont +
                    "\" --font-size " + targetSize.ToString(CultureInfo.InvariantCulture),
                    out code, out stderr);
                Cursor.Current = previous;
                if (code != 0) throw new InvalidOperationException("文档体检失败：" + stderr.Trim());

                var data = new JavaScriptSerializer().Deserialize<System.Collections.Generic.Dictionary<string, object>>(stdout);
                var summary = (System.Collections.Generic.Dictionary<string, object>)data["summary"];
                var issues = (System.Collections.ArrayList)data["issues"];
                int autoFixable = Convert.ToInt32(summary["autoFixable"]);
                var sb = new StringBuilder();
                sb.AppendLine("文档：" + docLabel);
                sb.AppendLine("目标样式：" + targetFont + " · " + targetSize.ToString(CultureInfo.CurrentCulture) + " pt");
                sb.AppendLine("────────────────────────────────────────");
                sb.AppendLine(string.Format("原生公式：{0}    右编号：{1}    交叉引用：{2}",
                    summary["nativeEquations"], summary["numberedEquations"], summary["crossReferences"]));
                sb.AppendLine(string.Format("错误：{0}    警告：{1}    可一键修复：{2}",
                    summary["errors"], summary["warnings"], autoFixable));
                sb.AppendLine(string.Format("旧版 MathType/OLE：{0}    疑似公式图片：{1}",
                    summary["legacyOleEquations"], summary["imageEquationHints"]));
                sb.AppendLine();
                if (issues.Count == 0) {
                    sb.AppendLine("✓ 未发现异常，所有公式均符合目标排版规范。");
                } else {
                    sb.AppendLine("问题详情：");
                    int idx = 1;
                    foreach (System.Collections.Generic.Dictionary<string, object> item in issues) {
                        string sev = Convert.ToString(item["severity"]);
                        string tag = sev == "error" ? "[错误]" : sev == "warning" ? "[警告]" : "[提示]";
                        string fix = Convert.ToBoolean(item["autoFixable"]) ? " (可一键排版修复)" : "";
                        sb.AppendLine(string.Format("{0}. {1} {2}{3}", idx++, tag, item["message"], fix));
                    }
                }

                bool triggerFix = false;
                using (var dlg = new Form {
                    Text = "公式文档体检报告 · Formula Editor",
                    Width = 620, Height = 450,
                    StartPosition = FormStartPosition.CenterScreen,
                    Font = new System.Drawing.Font("Microsoft YaHei UI", 9.5f),
                }) {
                    var tb = new TextBox {
                        Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical,
                        Left = 14, Top = 14, Width = 576, Height = 335,
                        Text = sb.ToString(),
                        BackColor = System.Drawing.Color.White,
                    };
                    tb.Select(0, 0);
                    var btnClose = new Button { Text = "关闭", DialogResult = DialogResult.Cancel, Left = 502, Top = 362, Width = 88, Height = 30 };
                    dlg.CancelButton = btnClose;
                    dlg.Controls.AddRange(new Control[] { tb, btnClose });
                    if (autoFixable > 0) {
                        var btnFix = new Button {
                            Text = isWord ? "一键批量排版并刷新编号" : "一键批量排版",
                            DialogResult = DialogResult.Yes,
                            Left = 290, Top = 362, Width = 200, Height = 30,
                        };
                        dlg.AcceptButton = btnFix;
                        dlg.Controls.Add(btnFix);
                    } else {
                        dlg.AcceptButton = btnClose;
                    }
                    if (dlg.ShowDialog() == DialogResult.Yes) triggerFix = true;
                }
                if (triggerFix) {
                    if (isWord) {
                        int count = FormatAllEquations(targetSize);
                        WordLayout.RefreshDocumentFields(((Word.Application)application).ActiveDocument);
                        ShowBatchCount(DocumentWindowHandle(), count);
                    } else {
                        StartSlideBatch(DocumentWindowHandle(), targetSize);
                    }
                }
            } catch (Exception ex) {
                Cursor.Current = previous;
                Report(ex);
            } finally {
                if (work != null) { try { Directory.Delete(work, true); } catch (IOException) {} }
            }
        }

        // Headless entry points. Propagate errors to the CLI caller without opening a dialog.
        public int DocumentWindowHandle() {
            var word = application as Word.Application;
            return word != null ? word.ActiveWindow.Hwnd : ((Ppt.Application)application).ActiveWindow.HWND;
        }

        public void ReplaceWordMath(object range, string expectedPackage, string replacement) {
            var target = (Word.Range)range;
            var app = (Word.Application)application;
            if (target.Document != app.ActiveDocument) throw new InvalidOperationException("The active document changed.");
            EquationFormat.ReplaceWordMath(target, expectedPackage, replacement);
        }

        private static Action CaptureSelection(Ppt.DocumentWindow window) {
            var slide = window.View.Slide as Ppt.Slide;
            if (slide == null) throw new InvalidOperationException("Switch PowerPoint to a slide editing view.");
            var selection = window.Selection;
            var type = selection.Type;
            var text = type == Ppt.PpSelectionType.ppSelectionText ? selection.TextRange2 : null;
            var shapes = type == Ppt.PpSelectionType.ppSelectionShapes ? selection.ShapeRange : null;
            var slides = type == Ppt.PpSelectionType.ppSelectionSlides ? selection.SlideRange : null;
            return delegate {
                window.Activate();
                if (((Ppt.Slide)window.View.Slide).SlideID != slide.SlideID) window.View.GotoSlide(slide.SlideIndex);
                try {
                    if (text != null) text.Select();
                    else if (shapes != null) shapes.Select();
                    else if (slides != null) slides.Select();
                    else window.Selection.Unselect();
                } catch (COMException) {
                    // An original text selection inside the replaced math can cease to exist.
                    window.Selection.Unselect();
                }
            };
        }

        public void ReplaceSlideMath(object shape, int slideId, int zoneIndex, string expectedText, int start,
                                     string presentation, string donorPath) {
            var app = (Ppt.Application)application;
            if (app.ActivePresentation.FullName != presentation)
                throw new InvalidOperationException("The active presentation changed.");
            var box = (Ppt.Shape)shape;
            var frame = box.TextFrame2;
            var window = app.ActiveWindow;
            var slide = window.Presentation.Slides.FindBySlideID(slideId);
            Action restoreSelection = CaptureSelection(window);
            float left = box.Left, top = box.Top, width = box.Width, height = box.Height;
            var sample = app.Presentations.Open(donorPath, Office.MsoTriState.msoTrue,
                Office.MsoTriState.msoFalse, Office.MsoTriState.msoFalse);
            try {
                var zone = frame.TextRange.get_MathZones(zoneIndex, 1);
                if (zone == null || zone.Start != start || zone.Text != expectedText)
                    throw new InvalidOperationException("The equation changed. Run formula list again.");
                var source = sample.Slides[1].Shapes[1].TextFrame2.TextRange.get_MathZones(1, 1);
                if (((Ppt.Slide)window.View.Slide).SlideID != slideId) window.View.GotoSlide(slide.SlideIndex);
                string before = frame.TextRange.Text;
                int offset = zone.Start - frame.TextRange.Start;
                string expected = before.Remove(offset, zone.Length).Insert(offset, source.Text);
                app.StartNewUndoEntry();
                try {
                    EquationFormat.ReplacePowerPoint(zone, source, app);
                    if (frame.TextRange.Text != expected)
                        throw new InvalidOperationException("PowerPoint changed text outside the target equation.");
                    // Shape-to-fit-text boxes can shrink on paste, even on a non-visible slide.
                    if (Math.Abs(box.Width - width) > 0.01f) box.Width = width;
                    if (Math.Abs(box.Height - height) > 0.01f) box.Height = height;
                    if (Math.Abs(box.Left - left) > 0.01f) box.Left = left;
                    if (Math.Abs(box.Top - top) > 0.01f) box.Top = top;
                } catch {
                    if (frame.TextRange.Text != before && app.CommandBars.GetEnabledMso("Undo"))
                        app.CommandBars.ExecuteMso("Undo");
                    throw;
                }
            } finally {
                sample.Close();
                restoreSelection();
            }
        }

        public string FormatValue(Office.IRibbonControl control) {
            if (control.Id == "FormulaEditorFont") return family ?? KeepFormat;
            return pointSize.HasValue ? pointSize.Value.ToString(CultureInfo.CurrentCulture) : KeepFormat;
        }

        public void SetFamily(Office.IRibbonControl control, string text) {
            text = (text ?? "").Trim();
            if (text.Length == 0 || text == KeepFormat) family = null;
            else {
                using (var fonts = new System.Drawing.Text.InstalledFontCollection()) {
                    if (!fonts.Families.Any(f => string.Equals(f.Name, text, StringComparison.CurrentCultureIgnoreCase))) {
                        if (ribbon != null) ribbon.InvalidateControl(control.Id);
                        Report(new ArgumentException("本机未安装此字体，请选择或输入已安装的字体名称。"));
                        return;
                    }
                }
                family = text;
            }
        }

        public void SetSize(Office.IRibbonControl control, string text) {
            text = (text ?? "").Trim();
            if (text == "" || text == KeepFormat) { pointSize = null; return; }
            float value;
            if (float.TryParse(text, NumberStyles.AllowDecimalPoint, CultureInfo.CurrentCulture, out value) &&
                value >= 1 && value <= 1638 && value * 2 == Math.Truncate(value * 2)) {
                pointSize = value;
            } else {
                if (ribbon != null) ribbon.InvalidateControl(control.Id);
                Report(new ArgumentException("请输入 1–1638 之间的字号，最小步长为 0.5 磅。"));
            }
        }

        public void ApplyFormat(Office.IRibbonControl control) {
            try {
                if (family == null && !pointSize.HasValue) throw new InvalidOperationException("请先选择字体或字号。");
                if (application is Word.Application) {
                    var selection = ((Word.Application)application).ActiveWindow.Selection.Range;
                    var target = SelectedWordEquation(selection);
                    EquationFormat.ApplyWord(target, family, pointSize);
                    WordLayout.SyncNumber(target);
                } else {
                    Ppt.Shape shape;
                    int index = SelectedZone(((Ppt.Application)application).ActiveWindow.Selection, out shape);
                    EquationFormat.ApplyPowerPoint(shape.TextFrame2.TextRange.get_MathZones(index, 1), family, pointSize);
                }
            } catch (Exception ex) { Report(ex); }
        }

        public void RefreshNumbers(Office.IRibbonControl control) {
            try {
                var document = ((Word.Application)application).ActiveDocument;
                foreach (Word.Range first in document.StoryRanges) {
                    for (Word.Range story = first; story != null; story = story.NextStoryRange) {
                        WordLayout.RefreshNumbers(story);
                    }
                }
            } catch (Exception ex) { Report(ex); }
        }

        private static string cachedDesktopKey;

        [DllImport("user32.dll")] private static extern IntPtr GetThreadDesktop(uint threadId);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
        [DllImport("user32.dll")] private static extern IntPtr GetProcessWindowStation();
        [DllImport("user32.dll", EntryPoint = "GetUserObjectInformationW", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool GetUserObjectInformation(IntPtr obj, int index, [Out] char[] info, int length, out int needed);

        private static string UserObjectName(IntPtr handle) {
            if (handle == IntPtr.Zero) return "unknown";
            var buffer = new char[256];
            int needed;
            if (!GetUserObjectInformation(handle, 2, buffer, buffer.Length * 2, out needed)) return "unknown";
            string name = new string(buffer).TrimEnd('\0');
            int nul = name.IndexOf('\0');
            if (nul >= 0) name = name.Substring(0, nul);
            return name.Length == 0 ? "unknown" : name;
        }

        // Session + window station + desktop of the Office UI thread. Must equal formula_editor.ribbon.desktop_key(),
        // so Office only ever talks to an editor host that can show its window on the user's own screen.
        private static string CurrentDesktopKey() {
            if (cachedDesktopKey != null) return cachedDesktopKey;
            string raw = Process.GetCurrentProcess().SessionId.ToString(CultureInfo.InvariantCulture) + "-" +
                UserObjectName(GetProcessWindowStation()) + "-" + UserObjectName(GetThreadDesktop(GetCurrentThreadId()));
            cachedDesktopKey = System.Text.RegularExpressions.Regex.Replace(raw, "[^A-Za-z0-9_-]", "_");
            return cachedDesktopKey;
        }

        private static string DaemonStatePath(string desktop) {
            return Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "Formula Editor", "ribbon-host-" + desktop + ".json");
        }

        private static System.Collections.Generic.Dictionary<string, object> ReadDaemonState(string desktop) {
            try {
                string path = DaemonStatePath(desktop);
                if (!File.Exists(path)) return null;
                return new JavaScriptSerializer().Deserialize<System.Collections.Generic.Dictionary<string, object>>(
                    File.ReadAllText(path, Encoding.UTF8));
            } catch { return null; }
        }

        private static bool IsDaemonStale(System.Collections.Generic.Dictionary<string, object> info, string root) {
            try {
                int pid = Convert.ToInt32(info["pid"]);
                string dRoot = info.ContainsKey("root") ? Convert.ToString(info["root"]) : "";
                if (!string.Equals(Path.GetFullPath(dRoot), Path.GetFullPath(root), StringComparison.OrdinalIgnoreCase))
                    return true;
                DateTime startedUtc;
                using (var p = Process.GetProcessById(pid)) {
                    if (p.HasExited) return true;
                    startedUtc = p.StartTime.ToUniversalTime();
                }
                string[] watched = {
                    Path.Combine(root, @"formula_editor\ribbon.py"),
                    Path.Combine(root, @"formula_editor\server.py"),
                    Path.Combine(root, @"formula_editor\word.py"),
                    Path.Combine(root, @"formula_editor\static\index.html"),
                };
                foreach (string file in watched) {
                    if (File.Exists(file) && File.GetLastWriteTimeUtc(file) > startedUtc.AddSeconds(1))
                        return true;
                }
                return false;
            } catch { return true; }
        }

        private static string DaemonRequest(string method, int port, string path, string token, string jsonBody, int timeoutMs, out int statusCode) {
            statusCode = 0;
            var req = (HttpWebRequest)WebRequest.Create("http://127.0.0.1:" + port + path);
            req.Method = method;
            req.Proxy = null;
            req.KeepAlive = false;
            req.Timeout = timeoutMs;
            req.ReadWriteTimeout = timeoutMs;
            req.Headers["X-Ribbon-Token"] = token ?? "";
            req.Headers["X-Formula-Editor"] = "1";
            if (jsonBody != null) {
                byte[] bytes = Encoding.UTF8.GetBytes(jsonBody);
                req.ContentType = "application/json; charset=utf-8";
                req.ContentLength = bytes.Length;
                using (var stream = req.GetRequestStream()) stream.Write(bytes, 0, bytes.Length);
            }
            try {
                using (var resp = (HttpWebResponse)req.GetResponse()) {
                    statusCode = (int)resp.StatusCode;
                    using (var reader = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                        return reader.ReadToEnd();
                }
            } catch (WebException ex) {
                var resp = ex.Response as HttpWebResponse;
                if (resp != null) {
                    statusCode = (int)resp.StatusCode;
                    using (resp)
                    using (var reader = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                        return reader.ReadToEnd();
                }
                return null;
            }
        }

        private static bool PingDaemon(System.Collections.Generic.Dictionary<string, object> info, string desktop, out bool busy) {
            busy = false;
            if (info == null) return false;
            try {
                int port = Convert.ToInt32(info["port"]);
                string token = Convert.ToString(info["token"]);
                int code;
                string body = DaemonRequest("GET", port, "/api/daemon/ping", token, null, 450, out code);
                if (code != 200 || string.IsNullOrEmpty(body)) return false;
                var data = new JavaScriptSerializer().Deserialize<System.Collections.Generic.Dictionary<string, object>>(body);
                if (data == null || !Convert.ToBoolean(data["ok"])) return false;
                // Never reuse a host that lives on another desktop: its window would be invisible here.
                if (!data.ContainsKey("desktop") || Convert.ToString(data["desktop"]) != desktop) return false;
                busy = data.ContainsKey("busy") && Convert.ToBoolean(data["busy"]);
                return true;
            } catch { return false; }
        }

        private static void SpawnDaemonProcess(string root) {
            string pythonw = Path.Combine(root, @".venv\Scripts\pythonw.exe");
            if (!File.Exists(pythonw)) return;
            var start = new ProcessStartInfo(pythonw, "-m formula_editor.ribbon --daemon") {
                WorkingDirectory = root,
                UseShellExecute = false,
                CreateNoWindow = true,
            };
            start.EnvironmentVariables["PYTHONUTF8"] = "1";
            using (Process.Start(start)) { }
        }

        private static void ShutdownDaemon(System.Collections.Generic.Dictionary<string, object> info) {
            try {
                int code;
                DaemonRequest("POST", Convert.ToInt32(info["port"]), "/api/daemon/shutdown",
                    Convert.ToString(info["token"]), "{}", 800, out code);
            } catch { }
        }

        private void PrewarmDaemonAsync() {
            string root, desktop;
            try { root = ProjectRoot; desktop = CurrentDesktopKey(); } catch { return; }
            ThreadPool.QueueUserWorkItem(delegate {
                try {
                    var info = ReadDaemonState(desktop);
                    bool busy;
                    if (info != null && PingDaemon(info, desktop, out busy)) {
                        if (busy || !IsDaemonStale(info, root)) return;
                        ShutdownDaemon(info);
                        Thread.Sleep(250);
                    }
                    SpawnDaemonProcess(root);
                } catch { }
            });
        }

        // Runs on a worker thread: the Office UI thread keeps pumping messages while a cold host boots.
        private static bool TryOpenViaDaemon(string root, string desktop, string folder, string host, string mode,
                                             string layout, IntPtr ownerHwnd, out int daemonPid) {
            daemonPid = 0;
            var info = ReadDaemonState(desktop);
            bool busy = false;
            bool alive = info != null && PingDaemon(info, desktop, out busy);
            if (alive && !busy && IsDaemonStale(info, root)) {
                ShutdownDaemon(info);
                Thread.Sleep(250);
                alive = false;
            }
            if (!alive) {
                SpawnDaemonProcess(root);
                var deadline = DateTime.UtcNow.AddSeconds(10);
                while (DateTime.UtcNow < deadline) {
                    Thread.Sleep(60);
                    info = ReadDaemonState(desktop);
                    if (info != null && PingDaemon(info, desktop, out busy)) {
                        alive = true;
                        break;
                    }
                }
            }
            if (!alive || info == null) return false;
            int port = Convert.ToInt32(info["port"]);
            string token = Convert.ToString(info["token"]);
            string payload = new JavaScriptSerializer().Serialize(new {
                folder = folder,
                host = host,
                mode = mode,
                layout = layout ?? "",
                owner = ownerHwnd.ToInt64(),
            });
            int statusCode;
            string body = DaemonRequest("POST", port, "/api/daemon/open", token, payload, 15000, out statusCode);
            if (statusCode == 200) {
                daemonPid = Convert.ToInt32(info["pid"]);
                return true;
            }
            if (statusCode == 400 && !string.IsNullOrEmpty(body)) {
                string msg = null;
                try {
                    var parsed = new JavaScriptSerializer().Deserialize<System.Collections.Generic.Dictionary<string, object>>(body);
                    if (parsed != null && parsed.ContainsKey("error")) msg = Convert.ToString(parsed["error"]);
                } catch { }
                if (!string.IsNullOrEmpty(msg)) throw new InvalidOperationException(msg);
            }
            return false;
        }

        private sealed class OpenOutcome {
            public bool Ok;
            public int Pid;
            public Exception Error;
        }

        private sealed class OpenBox {
            private OpenOutcome outcome;
            public OpenOutcome Outcome {
                get { return Volatile.Read(ref outcome); }
                set { Volatile.Write(ref outcome, value); }
            }
        }

        private void Open(bool edit, string layout) {
            if (sessionActive || editor != null) return;
            try {
                sessionActive = true;
                bool isWord = application is Word.Application;
                suffix = isWord ? ".docx" : ".pptx";
                folder = Path.Combine(Path.GetTempPath(), "FormulaEditor-" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(folder);
                if (isWord) PrepareWord((Word.Application)application, edit, layout);
                else PreparePresentation((Ppt.Application)application, edit);
                owner = GetAncestor(owner, 2); // GA_ROOT: the document frame, including PowerPoint SDI windows.
                string root = ProjectRoot;
                string desktop = CurrentDesktopKey();
                string hostName = isWord ? "word" : "powerpoint";
                string modeName = edit ? "edit" : "insert";
                string sessionFolder = folder;
                IntPtr ownerHwnd = owner;
                var box = new OpenBox();

                EnableWindow(owner, false);
                ThreadPool.QueueUserWorkItem(delegate {
                    var outcome = new OpenOutcome();
                    try {
                        int pid;
                        outcome.Ok = TryOpenViaDaemon(root, desktop, sessionFolder, hostName, modeName, layout, ownerHwnd, out pid);
                        outcome.Pid = pid;
                    } catch (Exception ex) { outcome.Error = ex; }
                    box.Outcome = outcome;
                });

                string donePath = Path.Combine(sessionFolder, "done.json");
                string errPath = Path.Combine(sessionFolder, "error.txt");
                bool resolved = false;
                timer = new System.Windows.Forms.Timer { Interval = 30 };
                timer.Tick += delegate {
                    if (folder != sessionFolder) return;
                    try {
                        if (!resolved) {
                            var outcome = box.Outcome;
                            if (outcome == null) return;
                            resolved = true;
                            if (outcome.Error != null) { Finish(false); Report(outcome.Error); return; }
                            if (outcome.Ok) {
                                activeDaemonPid = outcome.Pid;
                                try { daemonProcess = Process.GetProcessById(outcome.Pid); } catch { daemonProcess = null; }
                            } else {
                                // Warm host unavailable: fall back to a dedicated per-command editor window.
                                var start = new ProcessStartInfo(Path.Combine(root, @".venv\Scripts\pythonw.exe"));
                                start.WorkingDirectory = root;
                                start.Arguments = "-m formula_editor.ribbon \"" + sessionFolder + "\" " +
                                    hostName + " " + modeName + " " + ownerHwnd.ToInt64() +
                                    (string.IsNullOrEmpty(layout) ? "" : " --layout " + layout);
                                start.UseShellExecute = false;
                                start.CreateNoWindow = true;
                                start.EnvironmentVariables["PYTHONUTF8"] = "1";
                                editor = Process.Start(start);
                            }
                            return;
                        }
                        if (editor != null) {
                            if (editor.HasExited) Finish(true);
                            return;
                        }
                        if (File.Exists(donePath) || File.Exists(errPath)) { Finish(true); return; }
                        bool dead;
                        try { dead = daemonProcess == null || daemonProcess.HasExited; } catch { dead = true; }
                        if (dead) Finish(true);
                    } catch (Exception ex) {
                        Finish(false);
                        Report(ex);
                    }
                };
                timer.Start();
            } catch (Exception ex) {
                Finish(false);
                Report(ex);
            }
        }

        private static Word.Range SelectedWordEquation(Word.Range target) {
            Word.OMaths candidates = target.OMaths;
            if (candidates.Count == 0) candidates = target.Paragraphs.First.Range.OMaths;
            Word.Range hit = null;
            foreach (Word.OMath math in candidates) {
                Word.Range range = math.Range;
                bool inside = target.Start == target.End
                    ? range.Start <= target.Start && target.Start <= range.End
                    : range.Start < target.End && target.Start < range.End;
                if (!inside) continue;
                if (hit != null) throw new InvalidOperationException("请只选择一个公式。");
                hit = range.Duplicate;
            }
            if (hit == null) hit = WordLayout.EquationAtNumber(target);
            if (hit == null) throw new InvalidOperationException("请选中 Word 原生公式，或将光标放入公式或它的右侧编号。");
            return hit;
        }

        private void PrepareWord(Word.Application app, bool edit, string layout) {
            Word.Window window = app.ActiveWindow;
            owner = new IntPtr(window.Hwnd);
            Word.Range target = window.Selection.Range.Duplicate;
            if (edit) {
                target = SelectedWordEquation(target);
                File.WriteAllText(Path.Combine(folder, "selection.xml"), target.WordOpenXML, new UTF8Encoding(false));
            } else { target.Collapse(Word.WdCollapseDirection.wdCollapseEnd); }
            var initial = new EditorStyle { font = edit ? EquationFormat.GetWordFamily(target, true) : family,
                fontSize = edit ? EquationFormat.GetWordSize(target) : pointSize,
                layout = edit ? "" : layout };
            if (edit && string.IsNullOrEmpty(initial.font)) initial.preserveFont = EquationFormat.GetWordFamily(target);
            initial.WriteContext(folder);
            string previous = target.Text;
            commit = delegate(string path, EditorStyle chosen) {
                if (edit && target.Text != previous) throw new InvalidOperationException("原公式已经改变，请重新选择后编辑。");
                if (edit && !chosen.replace) {
                    var style = chosen.ChangesFrom(initial);
                    EquationFormat.ApplyWord(target, style.font, style.fontSize);
                    WordLayout.SyncNumber(target);
                    return;
                }
                Word.Document donor = app.Documents.Open(path, ReadOnly: true, AddToRecentFiles: false, Visible: false);
                try {
                    if (edit) {
                        target.FormattedText = donor.OMaths[1].Range.FormattedText;
                        WordLayout.SyncNumber(target);
                    } else {
                        WordLayout.Insert(app, target, donor.OMaths[1].Range, layout, headingChapter, chapterSep);
                    }
                }
                finally { ((Word._Document)donor).Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
            };
        }

        private static int SelectedZone(Ppt.Selection selection, out Ppt.Shape shape) {
            if ((selection.Type != Ppt.PpSelectionType.ppSelectionShapes &&
                 selection.Type != Ppt.PpSelectionType.ppSelectionText) || selection.ShapeRange.Count != 1)
                throw new InvalidOperationException("请选择一个含原生公式的文本框，或在公式内放置光标。");
            shape = selection.ShapeRange[1];
            if (shape.HasTextFrame != Office.MsoTriState.msoTrue)
                throw new InvalidOperationException("该对象没有可编辑的 Office 原生公式。");
            Office.TextRange2 text = shape.TextFrame2.TextRange;
            Office.TextRange2 selected = selection.Type == Ppt.PpSelectionType.ppSelectionText ? selection.TextRange2 : null;
            int hit = 0;
            for (int index = 1; ; index++) {
                Office.TextRange2 zone;
                try { zone = text.get_MathZones(index, 1); }
                catch (ArgumentException) { break; }
                catch (COMException) { break; }
                if (zone == null || zone.Length == 0) break;
                int end = zone.Start + zone.Length;
                if (selected != null) {
                    bool inside = selected.Length == 0 ? zone.Start <= selected.Start && selected.Start <= end
                        : zone.Start < selected.Start + selected.Length && selected.Start < end;
                    if (!inside) continue;
                }
                if (hit != 0) throw new InvalidOperationException("选区中有多个公式，请点入要编辑的公式。");
                hit = index;
            }
            if (hit == 0) throw new InvalidOperationException("选区中没有 Office 原生公式。");
            return hit;
        }

        private void PreparePresentation(Ppt.Application app, bool edit) {
            Ppt.DocumentWindow window = app.ActiveWindow;
            owner = new IntPtr(window.HWND);
            Ppt.Slide slide = (Ppt.Slide)window.View.Slide;
            Ppt.Shape shape = null;
            int zoneIndex = edit ? SelectedZone(window.Selection, out shape) : 0;
            string previous = "";
            var initial = new EditorStyle { font = family, fontSize = pointSize };
            if (edit) {
                Office.TextRange2 target = shape.TextFrame2.TextRange.get_MathZones(zoneIndex, 1);
                initial.font = EquationFormat.GetPowerPointFamily(target, true);
                if (string.IsNullOrEmpty(initial.font)) initial.preserveFont = EquationFormat.GetPowerPointFamily(target);
                initial.fontSize = EquationFormat.ValidSize(target.Font.Size);
                previous = target.Text;
                // Capture the unsaved native content by ID. Copying a math zone through
                // the clipboard can return the previous item or only its plain text.
                window.Presentation.SaveCopyAs(Path.Combine(folder, "selection.pptx"),
                    Ppt.PpSaveAsFileType.ppSaveAsOpenXMLPresentation);
                var address = new { slide = slide.SlideIndex, shape = shape.Id, zone = zoneIndex };
                File.WriteAllText(Path.Combine(folder, "selection-index.json"),
                    new JavaScriptSerializer().Serialize(address), new UTF8Encoding(false));
            }
            initial.WriteContext(folder);
            commit = delegate(string path, EditorStyle chosen) {
                var target = edit ? shape.TextFrame2.TextRange.get_MathZones(zoneIndex, 1) : null;
                if (edit && target.Text != previous) throw new InvalidOperationException("原公式已经改变，请重新选择后编辑。");
                if (edit && !chosen.replace) {
                    var style = chosen.ChangesFrom(initial);
                    EquationFormat.ApplyPowerPoint(target, style.font, style.fontSize);
                    return;
                }
                var donor = app.Presentations.Open(path, Office.MsoTriState.msoTrue,
                    Office.MsoTriState.msoFalse, Office.MsoTriState.msoFalse);
                try {
                    Ppt.Shape source = donor.Slides[1].Shapes[1];
                    if (edit) {
                        EquationFormat.ReplacePowerPoint(target, source.TextFrame2.TextRange.get_MathZones(1, 1), app);
                    } else {
                        source.Copy();
                        slide.Shapes.Paste();
                    }
                } finally { donor.Close(); }
            };
        }

        private void Finish(bool apply) {
            if (timer != null) { timer.Stop(); timer.Dispose(); timer = null; }
            // The editor has closed. PowerPoint's native Paste command needs its document window enabled.
            if (owner != IntPtr.Zero && IsWindow(owner)) EnableWindow(owner, true);
            Exception failure = null;
            try {
                if (apply) {
                    string errorFile = Path.Combine(folder, "error.txt");
                    if (File.Exists(errorFile)) throw new InvalidOperationException(File.ReadAllText(errorFile));
                    if (editor != null && editor.ExitCode != 0) throw new InvalidOperationException("编辑器启动或运行失败。请检查项目的 Python 环境和 WebView2 Runtime。");
                    string result = Path.Combine(folder, "result" + suffix);
                    string decision = Path.Combine(folder, "apply.json");
                    if (File.Exists(decision)) commit(result, EditorStyle.Read(decision));
                }
            } catch (Exception ex) { failure = ex; }
            finally {
                owner = IntPtr.Zero;
                sessionActive = false;
                activeDaemonPid = 0;
                if (daemonProcess != null) { daemonProcess.Dispose(); daemonProcess = null; }
                if (editor != null) { editor.Dispose(); editor = null; }
                commit = null;
                if (folder != null) {
                    try { Directory.Delete(folder, true); } catch (IOException) {}
                    folder = null;
                }
            }
            if (failure != null) Report(failure);
        }

        private static void Report(Exception error) {
            try {
                string log = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Formula Editor");
                Directory.CreateDirectory(log);
                File.WriteAllText(Path.Combine(log, "ribbon-error.log"),
                    DateTime.Now.ToString("s") + Environment.NewLine + error.ToString());
            } catch (IOException) {}
            MessageBox.Show(error.Message, "Formula Editor", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}
