using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace FormulaEditor {
    internal static class WordLayout {
        private const string EquationSequence = "Equation";
        private const string ChapterSequence = "Chapter";
        private static readonly Regex LabelPattern = new Regex(
            @"^(?:\(\s*\d+(?:[.\-–]\d+)*[a-zA-Z]?\s*\)|（\s*\d+(?:[.\-–]\d+)*[a-zA-Z]?\s*）)$");
        private static readonly Regex ResetNumberPattern = new Regex(@"\\r\s*(\d+)", RegexOptions.IgnoreCase);
        private static readonly Regex StyleRefErrorPattern = new Regex(
            @"(?:Error!\s*No text of specified style|错误!\s*文档中没有指定样式)", RegexOptions.IgnoreCase);

        internal static string Insert(Word.Application app, Word.Range target, Word.Range donor, string layout,
                                      bool headingChapter = false, string chapterSep = ".",
                                      int? explicitChapter = null, string preferredBookmark = null) {
            if (layout != "inline" && layout != "display" && layout != "numbered" && layout != "chapter")
                throw new ArgumentException("未知的 Word 公式布局。", "layout");

            Word.Range point = target.Duplicate;
            point.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            // A selection of the entire story can end beyond its final paragraph mark.
            int position = Math.Min(point.Start, point.StoryLength - 1);
            point.SetRange(position, position);
            Word.Range paragraph = point.Paragraphs.First.Range;
            Word.Document document = point.Document;
            Word.Range formatted = donor.FormattedText;
            Word.UndoRecord undo = app.UndoRecord;
            bool ownsRecord = !undo.IsRecordingCustomRecord;
            bool changed = false;
            bool completed = false;
            string createdBookmark = null;
            undo.StartCustomRecord("插入公式");
            try {
                if (layout == "numbered" || layout == "chapter") {
                    float columnWidth = UnequalColumnWidth(point);
                    int? resetChapterVal = null;
                    if (layout == "chapter" && !headingChapter) {
                        int prevChapter = ChapterBeforePosition(document, point.Start);
                        if (explicitChapter.HasValue) {
                            if (prevChapter != explicitChapter.Value) resetChapterVal = explicitChapter.Value;
                        } else if (prevChapter == 0) {
                            resetChapterVal = 1;
                        }
                    }
                    IncludeParagraphMark(point, paragraph);
                    Word.Table table = point.Tables.Add(point, 1, 3,
                        Word.WdDefaultTableBehavior.wdWord9TableBehavior, Word.WdAutoFitBehavior.wdAutoFitWindow);
                    changed = true;
                    createdBookmark = FillNumberedTable(
                        table, formatted, columnWidth, layout == "chapter", headingChapter,
                        string.IsNullOrEmpty(chapterSep) ? "." : chapterSep,
                        resetChapterVal, preferredBookmark);
                    if (resetChapterVal.HasValue) {
                        StripDisplacedSameChapterReset(document, table.Range.End, resetChapterVal.Value);
                    }
                    RefreshDocumentFields(document);
                } else {
                    if (layout == "display") {
                        // Structured math can own both of its range boundaries. Create the
                        // paragraph first so a separator is never written inside the math.
                        string before = position > paragraph.Start ? "\r" : "";
                        string after = position < paragraph.End - 1 ? "\r" : "";
                        if (before.Length + after.Length > 0) {
                            point.Text = before + after;
                            changed = true;
                            point.SetRange(position + before.Length, position + before.Length);
                        }
                    }
                    point.FormattedText = formatted;
                    changed = true;
                    Word.OMath math = point.OMaths[1];
                    if (layout == "display") CenterDisplay(math);
                    else if (math.Type != Word.WdOMathType.wdOMathInline) math.Type = Word.WdOMathType.wdOMathInline;
                }
                completed = true;
                return createdBookmark;
            } finally {
                undo.EndCustomRecord();
                if (!completed && changed && ownsRecord) document.Undo();
            }
        }

        private static int ChapterBeforePosition(Word.Document document, int position) {
            if (position <= 0) return 0;
            int chapter = 0;
            Word.Range before = document.Range(0, position);
            foreach (Word.Field field in before.Fields) {
                if (!IsChapterSequence(field)) continue;
                string code = field.Code.Text ?? "";
                Match reset = ResetNumberPattern.Match(code);
                if (reset.Success) {
                    chapter = int.Parse(reset.Groups[1].Value);
                } else if (!Regex.IsMatch(code, @"\\c(?![A-Za-z])", RegexOptions.IgnoreCase)) {
                    chapter++;
                }
            }
            return chapter;
        }

        private static void StripDisplacedSameChapterReset(Word.Document document, int afterPosition, int chapterValue) {
            // If an existing equation right after this newly inserted chapter start carries
            // a redundant hidden (SEQ Chapter \r N \h + SEQ Equation \r 0 \h), delete both
            // so the displaced equation becomes (N.2) instead of repeating (N.1).
            Word.Range after = document.Range(Math.Min(afterPosition, document.Content.End), document.Content.End);
            Word.Field prevChap = null;
            foreach (Word.Field field in after.Fields) {
                if (IsChapterSequence(field)) {
                    string code = field.Code.Text ?? "";
                    Match reset = ResetNumberPattern.Match(code);
                    if (IsHiddenField(field) && reset.Success && int.Parse(reset.Groups[1].Value) == chapterValue) {
                        prevChap = field;
                        continue;
                    }
                    // Stop if another non-matching chapter break appears first.
                    if (!Regex.IsMatch(code, @"\\c(?![A-Za-z])", RegexOptions.IgnoreCase)) return;
                } else if (prevChap != null && IsEquationNumber(field)) {
                    string code = field.Code.Text ?? "";
                    Match reset = ResetNumberPattern.Match(code);
                    if (IsHiddenField(field) && reset.Success && int.Parse(reset.Groups[1].Value) == 0) {
                        field.Delete();
                        prevChap.Delete();
                    }
                    return;
                }
            }
        }

        private static string AllocateBookmark(Word.Document document, string preferred = null) {
            if (!string.IsNullOrWhiteSpace(preferred)) {
                string clean = Regex.Replace(preferred.Trim(), @"[^A-Za-z0-9_]", "_");
                if (clean.Length > 0 && !char.IsLetter(clean[0])) clean = "EQ_" + clean;
                if (clean.Length > 40) clean = clean.Substring(0, 40);
                if (!string.IsNullOrEmpty(clean) && !document.Bookmarks.Exists(clean)) return clean;
            }
            int i = 1;
            while (document.Bookmarks.Exists("EQ_" + i)) i++;
            return "EQ_" + i;
        }

        // Reuse an ordinary line ending at the insertion point. Keep structural marks
        // (cell ends, section breaks, and the paragraph that separates an existing table).
        private static void IncludeParagraphMark(Word.Range point, Word.Range paragraph) {
            if (point.Start != paragraph.End - 1 || paragraph.End >= point.StoryLength) return;
            Word.Range mark = paragraph.Duplicate;
            mark.Start = point.Start;
            if (mark.Text != "\r") return;
            Word.Range next = paragraph.Duplicate;
            next.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            if (next.Tables.Count > 0 && next.Cells[1].Range.Start == next.Start) return;
            point.End = paragraph.End;
        }

        private static void CenterDisplay(Word.OMath math) {
            if (math.Type != Word.WdOMathType.wdOMathDisplay) math.Type = Word.WdOMathType.wdOMathDisplay;
            Word.Range range = math.Range;
            if (range.ListFormat.ListType != Word.WdListType.wdListNoNumbering)
                range.ListFormat.RemoveNumbers(Word.WdNumberType.wdNumberParagraph);
            range.ParagraphFormat.FirstLineIndent = 0;
            range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            math.Justification = Word.WdOMathJc.wdOMathJcCenter;
        }

        // Word bases a percentage table on the first newspaper column even when
        // the cursor is in a differently sized column. Match the actual text boundary.
        private static float UnequalColumnWidth(Word.Range point) {
            if (point.StoryType != Word.WdStoryType.wdMainTextStory || point.Tables.Count != 0) return 0;
            Word.PageSetup setup = point.Sections[1].PageSetup;
            Word.TextColumns columns = setup.TextColumns;
            if (columns.Count < 2 || columns.EvenlySpaced != 0) return 0;
            float x = Convert.ToSingle(point.get_Information(Word.WdInformation.wdHorizontalPositionRelativeToPage));
            float textX = Convert.ToSingle(point.get_Information(Word.WdInformation.wdHorizontalPositionRelativeToTextBoundary));
            if (x < 0 || textX < 0) return 0;
            int page = Convert.ToInt32(point.get_Information(Word.WdInformation.wdActiveEndPageNumber));
            bool mirrored = setup.MirrorMargins != 0 && page % 2 == 0;
            float left = mirrored ? setup.RightMargin : setup.LeftMargin;
            if (!mirrored && setup.GutterPos == Word.WdGutterStyle.wdGutterPosLeft) left += setup.Gutter;
            float nearest = Single.MaxValue;
            float width = 0;
            for (int i = 1; i <= columns.Count; i++) {
                Word.TextColumn column = columns[i];
                float distance = Math.Abs(x - textX - left);
                if (distance < nearest) { nearest = distance; width = column.Width; }
                if (i < columns.Count) left += column.Width + column.SpaceAfter;
            }
            return width;
        }

        private static string FillNumberedTable(Word.Table table, Word.Range formatted, float columnWidth,
                                                bool chapterNumbered, bool headingChapter, string sep,
                                                int? resetChapterVal, string preferredBookmark) {
            object style = Word.WdBuiltinStyle.wdStyleNormalTable;
            table.set_Style(ref style);
            table.Borders.Enable = 0;
            table.TopPadding = table.BottomPadding = table.LeftPadding = table.RightPadding = 0;
            table.Rows.AllowBreakAcrossPages = 0;
            table.Rows.Alignment = columnWidth > 0 ? Word.WdRowAlignment.wdAlignRowLeft : Word.WdRowAlignment.wdAlignRowCenter;
            table.Range.Cells.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter;
            table.AllowAutoFit = false;
            float gridWidth = columnWidth;
            if (table.NestingLevel > 1) {
                foreach (Word.Column column in table.Columns) gridWidth += column.Width;
            }
            Word.WdPreferredWidthType unit = columnWidth > 0
                ? Word.WdPreferredWidthType.wdPreferredWidthPoints : Word.WdPreferredWidthType.wdPreferredWidthPercent;
            for (int i = 1; i <= 3; i++) {
                Word.Column column = table.Columns[i];
                float percent = i == 2 ? 75 : 12.5f;
                // Nested Word tables also need the actual grid set for the current layout.
                if (gridWidth > 0) column.SetWidth(gridWidth * percent / 100, Word.WdRulerStyle.wdAdjustNone);
                column.PreferredWidthType = unit;
                column.PreferredWidth = columnWidth > 0 ? columnWidth * percent / 100 : percent;
            }
            table.PreferredWidthType = unit;
            table.PreferredWidth = columnWidth > 0 ? columnWidth : 100;
            if (columnWidth > 0) table.Rows.SetLeftIndent(0, Word.WdRulerStyle.wdAdjustNone);

            Word.Range formula = table.Cell(1, 2).Range;
            formula.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            formula.FormattedText = formatted;
            CenterDisplay(formula.OMaths[1]);

            Word.Range cell = table.Cell(1, 3).Range;
            Word.Range cursor = cell.Duplicate;
            cursor.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            cursor.ParagraphFormat.FirstLineIndent = 0;
            cursor.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphRight;

            if (resetChapterVal.HasValue) {
                cursor.Fields.Add(cursor, Word.WdFieldType.wdFieldSequence, ChapterSequence + @" \r " + resetChapterVal.Value + @" \h", false);
                cursor = table.Cell(1, 3).Range;
                cursor.End -= 1;
                cursor.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                cursor.Fields.Add(cursor, Word.WdFieldType.wdFieldSequence, EquationSequence + @" \r 0 \h", false);
                cursor = table.Cell(1, 3).Range;
                cursor.End -= 1;
                cursor.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            }

            int bmStart = cursor.Start;
            cursor.Text = "(";
            cursor.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            if (chapterNumbered) {
                if (headingChapter) {
                    cursor.Fields.Add(cursor, Word.WdFieldType.wdFieldStyleRef, @"1 \s", true);
                } else {
                    cursor.Fields.Add(cursor, Word.WdFieldType.wdFieldSequence, ChapterSequence + @" \c \* ARABIC", true);
                }
                cursor = table.Cell(1, 3).Range;
                cursor.End -= 1;
                cursor.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                cursor.Text = sep;
                cursor.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                string eqInstr = headingChapter ? EquationSequence + @" \* ARABIC \s 1" : EquationSequence + @" \* ARABIC";
                cursor.Fields.Add(cursor, Word.WdFieldType.wdFieldSequence, eqInstr, true);
            } else {
                cursor.Fields.Add(cursor, Word.WdFieldType.wdFieldSequence, EquationSequence + @" \* ARABIC", true);
            }
            cursor = table.Cell(1, 3).Range;
            cursor.End -= 1;
            cursor.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            cursor.Text = ")";

            Word.Range bmRange = table.Cell(1, 3).Range;
            bmRange.SetRange(bmStart, bmRange.End - 1);
            string bookmark = AllocateBookmark(table.Range.Document, preferredBookmark);
            object bmObj = bmRange;
            table.Range.Document.Bookmarks.Add(bookmark, ref bmObj);
            return bookmark;
        }

        private static bool IsEquationNumber(Word.Field field) {
            if (field.Type != Word.WdFieldType.wdFieldSequence) return false;
            string[] parts = field.Code.Text.Split((char[])null, StringSplitOptions.RemoveEmptyEntries);
            return parts.Length >= 2 && String.Equals(parts[1].Trim('"'), EquationSequence, StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsChapterSequence(Word.Field field) {
            if (field.Type != Word.WdFieldType.wdFieldSequence) return false;
            string[] parts = field.Code.Text.Split((char[])null, StringSplitOptions.RemoveEmptyEntries);
            return parts.Length >= 2 && String.Equals(parts[1].Trim('"'), ChapterSequence, StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsChapterField(Word.Field field) {
            return field.Type == Word.WdFieldType.wdFieldStyleRef || IsChapterSequence(field);
        }

        private static bool IsHiddenField(Word.Field field) {
            return Regex.IsMatch(field.Code.Text ?? "", @"\\h(?![A-Za-z])", RegexOptions.IgnoreCase);
        }

        private static bool IsNumberLabel(Word.Range right) {
            right.TextRetrievalMode.IncludeFieldCodes = false;
            string label = right.Text.TrimEnd('\r', '\a').Trim();
            if (right.Fields.Count == 0)
                return LabelPattern.IsMatch(label);
            bool hasVisibleEq = false;
            bool hasStyleRef = false;
            int visibleCount = 0;
            Word.Field singleVisibleEq = null;
            foreach (Word.Field field in right.Fields) {
                if (!IsEquationNumber(field) && !IsChapterField(field)) return false;
                if (field.Type == Word.WdFieldType.wdFieldStyleRef) hasStyleRef = true;
                if (!IsHiddenField(field)) {
                    visibleCount++;
                    if (IsEquationNumber(field)) {
                        hasVisibleEq = true;
                        singleVisibleEq = field;
                    }
                }
            }
            if (!hasVisibleEq) return false;
            if (visibleCount == 1 && singleVisibleEq != null) {
                string result = singleVisibleEq.Result.Text.Trim();
                return label == "(" + result + ")" || label == "（" + result + "）";
            }
            // Tolerate STYLEREF missing-heading error text so formatting/sync still recognizes the row.
            if (hasStyleRef && StyleRefErrorPattern.IsMatch(label)) return true;
            return LabelPattern.IsMatch(label);
        }

        // Match the generated row itself so this also works with existing documents
        // and adjacent equation tables that Word has joined into a single table.
        private static bool NumberedRow(Word.Range location, int column, out Word.Range equation, out Word.Range number) {
            equation = number = null;
            if (!Convert.ToBoolean(location.get_Information(Word.WdInformation.wdWithInTable))) return false;
            try {
                Word.Cell cell = location.Cells[1];
                if (location.Start < cell.Range.Start || location.End > cell.Range.End) return false;
                Word.Cells cells = cell.Row.Cells;
                if (cells.Count != 2 && cells.Count != 3) return false;
                if (cell.ColumnIndex != cells.Count - (column == 2 ? 1 : 0)) return false;
                if (cells.Count == 3 && cells[1].Range.Text.Trim('\r', '\a', ' ', '\t').Length != 0) return false;
                Word.Range right = cells[cells.Count].Range.Duplicate;
                if (!IsNumberLabel(right)) return false;
                Word.OMaths maths = cells[cells.Count - 1].Range.OMaths;
                if (maths.Count != 1) return false;
                equation = maths[1].Range;
                right.End -= 1;
                number = right;
                return true;
            } catch (COMException) {
                // Word does not expose ordinary row cells for vertically merged tables.
                return false;
            }
        }

        private static bool TabNumberSuffix(Word.Range equation, out Word.Range number) {
            number = null;
            Word.Range suffix = equation.Paragraphs.Last.Range.Duplicate;
            if (suffix.End <= equation.End + 1) return false;
            suffix.SetRange(equation.End, suffix.End - 1);
            if (!(suffix.Text ?? "").StartsWith("\t") || !IsNumberLabel(suffix)) return false;
            // Strip leading tab from the bookmarkable number range.
            int start = suffix.Start;
            string text = suffix.Text ?? "";
            while (start < suffix.End && text.Length > 0 && text[0] == '\t') {
                start++;
                text = text.Substring(1);
            }
            suffix.SetRange(start, suffix.End);
            number = suffix;
            return true;
        }

        internal static Word.Range EquationAtNumber(Word.Range selection) {
            Word.Range equation, number;
            return NumberedRow(selection, 3, out equation, out number) ? equation : null;
        }

        private static void FormatNumber(Word.Range number, Word.Range equation, string family = null, float? size = null) {
            family = family ?? EquationFormat.GetWordFamily(equation) ?? equation.Document.OMathFontName;
            size = size ?? EquationFormat.GetWordSize(equation);
            var parts = new List<Word.Range> { number };
            foreach (Word.Field field in number.Fields) {
                parts.Add(field.Code);
                parts.Add(field.Result);
            }
            // Font on the instruction is used when Word rebuilds the field result (F9).
            foreach (Word.Range part in parts) {
                Word.Font font = part.Font;
                // SEQ Equation emits western digits and ASCII parentheses. Word rejects
                // Latin-only faces for NameFarEast on Chinese installations.
                if (!String.IsNullOrEmpty(family) && font.NameAscii != family) font.NameAscii = family;
                if (size.HasValue) {
                    if (font.Size != size.Value) font.Size = size.Value;
                    if (font.SizeBi != size.Value) font.SizeBi = size.Value;
                }
            }
        }

        internal static void SyncNumber(Word.Range target, string family = null, float? size = null) {
            Word.Range equation, number;
            if (NumberedRow(target, 2, out equation, out number)) {
                FormatNumber(number, equation, family, size);
                return;
            }
            number = target.Paragraphs.Last.Range.Duplicate;
            if (number.End <= target.End + 1) return;
            number.SetRange(target.End, number.End - 1);
            if ((number.Text ?? "").StartsWith("\t") && IsNumberLabel(number))
                FormatNumber(number, target, family, size);
        }

        internal static void RefreshNumbers(Word.Range story) {
            // Pass 1: update chapter and equation fields and re-sync right-number fonts/sizes.
            foreach (Word.Field field in story.Fields) {
                if (!IsEquationNumber(field) && !IsChapterField(field)) continue;
                if (!field.Locked) field.Update();
                if (IsEquationNumber(field) && !IsHiddenField(field)) {
                    Word.Range equation, number;
                    if (NumberedRow(field.Result, 3, out equation, out number)) FormatNumber(number, equation);
                }
            }
            // Pass 2: update REF cross-references so citations reflect new numbers immediately.
            foreach (Word.Field field in story.Fields) {
                if (field.Type == Word.WdFieldType.wdFieldRef && !field.Locked) field.Update();
            }
        }

        internal static void RefreshDocumentFields(Word.Document document) {
            foreach (Word.Range first in document.StoryRanges) {
                for (Word.Range story = first; story != null; story = story.NextStoryRange) {
                    RefreshNumbers(story);
                }
            }
        }

        internal static void InsertChapterBreak(Word.Application app, int? chapterNumber) {
            Word.Document document = app.ActiveDocument;
            Word.Range point = app.ActiveWindow.Selection.Range.Duplicate;
            point.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            Word.UndoRecord undo = app.UndoRecord;
            undo.StartCustomRecord("插入公式章节分隔");
            try {
                string chapInstr = chapterNumber.HasValue
                    ? ChapterSequence + @" \r " + chapterNumber.Value + @" \h"
                    : ChapterSequence + @" \h";
                Word.Field f1 = point.Fields.Add(point, Word.WdFieldType.wdFieldSequence, chapInstr, false);
                // Place SEQ Equation \r 0 \h strictly AFTER f1's closing delimiter (Result.End + 1),
                // never inside f1.Result (Code.End + 1) where updating f1 would erase it.
                int afterF1 = Math.Min(f1.Result.End + 1, point.StoryLength - 1);
                Word.Range next = point.Duplicate;
                next.SetRange(afterF1, afterF1);
                Word.Field f2 = next.Fields.Add(next, Word.WdFieldType.wdFieldSequence, EquationSequence + @" \r 0 \h", false);
                if (chapterNumber.HasValue) {
                    StripDisplacedSameChapterReset(document, f2.Result.End + 1, chapterNumber.Value);
                }
                RefreshDocumentFields(document);
            } finally {
                undo.EndCustomRecord();
            }
        }

        private sealed class NumberedEntry {
            public string Label;
            public string Preview;
            public string Bookmark;
            public Word.Range NumberRange;
            public override string ToString() {
                string bm = string.IsNullOrEmpty(Bookmark) ? "" : "  [" + Bookmark + "]";
                return Label + "   " + Preview + bm;
            }
        }

        private static List<NumberedEntry> CollectNumberedEquations(Word.Document document) {
            var list = new List<NumberedEntry>();
            foreach (Word.OMath math in document.OMaths) {
                Word.Range eq, num;
                if (!NumberedRow(math.Range, 2, out eq, out num)) {
                    eq = math.Range;
                    if (!TabNumberSuffix(eq, out num)) continue;
                }
                Word.Range probe = num.Duplicate;
                probe.TextRetrievalMode.IncludeFieldCodes = false;
                string label = probe.Text.Trim('\r', '\a', ' ');
                string preview = (eq.Text ?? "").Replace("\r", " ").Replace("\n", " ").Trim();
                if (preview.Length > 42) preview = preview.Substring(0, 42) + "…";
                string bookmark = null;
                foreach (Word.Bookmark bm in num.Bookmarks) {
                    if (!bm.Name.StartsWith("_")) { bookmark = bm.Name; break; }
                }
                list.Add(new NumberedEntry { Label = label, Preview = preview, Bookmark = bookmark, NumberRange = num });
            }
            return list;
        }

        internal static void ShowCrossReferenceDialog(Word.Application app) {
            Word.Document document = app.ActiveDocument;
            var entries = CollectNumberedEquations(document);
            if (entries.Count == 0)
                throw new InvalidOperationException("当前文档中没有检测到右编号公式。请先使用“右编号公式”或“章节编号公式”插入带编号的公式。");

            using (var form = new Form {
                Text = "插入公式交叉引用 · Formula Editor",
                Width = 520, Height = 380,
                StartPosition = FormStartPosition.CenterScreen,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false, MinimizeBox = false,
                Font = new Font("Microsoft YaHei UI", 9.5f),
            }) {
                var hint = new Label {
                    Text = "选择要引用的公式（插入为可点击跳转的 Word REF 域，更新编号时自动同步）：",
                    Left = 14, Top = 12, Width = 475, Height = 24,
                };
                var box = new ListBox { Left = 14, Top = 40, Width = 475, Height = 210 };
                foreach (var entry in entries) box.Items.Add(entry);
                box.SelectedIndex = 0;

                var lblPrefix = new Label { Text = "引用前缀（可选）：", Left = 14, Top = 264, Width = 125, Height = 24 };
                var prefixBox = new ComboBox { Left = 142, Top = 260, Width = 140 };
                prefixBox.Items.AddRange(new object[] { "", "式 ", "公式 ", "Eq. " });
                prefixBox.Text = "式 ";

                var ok = new Button { Text = "插入引用", DialogResult = DialogResult.OK, Left = 310, Top = 300, Width = 88, Height = 30 };
                var cancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 404, Top = 300, Width = 85, Height = 30 };
                form.AcceptButton = ok;
                form.CancelButton = cancel;
                form.Controls.AddRange(new Control[] { hint, box, lblPrefix, prefixBox, ok, cancel });
                if (form.ShowDialog() != DialogResult.OK || box.SelectedItem == null) return;

                var chosen = (NumberedEntry)box.SelectedItem;
                string prefix = prefixBox.Text ?? "";
                Word.UndoRecord undo = app.UndoRecord;
                undo.StartCustomRecord("插入公式交叉引用");
                try {
                    string bookmark = chosen.Bookmark;
                    if (string.IsNullOrEmpty(bookmark)) {
                        // Ensure legacy unbookmarked equation label is bookmarked cleanly.
                        Word.Range bmRange = chosen.NumberRange.Duplicate;
                        int start = bmRange.Start;
                        foreach (Word.Field f in bmRange.Fields) {
                            if (IsHiddenField(f)) start = Math.Max(start, f.Result.End + 1);
                        }
                        bmRange.SetRange(start, bmRange.End);
                        bookmark = AllocateBookmark(document);
                        object bmObj = bmRange;
                        document.Bookmarks.Add(bookmark, ref bmObj);
                    }
                    Word.Range target = app.ActiveWindow.Selection.Range.Duplicate;
                    target.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                    if (!string.IsNullOrEmpty(prefix)) {
                        target.InsertAfter(prefix);
                        target.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                    }
                    Word.Field refField = target.Fields.Add(target, Word.WdFieldType.wdFieldRef,
                                                            bookmark + @" \h \* MERGEFORMAT", true);
                    refField.Update();
                } finally {
                    undo.EndCustomRecord();
                }
            }
        }
    }
}
