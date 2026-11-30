using System;
using System.IO;
using System.Text;
using System.Web.Script.Serialization;

namespace FormulaEditor {
    // Also the JSON contract with the local editor window.
    internal sealed class EditorStyle {
        public string font { get; set; }
        public float? fontSize { get; set; }
        public bool replace { get; set; }
        // Baseline for replacement content when the original has mixed run fonts.
        public string preserveFont { get; set; }
        public string layout { get; set; }

        internal void WriteContext(string folder) {
            string json = new JavaScriptSerializer().Serialize(this);
            File.WriteAllText(Path.Combine(folder, "context.json"), json, new UTF8Encoding(false));
        }

        internal static EditorStyle Read(string path) {
            return new JavaScriptSerializer().Deserialize<EditorStyle>(File.ReadAllText(path));
        }

        // Clearing a control preserves that dimension of an existing equation.
        // On a style-only edit, only touch dimensions the user actually changed.
        internal EditorStyle ChangesFrom(EditorStyle original) {
            return new EditorStyle {
                font = String.Equals(font, original.font, StringComparison.OrdinalIgnoreCase) ? null : font,
                fontSize = fontSize == original.fontSize ? null : fontSize
            };
        }
    }
}
