using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;

namespace CaatMaster.ExcelAddIn
{
    /// <summary>A table in the engine's "json_columns" exchange format.</summary>
    public sealed class ColumnTable
    {
        public List<string> Columns { get; } = new List<string>();
        public List<string> Types { get; } = new List<string>();   // number | string | date | bool
        public List<object[]> Data { get; } = new List<object[]>();
        public int RowCount => Data.Count == 0 ? 0 : Data[0].Length;

        public void Save(string path)
        {
            var doc = new Dictionary<string, object>
            {
                ["columns"] = Columns,
                ["types"] = Types,
                ["data"] = Data,
            };
            File.WriteAllText(path, Json.Serialize(doc), new System.Text.UTF8Encoding(false));
        }

        public static ColumnTable Load(string path)
        {
            var doc = Json.Obj(Json.Parse(File.ReadAllText(path)));
            var t = new ColumnTable();
            foreach (var c in Json.Arr(Json.Get(doc, "columns"))) t.Columns.Add(Convert.ToString(c, CultureInfo.InvariantCulture));
            foreach (var c in Json.Arr(Json.Get(doc, "types"))) t.Types.Add(Convert.ToString(c, CultureInfo.InvariantCulture));
            foreach (var col in Json.Arr(Json.Get(doc, "data"))) t.Data.Add(Json.Arr(col));
            return t;
        }
    }

    /// <summary>
    /// Moves tables between Excel ranges and the engine. Every read and write
    /// is ONE bulk COM call (Range.Value2), never cell by cell. Call only on
    /// Excel's main thread.
    /// </summary>
    internal static class TableIO
    {
        public const int MaxSheetRows = 1048576;

        /// <summary>The range "Load Selection" should use: the Excel table under
        /// the cursor, else the selection, else the block around the active cell.</summary>
        public static dynamic ResolveSourceRange(dynamic app, out string suggestedName)
        {
            dynamic sel = app.Selection;
            dynamic cell = app.ActiveCell;
            dynamic sheet = cell.Worksheet;
            try
            {
                dynamic lo = cell.ListObject;
                if (lo != null)
                {
                    suggestedName = (string)lo.Name;
                    return lo.Range;
                }
            }
            catch { /* not in a table */ }

            suggestedName = (string)sheet.Name;
            double count = Convert.ToDouble(sel.CountLarge);
            return count > 1 ? sel : cell.CurrentRegion;
        }

        /// <summary>Read a range into a ColumnTable. First row is the header when
        /// <paramref name="hasHeader"/>; blank or duplicate headers get unique names.</summary>
        public static ColumnTable ReadRange(dynamic range, bool hasHeader)
        {
            object raw = range.Value2;
            object[,] values = raw as object[,];
            if (values == null)
            {
                values = (object[,])Array.CreateInstance(typeof(object), new[] { 1, 1 }, new[] { 1, 1 });
                values[1, 1] = raw;
            }
            int rows = values.GetLength(0), cols = values.GetLength(1);
            int firstData = hasHeader ? 2 : 1;
            int dataRows = Math.Max(0, rows - firstData + 1);

            var table = new ColumnTable();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int c = 1; c <= cols; c++)
            {
                string name = hasHeader ? Convert.ToString(values[1, c], CultureInfo.InvariantCulture)?.Trim() : null;
                if (string.IsNullOrEmpty(name)) name = "Column" + c;
                var unique = name; int n = 2;
                while (!seen.Add(unique)) unique = name + "_" + n++;
                table.Columns.Add(unique);

                bool dateFormatted = dataRows > 0 && IsDateFormat(range.Cells[firstData, c].NumberFormat);
                table.Types.Add(InferType(values, firstData, rows, c, dateFormatted));

                var col = new object[dataRows];
                for (int r = firstData, i = 0; r <= rows; r++, i++) col[i] = Normalise(values[r, c], table.Types[c - 1]);
                table.Data.Add(col);
            }
            return table;
        }

        /// <summary>True when the first row looks like column names: every
        /// non-empty cell is text, and at least one cell below is not.</summary>
        public static bool LooksLikeHeader(dynamic range)
        {
            object raw = range.Value2;
            if (!(raw is object[,] v) || v.GetLength(0) < 2) return true;
            for (int c = 1; c <= v.GetLength(1); c++)
            {
                if (v[1, c] != null && !(v[1, c] is string)) return false;
            }
            return true;
        }

        private static string InferType(object[,] v, int from, int to, int c, bool dateFormatted)
        {
            bool anyNumber = false, anyBool = false, anyText = false;
            for (int r = from; r <= to; r++)
            {
                var x = v[r, c];
                if (x == null || x is int) continue;             // empty, or Excel error (Int32 code)
                if (x is double) anyNumber = true;
                else if (x is bool) anyBool = true;
                else if (x is string s && s.Length > 0) anyText = true;
            }
            if (anyText || (anyNumber && anyBool)) return "string";
            if (anyBool) return "bool";
            if (anyNumber) return dateFormatted ? "date" : "number";
            return "string";
        }

        private static object Normalise(object x, string type)
        {
            if (x == null || x is int) return null;               // Excel errors become empty
            switch (type)
            {
                case "number":
                case "date":
                    return x is double d ? (object)d : null;
                case "bool":
                    return x is bool b ? (object)b : null;
                default:
                    if (x is double dd) return dd.ToString("R", CultureInfo.InvariantCulture);
                    if (x is bool bb) return bb ? "TRUE" : "FALSE";
                    var s = Convert.ToString(x, CultureInfo.InvariantCulture);
                    return s.Length == 0 ? null : s;
            }
        }

        internal static bool IsDateFormat(object numberFormat)
        {
            var f = (numberFormat as string ?? "").ToLowerInvariant();
            if (f.Length == 0 || f == "general" || f == "@") return false;
            // Drop quoted literals and [colour]/[locale] sections before looking for date codes.
            var clean = System.Text.RegularExpressions.Regex.Replace(f, "\"[^\"]*\"|\\[[^\\]]*\\]", "");
            return clean.Contains("yy") || clean.Contains("dd") || clean.Contains("mmm") || (clean.Contains("d") && clean.Contains("m") && !clean.Contains("0"));
        }

        /// <summary>Write a table to a new worksheet as an Excel table (ListObject).
        /// Returns the worksheet.</summary>
        public static dynamic WriteToNewSheet(dynamic app, ColumnTable table, string sheetName, string tableName, out bool truncated)
        {
            dynamic wb = app.ActiveWorkbook;
            dynamic after = wb.ActiveSheet;
            dynamic ws = wb.Worksheets.Add(After: after);
            ws.Name = UniqueSheetName((object)wb, sheetName);
            WriteAt((object)ws.Range["A1"], table, tableName, out truncated);
            return ws;
        }

        public static dynamic WriteAt(dynamic topLeft, ColumnTable table, string tableName, out bool truncated)
        {
            int cols = table.Columns.Count;
            int rows = table.RowCount;
            truncated = rows > MaxSheetRows - 1;
            if (truncated) rows = MaxSheetRows - 1;

            var block = new object[rows + 1, cols];
            for (int c = 0; c < cols; c++)
            {
                block[0, c] = table.Columns[c];
                var data = table.Data[c];
                bool isNum = table.Types[c] == "number" || table.Types[c] == "date";
                for (int r = 0; r < rows; r++)
                {
                    var x = data[r];
                    block[r + 1, c] = x == null ? null : isNum ? (object)Json.Num(x) : x;
                }
            }

            dynamic ws = topLeft.Worksheet;
            dynamic target = topLeft.Resize[rows + 1, cols];
            target.Value2 = block;

            for (int c = 0; c < cols; c++)
            {
                if (rows == 0) break;
                dynamic body = target.Columns[c + 1].Offset[1, 0].Resize[rows, 1];
                if (table.Types[c] == "date") body.NumberFormat = "yyyy-mm-dd";
                else if (table.Types[c] == "number" && !AllWhole(table.Data[c], rows)) body.NumberFormat = "#,##0.00;[Red]-#,##0.00";
                else if (table.Types[c] == "string") body.NumberFormat = "@";
            }

            dynamic lo = ws.ListObjects.Add(1 /* xlSrcRange */, target, Type.Missing, 1 /* xlYes */);
            try { lo.Name = UniqueTableName((object)ws.Parent, tableName); } catch { /* keep Excel's default name */ }
            lo.TableStyle = "TableStyleLight9";
            target.Columns.AutoFit();
            return lo;
        }

        private static bool AllWhole(object[] data, int rows)
        {
            for (int i = 0; i < rows; i++)
            {
                if (data[i] == null) continue;
                var d = Json.Num(data[i]);
                if (Math.Abs(d - Math.Round(d)) > 1e-9 || Math.Abs(d) > 1e15) return false;
            }
            return true;
        }

        public static string UniqueSheetName(dynamic wb, string wanted)
        {
            var invalid = new[] { ':', '\\', '/', '?', '*', '[', ']' };
            var baseName = new string((wanted ?? "Sheet").Select(ch => invalid.Contains(ch) ? '_' : ch).ToArray()).Trim('\'');
            if (baseName.Length == 0) baseName = "Sheet";
            if (baseName.Length > 31) baseName = baseName.Substring(0, 31);
            var existing = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (dynamic s in wb.Worksheets) existing.Add((string)s.Name);
            var name = baseName; int n = 2;
            while (existing.Contains(name))
            {
                var suffix = " (" + n++ + ")";
                name = (baseName.Length + suffix.Length > 31 ? baseName.Substring(0, 31 - suffix.Length) : baseName) + suffix;
            }
            return name;
        }

        private static string UniqueTableName(dynamic wb, string wanted)
        {
            var chars = (wanted ?? "CaatTable").Select(ch => char.IsLetterOrDigit(ch) || ch == '_' ? ch : '_').ToArray();
            var baseName = new string(chars);
            if (baseName.Length == 0 || !(char.IsLetter(baseName[0]) || baseName[0] == '_')) baseName = "T_" + baseName;
            var existing = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (dynamic s in wb.Worksheets)
                foreach (dynamic lo in s.ListObjects) existing.Add((string)lo.Name);
            var name = baseName; int n = 2;
            while (existing.Contains(name)) name = baseName + "_" + n++;
            return name;
        }
    }
}
