using System;
using System.Collections.Generic;
using System.Linq;

namespace CaatMaster.ExcelAddIn
{
    /// <summary>Writes engine results into the workbook as plain Excel (tables,
    /// native charts, pictures), so the file opens without the add-in.</summary>
    internal static class Sheets
    {
        private const int XlColumnClustered = 51;
        private const int XlLine = 4;
        private static readonly Dictionary<string, string> DatasetSheets = new Dictionary<string, string>();

        private static ColumnTable FromRows(IList<string> columns, IEnumerable<object> rows)
        {
            var t = new ColumnTable();
            var rowList = rows.Select(r => Json.Arr(r)).ToList();
            for (int c = 0; c < columns.Count; c++)
            {
                var values = rowList.Select(r => c < r.Length ? r[c] : null).ToArray();
                bool numeric = values.All(v => v == null || v is int || v is decimal || v is double || v is long);
                t.Columns.Add(columns[c]);
                t.Types.Add(numeric && values.Any(v => v != null) ? "number" : "string");
                t.Data.Add(values.Select(v => v == null ? null : numeric ? v : (object)Convert.ToString(v)).ToArray());
            }
            return t;
        }

        /// <summary>One sheet per dataset, refreshed in place after every change.</summary>
        public static void ShowDataset(dynamic app, string datasetId, string datasetName, ColumnTable table, int totalRows)
        {
            dynamic wb = app.ActiveWorkbook;
            dynamic ws = null;
            string known;
            if (DatasetSheets.TryGetValue(datasetId, out known))
            {
                foreach (dynamic s in wb.Worksheets) if ((string)s.Name == known) { ws = s; break; }
            }
            if (ws == null)
            {
                ws = wb.Worksheets.Add(After: wb.Worksheets[wb.Worksheets.Count]);
                ws.Name = TableIO.UniqueSheetName((object)wb, datasetName);
            }
            else
            {
                foreach (dynamic lo in ws.ListObjects) lo.Delete();
                ws.Cells.Clear();
            }
            DatasetSheets[datasetId] = (string)ws.Name;
            bool truncated;
            TableIO.WriteAt((object)ws.Range["A1"], table, datasetName, out truncated);
            ws.Activate();
            ws.Range["A1"].Select();
            if (truncated || totalRows > table.RowCount)
                app.StatusBar = $"CaatMaster: showing the first {table.RowCount:N0} of {totalRows:N0} rows. The full dataset stays in CaatMaster.";
        }

        public static void Forget(string datasetId) => DatasetSheets.Remove(datasetId);

        public static void ShowTable(dynamic app, string sheetName, ColumnTable table)
        {
            bool truncated;
            dynamic ws = TableIO.WriteToNewSheet(app, table, sheetName, sheetName, out truncated);
            ws.Activate();
        }

        /// <summary>A report on a new sheet: title, verdict, summary, chart, tables, notes.</summary>
        public static void WriteReport(dynamic app, Dictionary<string, object> report)
        {
            dynamic wb = app.ActiveWorkbook;
            dynamic ws = wb.Worksheets.Add(After: wb.ActiveSheet);
            var title = Json.Str(report, "title");
            ws.Name = TableIO.UniqueSheetName((object)wb, title.Length > 24 ? title.Substring(0, 24) : title);
            ws.Range["A1"].Value2 = title;
            ws.Range["A1"].Font.Size = 15;
            ws.Range["A1"].Font.Bold = true;
            ws.Range["A2"].Value2 = $"{Json.Str(report, "dataset")}{(Json.Int(report, "step") > 0 ? " · step " + Json.Int(report, "step") : "")} · generated {DateTime.Now:yyyy-MM-dd HH:mm} by CaatMaster";
            ws.Range["A2"].Font.Color = 0x80726B;
            int row = 4;
            var verdict = Json.Str(report, "verdict");
            if (verdict.Length > 0)
            {
                var tone = ReportView.Tone(verdict);
                dynamic v = ws.Range["A" + row].Resize[1, 4];
                v.Merge();
                v.Value2 = verdict;
                v.Font.Bold = true;
                v.Font.Size = 12;
                v.Interior.Color = tone == "success" ? 0xE9F5E8 : tone == "warning" ? 0xE0F4FF : 0xECECFD;
                v.Font.Color = tone == "success" ? 0x327D2E : tone == "warning" ? 0x006AB2 : 0x2828C6;
                row += 2;
            }
            var summary = Json.Objects(Json.Get(report, "summary")).Where(s => !Json.Str(s, "k").ToLowerInvariant().Contains("verdict")).ToList();
            if (summary.Count > 0)
            {
                var block = new object[summary.Count, 2];
                for (int i = 0; i < summary.Count; i++) { block[i, 0] = Json.Str(summary[i], "k"); block[i, 1] = Json.Str(summary[i], "v"); }
                ws.Range["A" + row].Resize[summary.Count, 2].Value2 = block;
                ws.Range["A" + row].Resize[summary.Count, 1].Font.Color = 0x80726B;
                ws.Range["B" + row].Resize[summary.Count, 1].Font.Bold = true;
                ws.Range["B" + row].Resize[summary.Count, 1].HorizontalAlignment = -4131; // left
                row += summary.Count + 1;
            }
            var chart = Json.Obj(Json.Get(report, "chart"));
            int chartTop = row;
            if (chart != null) row += 18;
            int n = 0;
            foreach (var t in Json.Objects(Json.Get(report, "tables")))
            {
                ws.Range["A" + row].Value2 = Json.Str(t, "name");
                ws.Range["A" + row].Font.Bold = true;
                var cols = Json.Arr(Json.Get(t, "columns")).Select(c => Convert.ToString(c)).ToList();
                var table = FromRows(cols, Json.Arr(Json.Get(t, "rows")));
                bool truncated;
                if (table.RowCount > 0) TableIO.WriteAt((object)ws.Range["A" + (row + 1)], table, "Report_" + (++n), out truncated);
                row += table.RowCount + 3;
            }
            foreach (var note in Json.Arr(Json.Get(report, "notes")))
            {
                ws.Range["A" + row].Value2 = Convert.ToString(note);
                ws.Range["A" + row].Font.Italic = true;
                ws.Range["A" + row].Font.Color = 0x80726B;
                row++;
            }
            if (chart != null) AddCompareChart(ws, chart, chartTop);
            ws.Columns["A"].ColumnWidth = 34;
            ws.Columns["B"].ColumnWidth = 22;
            ws.Activate();
            ws.Range["A1"].Select();
        }

        /// <summary>Native column chart (actual) with the expected line, from a
        /// small data block placed to the right of the chart.</summary>
        private static void AddCompareChart(dynamic ws, Dictionary<string, object> chart, int topRow)
        {
            var labels = Json.Arr(Json.Get(chart, "labels")).Select(x => (object)Convert.ToString(x)).ToArray();
            var actual = Json.Arr(Json.Get(chart, "actual"));
            var expected = Json.Arr(Json.Get(chart, "expected"));
            int n = labels.Length;
            var block = new object[n + 1, 3];
            block[0, 0] = "Digit"; block[0, 1] = Json.Str(chart, "actualLabel", "Actual"); block[0, 2] = Json.Str(chart, "expectedLabel", "Expected");
            for (int i = 0; i < n; i++) { block[i + 1, 0] = labels[i]; block[i + 1, 1] = Json.Num(actual[i]); block[i + 1, 2] = Json.Num(expected[i]); }
            dynamic data = ws.Range["L" + topRow].Resize[n + 1, 3];
            data.Value2 = block;
            ws.Range["M" + (topRow + 1)].Resize[n, 2].NumberFormat = "0.0";
            dynamic anchor = ws.Range["A" + topRow];
            dynamic obj = ws.ChartObjects().Add(anchor.Left, anchor.Top, 560, 260);
            dynamic c = obj.Chart;
            c.ChartType = XlColumnClustered;
            while (c.SeriesCollection().Count > 0) c.SeriesCollection(1).Delete();
            dynamic sa = c.SeriesCollection().NewSeries();
            sa.Name = block[0, 1];
            sa.Values = ws.Range["M" + (topRow + 1)].Resize[n, 1];
            sa.XValues = ws.Range["L" + (topRow + 1)].Resize[n, 1];
            sa.Format.Fill.ForeColor.RGB = 0xDE5F5B;   // #5B5FDE as BGR
            dynamic se = c.SeriesCollection().NewSeries();
            se.Name = block[0, 2];
            se.Values = ws.Range["N" + (topRow + 1)].Resize[n, 1];
            se.XValues = ws.Range["L" + (topRow + 1)].Resize[n, 1];
            se.ChartType = XlLine;
            se.Format.Line.ForeColor.RGB = 0x006AB2;   // #B26A00 as BGR
            for (int i = 0; i < n; i++)
            {
                double a = Json.Num(actual[i]), e = Json.Num(expected[i]);
                if (Math.Abs(a - e) > Math.Max(1.5, e * 0.25)) sa.Points(i + 1).Format.Fill.ForeColor.RGB = 0x2828C6;
            }
            c.HasTitle = true;
            c.ChartTitle.Text = "Actual vs expected";
            c.HasLegend = true;
        }

        /// <summary>Findings summary on a new sheet.</summary>
        public static void WriteFindings(dynamic app, IList<Dictionary<string, object>> findings)
        {
            var t = new ColumnTable();
            Action<string, string, Func<Dictionary<string, object>, object>> col = (name, type, pick) =>
            { t.Columns.Add(name); t.Types.Add(type); t.Data.Add(findings.Select(pick).ToArray()); };
            col("Flag", "string", f => Json.Str(f, "column").Replace("_", " "));
            col("Dataset", "string", f => Json.Str(f, "dataset"));
            col("Flagged rows", "number", f => Json.Get(f, "count"));
            col("Of rows", "number", f => Json.Get(f, "total"));
            col("Share", "number", f => Json.Num(Json.Get(f, "share")));
            col("From step", "number", f => Json.Get(f, "step"));
            bool truncated;
            dynamic wb = app.ActiveWorkbook;
            dynamic ws = wb.Worksheets.Add(After: wb.ActiveSheet);
            ws.Name = TableIO.UniqueSheetName((object)wb, "Findings");
            ws.Range["A1"].Value2 = "Findings";
            ws.Range["A1"].Font.Size = 15;
            ws.Range["A1"].Font.Bold = true;
            ws.Range["A2"].Value2 = $"Every flag raised by a test, across all datasets · {DateTime.Now:yyyy-MM-dd HH:mm}";
            if (t.RowCount > 0)
            {
                TableIO.WriteAt((object)ws.Range["A4"], t, "Findings", out truncated);
                ws.Range["E5"].Resize[t.RowCount, 1].NumberFormat = "0.0%";
            }
            else ws.Range["A4"].Value2 = "Nothing flagged yet.";
            ws.Activate();
        }

        /// <summary>Insert a PNG (engine chart) as a picture at the active cell.</summary>
        public static void InsertPicture(dynamic app, string path, double width, double height)
        {
            dynamic ws = app.ActiveSheet;
            dynamic cell = app.ActiveCell;
            ws.Shapes.AddPicture(path, 0 /* msoFalse: embed */, -1 /* msoTrue */, cell.Left, cell.Top, width, height);
        }
    }
}
