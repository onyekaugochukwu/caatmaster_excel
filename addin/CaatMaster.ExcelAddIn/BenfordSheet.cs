using System;
using System.Collections.Generic;
using System.Linq;

namespace CaatMaster.ExcelAddIn
{
    /// <summary>Writes a Benford summary to a new sheet: header block, an Excel
    /// table of digits, and a native column chart with the expected line.
    /// The sheet is plain Excel, so it opens fine without the add-in.</summary>
    internal static class BenfordSheet
    {
        private const int XlColumnClustered = 51;
        private const int XlLine = 4;

        public static void Write(dynamic app, string datasetName, Dictionary<string, object> summary)
        {
            var rows = Json.Objects(Json.Get(summary, "rows")).ToList();
            var table = new ColumnTable();
            Action<string, string, Func<Dictionary<string, object>, object>> Col = (name, type, pick) =>
            {
                table.Columns.Add(name); table.Types.Add(type);
                table.Data.Add(rows.Select(pick).ToArray());
            };
            Col("Digit", "string", r => Json.Str(r, "digit"));
            Col("Expected %", "number", r => Json.Get(r, "expected_pct"));
            Col("Actual %", "number", r => Json.Get(r, "actual_pct"));
            Col("Count", "number", r => Json.Get(r, "count"));
            Col("Diff (pp)", "number", r => Json.Get(r, "diff_pp"));
            Col("Z", "number", r => Json.Get(r, "z"));
            Col("Flag", "string", r => Json.Bool(r, "flag") ? "Investigate" : "");

            var column = Json.Str(summary, "column");
            dynamic wb = app.ActiveWorkbook;
            dynamic ws = wb.Worksheets.Add(After: wb.ActiveSheet);
            ws.Name = TableIO.UniqueSheetName((object)wb, "Benford_" + column);

            ws.Range["A1"].Value2 = $"Benford's Law · {(Json.Int(summary, "digits") == 2 ? "first two digits" : "first digit")} · {datasetName}[{column}]";
            ws.Range["A1"].Font.Size = 14;
            ws.Range["A1"].Font.Bold = true;
            ws.Range["A2"].Value2 = $"{Json.Int(summary, "n"):N0} values tested, {Json.Int(summary, "excluded"):N0} excluded (empty, zero or below the minimum). Generated {DateTime.Now:yyyy-MM-dd HH:mm} by CaatMaster.";
            ws.Range["A3"].Value2 = "MAD";
            ws.Range["B3"].Value2 = Json.Num(Json.Get(summary, "mad"));
            ws.Range["B3"].NumberFormat = "0.0000";
            ws.Range["C3"].Value2 = Json.Str(summary, "conformity");
            ws.Range["A3:C3"].Font.Bold = true;

            bool truncated;
            TableIO.WriteAt((object)ws.Range["A5"], table, "Benford_" + column, out truncated);
            int n = rows.Count;
            dynamic digits = ws.Range["A6"].Resize[n, 1];
            dynamic actual = ws.Range["C6"].Resize[n, 1];
            dynamic expected = ws.Range["B6"].Resize[n, 1];
            ws.Range["B6"].Resize[n, 2].NumberFormat = "0.0";
            ws.Range["E6"].Resize[n, 1].NumberFormat = "+0.0;-0.0;0.0";
            ws.Range["F6"].Resize[n, 1].NumberFormat = "0.00";

            // Highlight flagged rows.
            for (int i = 0; i < n; i++)
            {
                if (Json.Bool(rows[i], "flag"))
                {
                    dynamic rowRange = ws.Range["A" + (6 + i)].Resize[1, 7];
                    rowRange.Interior.Color = 0xE5EBFD;   // light red (BGR)
                    rowRange.Font.Color = 0x2A27B9;       // dark red (BGR)
                }
            }

            dynamic chartObj = ws.ChartObjects().Add(ws.Range["I5"].Left, ws.Range["I5"].Top, 520, 300);
            dynamic chart = chartObj.Chart;
            chart.ChartType = XlColumnClustered;
            while (chart.SeriesCollection().Count > 0) chart.SeriesCollection(1).Delete();

            dynamic sActual = chart.SeriesCollection().NewSeries();
            sActual.Name = "Actual %";
            sActual.Values = actual;
            sActual.XValues = digits;
            sActual.Format.Fill.ForeColor.RGB = 0xD65B5B;  // accent #5B5BD6 in BGR

            dynamic sExpected = chart.SeriesCollection().NewSeries();
            sExpected.Name = "Expected %";
            sExpected.Values = expected;
            sExpected.XValues = digits;
            sExpected.ChartType = XlLine;
            sExpected.Format.Line.ForeColor.RGB = 0x0677D9; // amber #D97706 in BGR

            for (int i = 0; i < n; i++)
            {
                if (Json.Bool(rows[i], "flag")) sActual.Points(i + 1).Format.Fill.ForeColor.RGB = 0x2626DC; // #DC2626
            }
            chart.HasTitle = true;
            chart.ChartTitle.Text = "Actual vs expected frequency";
            chart.HasLegend = true;
            ws.Range["A1"].Select();
        }
    }
}
