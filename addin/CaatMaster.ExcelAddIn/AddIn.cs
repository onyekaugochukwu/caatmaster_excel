using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using ExcelDna.Integration;

namespace CaatMaster.ExcelAddIn
{
    internal static class AddInPaths
    {
        public static string XllPath => ExcelDnaUtil.XllPath;
    }

    /// <summary>Loaded by Excel-DNA when Excel opens the .xll.</summary>
    public sealed class AddIn : IExcelAddIn
    {
        internal static EngineClient Engine { get; private set; }
        internal static State State { get; } = new State();

        /// <summary>Operation list from the engine's registry, loaded once at startup
        /// in the background so the ribbon menus can be built from it.</summary>
        internal static List<Dictionary<string, object>> Operations { get; private set; }
        internal static string EngineStatus { get; private set; } = "Starting…";

        public void AutoOpen()
        {
            Log.Info("CaatMaster add-in loading");
            Engine = new EngineClient();
            // Start the engine off the UI thread: Python imports take a few seconds.
            Task.Run(async () =>
            {
                try
                {
                    var ops = await Engine.CallAsync("list_operations").ConfigureAwait(false);
                    Operations = new List<Dictionary<string, object>>(Json.Objects(ops));
                    EngineStatus = "Ready";
                    Log.Info($"Engine ready with {Operations.Count} operations");
                }
                catch (Exception ex)
                {
                    EngineStatus = "Not running: " + ex.Message;
                    Log.Error("Engine failed to start", ex);
                }
                Ribbon.Invalidate();
            });
        }

        public void AutoClose()
        {
            Engine?.Stop();
            Log.Info("CaatMaster add-in closed");
        }
    }

    /// <summary>Which engine dataset each Excel source maps to, and which is active.</summary>
    internal sealed class State
    {
        public readonly Dictionary<string, Dictionary<string, object>> Datasets =
            new Dictionary<string, Dictionary<string, object>>();   // dataset_id -> describe()

        public string ActiveDatasetId { get; set; }

        public Dictionary<string, object> Active =>
            ActiveDatasetId != null && Datasets.TryGetValue(ActiveDatasetId, out var d) ? d : null;

        public void Remember(Dictionary<string, object> described)
        {
            var id = Json.Str(described, "dataset_id");
            Datasets[id] = described;
            ActiveDatasetId = id;
        }

        public IEnumerable<string> ColumnNames(Dictionary<string, object> described)
        {
            foreach (var c in Json.Objects(Json.Get(described, "columns"))) yield return Json.Str(c, "name");
        }

        public IEnumerable<string> NumericColumns(Dictionary<string, object> described)
        {
            foreach (var c in Json.Objects(Json.Get(described, "columns")))
            {
                var t = Json.Str(c, "dtype");
                if (t.StartsWith("Float") || t.StartsWith("Int") || t.StartsWith("UInt") || t.StartsWith("Decimal"))
                    yield return Json.Str(c, "name");
            }
        }
    }
}
