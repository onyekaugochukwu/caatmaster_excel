using System;
using System.Collections.Generic;
using System.Linq;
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

        /// <summary>Raised on Excel's main thread when datasets or the project change (task panes listen).</summary>
        internal static event Action Changed;
        internal static void RaiseChanged()
        {
            try { Changed?.Invoke(); } catch (Exception ex) { Log.Error("Changed handler", ex); }
        }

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
                    await Commands.RefreshStateAsync().ConfigureAwait(false);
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

    /// <summary>The engine's project as last read (datasets in project order), and which dataset is active.</summary>
    internal sealed class State
    {
        public readonly Dictionary<string, Dictionary<string, object>> Datasets =
            new Dictionary<string, Dictionary<string, object>>();   // dataset_id -> describe(), in project order

        public string ActiveDatasetId { get; set; }
        public string ProjectName { get; private set; } = "Untitled project";
        public string ProjectPath { get; private set; } = "";
        public bool Dirty { get; set; }

        public Dictionary<string, object> Active =>
            ActiveDatasetId != null && Datasets.TryGetValue(ActiveDatasetId, out var d) ? d : null;

        /// <summary>Replace everything with project_info() from the engine.</summary>
        public void Load(Dictionary<string, object> info, string activateId = null)
        {
            ProjectName = Json.Str(info, "name", "Untitled project");
            ProjectPath = Json.Str(info, "path");
            Dirty = Json.Bool(info, "dirty");
            Datasets.Clear();
            foreach (var d in Json.Objects(Json.Get(info, "datasets"))) Datasets[Json.Str(d, "dataset_id")] = d;
            if (activateId != null && Datasets.ContainsKey(activateId)) ActiveDatasetId = activateId;
            else if (ActiveDatasetId == null || !Datasets.ContainsKey(ActiveDatasetId)) ActiveDatasetId = Datasets.Keys.FirstOrDefault();
        }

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
    }
}
