using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;
using ExcelDna.Integration.CustomUI;

namespace CaatMaster.ExcelAddIn
{
    /// <summary>
    /// The CaatMaster ribbon tab. Operation menus are built at runtime from the
    /// engine's operation registry, so new engine operations appear here without
    /// changing this file. Groups follow the audit workflow: project, data,
    /// prepare, test, results, AI.
    /// </summary>
    [ComVisible(true)]
    public class Ribbon : ExcelRibbon
    {
        private static IRibbonUI _ui;

        // Registry categories under each dynamic menu.
        private static readonly Dictionary<string, string[]> MenuMap = new Dictionary<string, string[]>
        {
            ["Transform"] = new[] { "column", "split", "text", "math", "datetime", "table", "pivot" },
            ["Audit"] = new[] { "audit" },
            ["Standards"] = new[] { "financial" },
            ["Statistics"] = new[] { "statistics" },
            ["MachineLearning"] = new[] { "ml" },
            ["AI"] = new[] { "ai" },
        };

        private static readonly Dictionary<string, string> CategoryLabels = new Dictionary<string, string>
        {
            ["column"] = "Columns", ["split"] = "Split", ["text"] = "Text", ["math"] = "Number", ["datetime"] = "Date & time",
            ["table"] = "Rows & tables", ["pivot"] = "Pivot", ["audit"] = "Audit tests", ["financial"] = "Financial & IFRS",
            ["statistics"] = "Statistics", ["ml"] = "Machine learning", ["ai"] = "AI",
        };

        public override string GetCustomUI(string RibbonID) => @"
<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnLoad'>
  <ribbon>
    <tabs>
      <tab id='caatmaster' label='CaatMaster'>
        <group id='grpProject' label='Project'>
          <button id='btnNew' label='New' imageMso='FileNew' onAction='OnNewProject' screentip='New project'
                  supertip='Start an engagement: its datasets, steps, tests and parameters are saved together in one .caat file.'/>
          <button id='btnOpen' label='Open' imageMso='FileOpen' onAction='OnOpenProject' screentip='Open a .caat project'
                  supertip='Opens projects saved by CaatMaster for Excel or the CaatMaster desktop app.'/>
          <splitButton id='splitSave'>
            <button id='btnSave' label='Save' imageMso='FileSave' onAction='OnSaveProject' getScreentip='GetSaveTip'/>
            <menu id='menuSave'>
              <button id='btnSaveAs' label='Save As…' imageMso='FileSaveAs' onAction='OnSaveProjectAs'/>
            </menu>
          </splitButton>
          <button id='btnParams' label='Parameters' imageMso='PropertySheet' onAction='OnParameters'
                  supertip='Values such as materiality or thresholds, used as {{name}} in SQL and operation settings.'/>
        </group>
        <group id='grpData' label='Data'>
          <button id='btnLoad' label='Load Selection' size='large' imageMso='TableInsert' onAction='OnLoadSelection'
                  screentip='Load the selected table into CaatMaster'
                  supertip='Reads the Excel table under the cursor (or the selection) in one pass. Loading a table with the same name again replaces its data and replays its steps.'/>
          <button id='btnImport' label='Import File' size='large' imageMso='ImportTextFile' onAction='OnImportFile'
                  supertip='CSV, Excel, JSON, Parquet or text files straight into the engine, including files larger than a worksheet.'/>
          <dropDown id='ddDataset' label='Dataset' sizeString='WWWWWWWWWWWWWWWWWWWW'
                    getItemCount='GetDatasetCount' getItemLabel='GetDatasetLabel'
                    getSelectedItemIndex='GetDatasetIndex' onAction='OnDatasetChanged'/>
          <button id='btnShow' label='Show Data' imageMso='TableSelect' onAction='OnShowData'
                  supertip='Write the active dataset, after all its steps, to its sheet (refreshed in place).'/>
          <toggleButton id='tglSteps' label='Steps Pane' imageMso='ListMacros' getPressed='GetStepsPressed' onAction='OnToggleSteps'
                        supertip='The active dataset and its applied steps: switch a step off, reorder, delete, open its report.'/>
        </group>
        <group id='grpPrepare' label='Prepare'>
          <dynamicMenu id='menuTransform' label='Transform' size='large' imageMso='TableColumnsInsertLeft' getContent='GetMenuContent' invalidateContentOnDrop='true'/>
          <button id='btnFind' label='Find Operation' size='large' imageMso='FindDialog' onAction='OnFind'
                  supertip='Search all 140+ operations by name or purpose.'/>
          <button id='btnSql' label='SQL' imageMso='DatabaseQueryNew' onAction='OnSql'/>
          <button id='btnUndo' label='Undo Step' imageMso='Undo' onAction='OnUndo'/>
        </group>
        <group id='grpTests' label='Test'>
          <button id='btnBenford' label='Benford' size='large' imageMso='ChartTypeColumnInsertGallery' onAction='OnBenford'
                  supertip=""Benford's Law with a live report and chart while you choose the column.""/>
          <dynamicMenu id='menuAudit' label='Audit Tests' size='large' imageMso='ReviewProtectWorkbook' getContent='GetMenuContent' invalidateContentOnDrop='true'/>
          <dynamicMenu id='menuStandards' label='IFRS · IAS · SOX' size='large' imageMso='AccountingFormat' getContent='GetMenuContent' invalidateContentOnDrop='true'/>
          <dynamicMenu id='menuStatistics' label='Statistics' imageMso='ChartTrendline' getContent='GetMenuContent' invalidateContentOnDrop='true'/>
          <dynamicMenu id='menuMachineLearning' label='Machine Learning' imageMso='DiagramRadialInsertClassic' getContent='GetMenuContent' invalidateContentOnDrop='true'/>
        </group>
        <group id='grpResults' label='Results'>
          <button id='btnFindings' label='Findings' size='large' imageMso='ReviewTrackChanges' onAction='OnFindings'
                  supertip='Every flag raised by a test, across all datasets, with the flagged rows and the test report.'/>
          <button id='btnCharts' label='Chart' size='large' imageMso='ChartInsert' onAction='OnCharts'/>
          <button id='btnReport' label='Report' size='large' imageMso='FileSaveAsWebPage' onAction='OnReport'
                  supertip='Engagement report: overview, datasets, audit trail, test results, findings and charts, as a web page or a workbook.'/>
        </group>
        <group id='grpAi' label='AI'>
          <toggleButton id='tglAi' label='Assistant' size='large' imageMso='Help' getPressed='GetAiPressed' onAction='OnToggleAi'
                        supertip='Ask about your data. Answers use the real figures; proposed changes need your approval.'/>
          <dynamicMenu id='menuAI' label='AI Operations' getContent='GetMenuContent' invalidateContentOnDrop='true'/>
          <button id='btnAiProviders' label='Providers' imageMso='ServerProperties' onAction='OnAiProviders'/>
        </group>
        <group id='grpOutput' label='Output'>
          <button id='btnValues' label='Convert CAAT Formulas to Values' imageMso='PasteValues'
                  supertip='Replaces =CAAT.… formulas with their values in this workbook, so it can be shared with people who do not have CaatMaster.'
                  onAction='OnConvertFormulas'/>
          <button id='btnLog' label='Open Log Folder' imageMso='FileOpen' onAction='OnOpenLogs'/>
          <labelControl id='lblStatus' getLabel='GetStatusLabel'/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

        public void OnLoad(IRibbonUI ui) => _ui = ui;

        public static void Invalidate()
        {
            try { ExcelDna.Integration.ExcelAsyncUtil.QueueAsMacro(() => _ui?.Invalidate()); }
            catch (Exception ex) { Log.Error("Ribbon invalidate", ex); }
        }

        public string GetStatusLabel(IRibbonControl control) =>
            "Engine: " + AddIn.EngineStatus + (AddIn.State.Datasets.Count > 0 ? $" · {AddIn.State.ProjectName}{(AddIn.State.Dirty ? " •" : "")}" : "");

        public string GetSaveTip(IRibbonControl control) =>
            string.IsNullOrEmpty(AddIn.State.ProjectPath) ? "Save the project as a .caat file" : "Save " + AddIn.State.ProjectPath;

        // ---- dynamic menus built from the registry -------------------------------
        public string GetMenuContent(IRibbonControl control)
        {
            var menu = control.Id.Substring("menu".Length);
            var sb = new StringBuilder("<menu xmlns='http://schemas.microsoft.com/office/2009/07/customui'>");
            var ops = AddIn.Operations;
            if (ops == null)
            {
                sb.Append($"<button id='{control.Id}_wait' label='{Esc("Engine " + AddIn.EngineStatus)}' enabled='false'/>");
                return sb.Append("</menu>").ToString();
            }
            string[] categories;
            if (!MenuMap.TryGetValue(menu, out categories)) categories = new string[0];
            int n = 0;
            foreach (var cat in categories)
            {
                var inCat = ops.Where(o => Json.Str(o, "category") == cat).OrderBy(o => Json.Str(o, "display_name")).ToList();
                if (inCat.Count == 0) continue;
                var label = CategoryLabels.TryGetValue(cat, out var l) ? l : cat;
                if (categories.Length > 1) sb.Append($"<menu id='{control.Id}_{cat}' label='{Esc(label)}'>");
                foreach (var op in inCat)
                {
                    var kind = Json.Str(op, "kind");
                    var suffix = kind == "dataset" ? " (new dataset)" : kind == "wizard" ? "…" : "";
                    sb.Append($"<button id='{control.Id}_op{n++}' label='{Esc(Json.Str(op, "display_name") + suffix)}' " +
                              $"tag='{Esc(Json.Str(op, "id"))}' screentip='{Esc(Json.Str(op, "display_name"))}' " +
                              $"supertip='{Esc(Json.Str(op, "description"))}' onAction='OnRunOperation'/>");
                }
                if (categories.Length > 1) sb.Append("</menu>");
            }
            if (n == 0) sb.Append($"<button id='{control.Id}_none' label='No operations' enabled='false'/>");
            return sb.Append("</menu>").ToString();
        }

        private static string Esc(string s) => SecurityElement.Escape(s ?? "");

        // ---- dataset picker ------------------------------------------------------
        private static List<string> DatasetIds => AddIn.State.Datasets.Keys.ToList();

        public int GetDatasetCount(IRibbonControl control) => Math.Max(1, DatasetIds.Count);

        public string GetDatasetLabel(IRibbonControl control, int index)
        {
            var ids = DatasetIds;
            if (ids.Count == 0) return "(load a table first)";
            var d = AddIn.State.Datasets[ids[index]];
            return $"{Json.Str(d, "name")} · {Json.Int(d, "rows"):N0} rows";
        }

        public int GetDatasetIndex(IRibbonControl control) => Math.Max(0, DatasetIds.IndexOf(AddIn.State.ActiveDatasetId ?? ""));

        public void OnDatasetChanged(IRibbonControl control, string selectedId, int selectedIndex)
        {
            var ids = DatasetIds;
            if (selectedIndex >= 0 && selectedIndex < ids.Count)
            {
                AddIn.State.ActiveDatasetId = ids[selectedIndex];
                AddIn.RaiseChanged();
            }
        }

        // ---- panes ---------------------------------------------------------------
        public bool GetStepsPressed(IRibbonControl control) => TaskPanes.StepsVisible;
        public void OnToggleSteps(IRibbonControl control, bool pressed) => Guard(() => TaskPanes.ToggleSteps(pressed));
        public bool GetAiPressed(IRibbonControl control) => TaskPanes.AiVisible;
        public void OnToggleAi(IRibbonControl control, bool pressed) => Guard(() => TaskPanes.ToggleAi(pressed));

        // ---- commands ------------------------------------------------------------
        private static void Guard(Action a)
        {
            try { a(); }
            catch (Exception ex) { Log.Error("Ribbon command", ex); System.Windows.Forms.MessageBox.Show(ex.Message, "CaatMaster"); }
        }

        public void OnNewProject(IRibbonControl c) => Guard(Commands.NewProject);
        public void OnOpenProject(IRibbonControl c) => Guard(Commands.OpenProject);
        public void OnSaveProject(IRibbonControl c) => Guard(() => Commands.SaveProject(false));
        public void OnSaveProjectAs(IRibbonControl c) => Guard(() => Commands.SaveProject(true));
        public void OnParameters(IRibbonControl c) => Guard(Commands.Parameters);
        public void OnLoadSelection(IRibbonControl c) => Guard(Commands.LoadSelection);
        public void OnImportFile(IRibbonControl c) => Guard(Commands.ImportFile);
        public void OnShowData(IRibbonControl c) => Guard(Commands.ShowActiveDataset);
        public void OnRunOperation(IRibbonControl c) => Guard(() => Commands.RunOperation(c.Tag));
        public void OnFind(IRibbonControl c) => Guard(() => Commands.FindOperation());
        public void OnBenford(IRibbonControl c) => Guard(() => Commands.RunOperation("audit_benford_law"));
        public void OnSql(IRibbonControl c) => Guard(Commands.Sql);
        public void OnUndo(IRibbonControl c) => Guard(Commands.Undo);
        public void OnFindings(IRibbonControl c) => Guard(Commands.Findings);
        public void OnCharts(IRibbonControl c) => Guard(Commands.Charts);
        public void OnReport(IRibbonControl c) => Guard(Commands.ExportReport);
        public void OnAiProviders(IRibbonControl c) => Guard(Commands.AiProviders);
        public void OnConvertFormulas(IRibbonControl c) => Guard(Commands.ConvertCaatFormulasToValues);
        public void OnOpenLogs(IRibbonControl c) => Guard(() => System.Diagnostics.Process.Start("explorer.exe", Log.Folder));
    }
}
