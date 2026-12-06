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
    /// The CaatMaster ribbon tab. The Transform, Audit and Statistics menus are
    /// built at runtime from the engine's operation registry, so a new engine
    /// operation appears here without changing this file.
    /// </summary>
    [ComVisible(true)]
    public class Ribbon : ExcelRibbon
    {
        private static IRibbonUI _ui;

        // Registry categories shown under each menu. Anything not listed falls into "More".
        private static readonly (string Menu, string[] Categories)[] MenuMap =
        {
            ("Transform", new[] { "text", "datetime", "math", "column", "split", "table", "pivot" }),
            ("Audit", new[] { "audit", "financial" }),
            ("Statistics", new[] { "statistics" }),
            ("MachineLearning", new[] { "ml" }),
            ("AI", new[] { "ai" }),
        };

        private static readonly Dictionary<string, string> CategoryLabels = new Dictionary<string, string>
        {
            ["text"] = "Text", ["datetime"] = "Date & time", ["math"] = "Math", ["column"] = "Columns",
            ["split"] = "Split", ["table"] = "Table", ["pivot"] = "Pivot", ["audit"] = "Audit tests",
            ["financial"] = "Financial", ["statistics"] = "Statistics", ["ml"] = "Machine learning", ["ai"] = "AI",
        };

        public override string GetCustomUI(string RibbonID) => @"
<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnLoad'>
  <ribbon>
    <tabs>
      <tab id='caatmaster' label='CaatMaster'>
        <group id='grpEngine' label='Data'>
          <button id='btnLoad' label='Load Selection' size='large' imageMso='TableInsert'
                  screentip='Load the selected table into CaatMaster'
                  supertip='Reads the Excel table under the cursor (or the selection) in one pass and loads it into the local CaatMaster engine.'
                  onAction='OnLoadSelection'/>
          <dropDown id='ddDataset' label='Dataset' sizeString='WWWWWWWWWWWWWWWWWW'
                    getItemCount='GetDatasetCount' getItemLabel='GetDatasetLabel'
                    getSelectedItemIndex='GetDatasetIndex' onAction='OnDatasetChanged'/>
          <button id='btnSteps' label='Applied Steps' imageMso='ListMacros' onAction='OnShowSteps'/>
          <button id='btnUndo' label='Undo Step' imageMso='Undo' onAction='OnUndo'/>
        </group>
        <group id='grpPrepare' label='Prepare'>
          <dynamicMenu id='menuTransform' label='Transform' size='large' imageMso='TableColumnsInsertLeft' getContent='GetMenuContent' invalidateContentOnDrop='true'/>
          <button id='btnSql' label='SQL' size='large' imageMso='DatabaseQueryNew' onAction='OnSql'/>
        </group>
        <group id='grpTests' label='Audit Tests'>
          <button id='btnBenford' label='Benford' size='large' imageMso='ChartTypeColumnInsertGallery' onAction='OnBenford'/>
          <dynamicMenu id='menuAudit' label='All Tests' size='large' imageMso='ReviewProtectWorkbook' getContent='GetMenuContent' invalidateContentOnDrop='true'/>
          <dynamicMenu id='menuStatistics' label='Statistics' getContent='GetMenuContent' invalidateContentOnDrop='true'/>
          <dynamicMenu id='menuMachineLearning' label='Machine Learning' getContent='GetMenuContent' invalidateContentOnDrop='true'/>
          <dynamicMenu id='menuAI' label='AI' getContent='GetMenuContent' invalidateContentOnDrop='true'/>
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

        public string GetStatusLabel(IRibbonControl control) => "Engine: " + AddIn.EngineStatus;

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

            var categories = MenuMap.First(m => m.Menu == menu).Categories;
            int n = 0;
            foreach (var cat in categories)
            {
                var inCat = ops.Where(o => Json.Str(o, "category") == cat)
                               .OrderBy(o => Json.Str(o, "display_name")).ToList();
                if (inCat.Count == 0) continue;
                var label = CategoryLabels.TryGetValue(cat, out var l) ? l : cat;
                if (categories.Length > 1)
                {
                    sb.Append($"<menu id='{control.Id}_{cat}' label='{Esc(label)}'>");
                }
                foreach (var op in inCat)
                {
                    sb.Append($"<button id='{control.Id}_op{n++}' label='{Esc(Json.Str(op, "display_name"))}' " +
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

        public int GetDatasetIndex(IRibbonControl control)
        {
            var i = DatasetIds.IndexOf(AddIn.State.ActiveDatasetId ?? "");
            return Math.Max(0, i);
        }

        public void OnDatasetChanged(IRibbonControl control, string selectedId, int selectedIndex)
        {
            var ids = DatasetIds;
            if (selectedIndex >= 0 && selectedIndex < ids.Count) AddIn.State.ActiveDatasetId = ids[selectedIndex];
        }

        // ---- commands ------------------------------------------------------------
        public void OnLoadSelection(IRibbonControl control) => Commands.LoadSelection();
        public void OnRunOperation(IRibbonControl control) => Commands.RunOperation(control.Tag);
        public void OnBenford(IRibbonControl control) => Commands.Benford();
        public void OnSql(IRibbonControl control) => Commands.Sql();
        public void OnShowSteps(IRibbonControl control) => Commands.ShowSteps();
        public void OnUndo(IRibbonControl control) => Commands.Undo();
        public void OnConvertFormulas(IRibbonControl control) => Commands.ConvertCaatFormulasToValues();
        public void OnOpenLogs(IRibbonControl control) => System.Diagnostics.Process.Start("explorer.exe", Log.Folder);
    }
}
