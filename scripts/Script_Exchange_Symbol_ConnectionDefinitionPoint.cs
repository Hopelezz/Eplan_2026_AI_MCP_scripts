using System;
using System.Collections.Generic;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Base;
using Eplan.EplApi.Gui;
using Eplan.EplApi.Scripting;

/* How to use:
 * 1. Copy this file into your EPLAN Scripts directory.
 * 2. Load it using File -> Extras -> Interfaces -> Script: Load.
 * 3. Select connection definition points or groups containing them in the graphical editor.
 * 4. Right-click and choose "Set to CDPNG", or use Tools > Scripts.
 *    Script: Run uses the same selected-object operation.
 * 5. Alternatively, select pages/groups in the Page Navigator and right-click
 *    "Set to CDPNG" to process all points on those pages.
 *
 * Target: project library SPECIAL, symbol 311 / CDPNG, Variant A (without graphic).
 * SPECIAL_en_US is not equivalent: those points are exchanged to SPECIAL.
 * If SPECIAL is missing, add it to the project.
 * Uses [JEUS] CDPNG (SD) for Color / Number = SD; otherwise [JEUS] CDPNG,
 * including when Color / Number is empty.
 * Points using arrangement Conductor are untouched (case/space insensitive).
 * Points associated with a cable definition are also left untouched.
 * Editor mode expands selected groups and ignores other objects;
 * navigator mode includes pages under groups.
 * Successful changes are retained if another point fails. Failures are reported.
 * Requires the EPLAN DataModel/HEServices API and SPECIAL in the project.
 */
public class Exchange_Symbol_ConnectionDefinitionPoint
{
    private const string ACTION_NAME = "SetSelectedConnectionDefinitionPointSymbolCDPNG";
    private const string COMMAND_NAME = "Set to CDPNG";
    private const string PAGE_ACTION_NAME = "SetSelectedPageConnectionDefinitionPointSymbolsCDPNG";
    private const string LIBRARY_NAME = "SPECIAL";
    private const string SYMBOL_NAME = "CDPNG";
    private const string ARRANGEMENT_NAME = "[JEUS] CDPNG";
    private const string SD_ARRANGEMENT_NAME = "[JEUS] CDPNG (SD)";
    private const int SYMBOL_NUMBER = 311;
    private const int VARIANT_NUMBER = 0;

    [DeclareRegister]
    public void Register()
    {
        try
        {
            using (var ribbon = new RibbonBar(true))
            {
                var tab = ribbon.GetTab("Tools") ?? ribbon.AddTab("Tools");
                var group = tab.GetCommandGroup("Scripts") ?? tab.AddCommandGroup("Scripts");
                var existing = group.GetCommand(ACTION_NAME);
                if (existing != null) existing.Remove();
                group.AddCommand(COMMAND_NAME, ACTION_NAME, new RibbonIcon(CommandIcon.Application));
            }
        }
        catch (Exception ex)
        {
            ShowError("Could not register the ribbon command:\n" + ErrorText(ex));
        }
    }

    [DeclareUnregister]
    public void UnRegister()
    {
        try
        {
            using (var ribbon = new RibbonBar(true))
            {
                var tab = ribbon.GetTab("Tools");
                var group = tab == null ? null : tab.GetCommandGroup("Scripts");
                var command = group == null ? null : group.GetCommand(ACTION_NAME);
                if (command != null) command.Remove();
            }
        }
        catch (Exception ex)
        {
            ShowError("Could not remove the ribbon command:\n" + ErrorText(ex));
        }
    }

    [DeclareMenu]
    public void SetupContextMenu()
    {
        try
        {
            var menu = new Eplan.EplApi.Gui.ContextMenu();
            var location = new ContextMenuLocation { DialogName = "Editor", ContextMenuName = "Ged" };
            menu.AddMenuItem(location, COMMAND_NAME, ACTION_NAME, false, false);
            var pagesLocation = new ContextMenuLocation
            {
                DialogName = "PmPageObjectTreeDialog",
                ContextMenuName = "1007"
            };
            menu.AddMenuItem(pagesLocation, "Set to CDPNG", PAGE_ACTION_NAME, false, false);
        }
        catch (Exception ex)
        {
            ShowError("Could not register the context-menu commands:\n" + ErrorText(ex));
        }
    }

    [Start]
    public void Run()
    {
        SetSelectedSymbols();
    }

    [DeclareAction(ACTION_NAME)]
    public void SetSelectedSymbols()
    {
        ProcessSelection(false);
    }

    [DeclareAction(PAGE_ACTION_NAME)]
    public void SetSelectedPageSymbols()
    {
        ProcessSelection(true);
    }

    private void ProcessSelection(bool selectedPages)
    {
        int updated = 0;
        int unchanged = 0;
        int skipped = 0;
        var failures = new List<string>();
        var skippedPoints = new List<string>();
        string stopped = null;
        try
        {
            string projectName = PathMap.SubstitutePath("$(PROJECTNAME)");
            if (string.IsNullOrEmpty(projectName) || projectName.Contains("$("))
            {
                ShowError("No project is currently open.");
                return;
            }

            // Reflection keeps optional DataModel/HEServices references out of the script loader.
            Type selectionType = ApiType("HEServices.SelectionSet", "HEServices");
            Type projectType = ApiType("DataModel.Project", "DataModel");
            Type pointType = ApiType("DataModel.ConnectionDefinitionPoint", "DataModel");
            Type libraryType = ApiType("DataModel.MasterData.SymbolLibrary", "DataModel");
            Type symbolType = ApiType("DataModel.MasterData.Symbol", "DataModel");
            Type variantType = ApiType("DataModel.MasterData.SymbolVariant", "DataModel");
            Type transactionManagerType = ApiType("DataModel.TransactionManager", "DataModel");

            using (IDisposable locking = CreateDisposable(ApiType("DataModel.LockingStep", "DataModel")))
            {
                object selection = Activator.CreateInstance(selectionType);
                Set(selection, "LockProjectByDefault", true);
                object project = Call(selection, "GetCurrentProject", new[] { typeof(bool) }, false);
                if (project == null)
                    throw new InvalidOperationException("No active project could be resolved.");

                List<object> points = CollectPoints(selection, pointType, selectedPages);
                if (points.Count == 0)
                {
                    MessageBox.Show(selectedPages
                        ? "No connection definition points were found on the selected pages. Select pages or groups in the Page Navigator."
                        : "Select connection definition points or groups containing them in the graphical editor, then run this command again.",
                        COMMAND_NAME, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                object library = Activator.CreateInstance(libraryType);
                Call(library, "Initialize", new[] { projectType, typeof(string) }, project, LIBRARY_NAME);
                object symbol = Activator.CreateInstance(symbolType);
                Call(symbol, "Initialize", new[] { libraryType, typeof(int) }, library, SYMBOL_NUMBER);
                if (!Convert.ToBoolean(Get(symbol, "IsValid")) ||
                    !string.Equals(Convert.ToString(Get(symbol, "Name")), SYMBOL_NAME, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("The active project's SPECIAL symbol 311 is not CDPNG. " +
                        "Add the SPECIAL symbol library to the project's symbol libraries and retry. No points were changed.");

                object target = Activator.CreateInstance(variantType);
                Call(target, "Initialize", new[] { symbolType, typeof(int) }, symbol, VARIANT_NUMBER);
                if (!IsTarget(target))
                    throw new InvalidOperationException("SPECIAL / 311 / CDPNG / Variant A is unavailable in this project. " +
                        "Add the SPECIAL symbol library to the project's symbol libraries and retry. No points were changed.");

                // Snapshot exclusions before any symbol/arrangement changes in this run.
                var eligible = new List<object>();
                foreach (object point in points)
                {
                    string label = "Selection item " + (points.IndexOf(point) + 1);
                    try
                    {
                        label = PointLabel(point);
                        if (ShouldSkipPoint(point))
                        {
                            skipped++;
                            skippedPoints.Add(label);
                        }
                        else
                        {
                            eligible.Add(point);
                        }
                    }
                    catch (Exception ex)
                    {
                        failures.Add(label + ": Could not determine cable/arrangement exclusion; point left unchanged. " + ErrorText(ex));
                    }
                }

                object manager = Activator.CreateInstance(transactionManagerType);
                foreach (object point in eligible)
                {
                    string label = "Selection item " + (points.IndexOf(point) + 1);
                    try
                    {
                        if (!Convert.ToBoolean(Get(point, "IsValid")))
                            throw new InvalidOperationException("The selected point is no longer valid.");
                        label = PointLabel(point);
                        if (ShouldSkipPoint(point))
                        {
                            skipped++;
                            skippedPoints.Add(label);
                            continue;
                        }
                        if (IsTarget(Get(point, "SymbolVariant")) && HasTargetArrangement(point))
                        {
                            unchanged++;
                            continue;
                        }
                        if (Convert.ToBoolean(Get(point, "IsReadOnly")))
                            throw new InvalidOperationException("The point is read-only.");
                        ChangePoint(point, target, manager);
                        updated++;
                    }
                    catch (UnsafeTransactionException ex)
                    {
                        throw new UnsafeTransactionException(label + ": " + ex.Message);
                    }
                    catch (Exception ex)
                    {
                        failures.Add(label + ": " + ErrorText(ex));
                    }
                }
            }
        }
        catch (Exception ex)
        {
            stopped = ErrorText(ex);
        }

        if (updated > 0)
        {
            try
            {
                if (!new CommandLineInterpreter().Execute("gedRedraw"))
                    failures.Add("Changes were saved, but EPLAN could not redraw the editor. Refresh it manually.");
            }
            catch (Exception ex)
            {
                failures.Add("Changes were saved, but refreshing the editor failed: " + ErrorText(ex));
            }
        }

        var report = new StringBuilder();
        report.AppendLine("Target: SPECIAL / 311 / CDPNG / Variant A");
        report.AppendLine("Scope: " + (selectedPages ? "Selected pages (including pages under selected groups)" : "Selected editor objects"));
        report.AppendLine("Property arrangements: " + ARRANGEMENT_NAME + " / " + SD_ARRANGEMENT_NAME + " for SD");
        report.AppendLine("Updated: " + updated);
        report.AppendLine("Already correct: " + unchanged);
        report.AppendLine("Skipped (cable definition or Conductor arrangement): " + skipped);
        if (skippedPoints.Count > 0)
            report.AppendLine("\nCable/Conductor points left unchanged:\n" + string.Join("\n", skippedPoints.ToArray()));
        if (stopped != null)
            report.AppendLine("\nProcessing stopped:\n" + stopped);
        if (failures.Count > 0)
            report.AppendLine("\nErrors:\n" + string.Join("\n", failures.ToArray()));
        if (!selectedPages) report.Append("\nOther selected object types were ignored.");
        ShowReport(report.ToString(), stopped != null || failures.Count > 0);
    }

    private static bool ShouldSkipPoint(object point)
    {
        object cable = Get(point, "CableDefinitionLine");
        if (cable != null)
        {
            if (!Convert.ToBoolean(Get(cable, "IsValid")))
                throw new InvalidOperationException("The associated cable definition is invalid; point left unchanged.");
            return true;
        }

        object schemas = Get(point, "PropertyPlacementsSchemas");
        object selected = Get(schemas, "Selected");
        if (selected == null)
            throw new InvalidOperationException("The selected property arrangement is unavailable.");
        if (IsConductorName(selected)) return true;

        object selectedId = Get(selected, "ID");
        Array available = Get(schemas, "All") as Array;
        if (available == null)
            throw new InvalidOperationException("EPLAN did not return the available property arrangements.");
        foreach (object schema in available)
            if (schema != null && object.Equals(Get(schema, "ID"), selectedId) && IsConductorName(schema))
                return true;
        return false;
    }

    private static bool IsConductorName(object schema)
    {
        return string.Equals(Convert.ToString(Get(schema, "Name")).Trim(), "Conductor", StringComparison.OrdinalIgnoreCase);
    }

    private static string PointLabel(object point)
    {
        string id = Convert.ToString(Get(point, "ObjectIdentifier"));
        object page = Get(point, "Page");
        string pageName = page == null ? "(no page)" : Convert.ToString(Get(page, "Name"));
        object location = Get(point, "Location");
        return "Page " + pageName + " | Point " + id + " | Position " + Convert.ToString(location);
    }

    private static string TargetArrangementName(object point)
    {
        object value = Get(Get(point, "Properties"), "CONNECTION_WIRENUMBER");
        if (Convert.ToBoolean(Get(value, "IsEmpty")))
            return ARRANGEMENT_NAME;
        string colorNumber = Convert.ToString(Call(value, "ToString", Type.EmptyTypes));
        return string.Equals(colorNumber.Trim(), "SD", StringComparison.OrdinalIgnoreCase)
            ? SD_ARRANGEMENT_NAME : ARRANGEMENT_NAME;
    }

    private static List<object> CollectPoints(object selection, Type pointType, bool selectedPages)
    {
        var points = new List<object>();
        Type groupType = ApiType("DataModel.Group", "DataModel");
        if (selectedPages)
        {
            Array pages = Call(selection, "GetSelectedPages", Type.EmptyTypes) as Array;
            if (pages == null) throw new InvalidOperationException("EPLAN did not return selected pages.");
            var visited = new List<object>();
            foreach (object page in pages)
            {
                if (page == null || visited.Contains(page)) continue;
                visited.Add(page);
                AddPoints(points, Get(page, "AllPlacements") as Array, pointType, groupType);
            }
        }
        else
        {
            AddPoints(points, Get(selection, "Selection") as Array, pointType, groupType);
        }
        return points;
    }

    internal static void AddPoints(List<object> points, Array objects, Type pointType, Type groupType)
    {
        if (objects == null) throw new InvalidOperationException("EPLAN did not return a placement/selection array.");
        var pending = new Queue<object>();
        var visited = new List<object>();
        foreach (object item in objects) pending.Enqueue(item);
        while (pending.Count > 0)
        {
            object item = pending.Dequeue();
            if (item == null || visited.Contains(item)) continue;
            visited.Add(item);
            if (pointType.IsInstanceOfType(item) && !points.Contains(item))
                points.Add(item);
            if (!groupType.IsInstanceOfType(item)) continue;
            Array children = Get(item, "SubPlacements") as Array;
            if (children == null)
                throw new InvalidOperationException("EPLAN did not return a selected group's child placements.");
            foreach (object child in children) pending.Enqueue(child);
        }
    }

    internal static void ChangePoint(object point, object target, object manager)
    {
        // EPLAN cannot safely abort an API transaction inside an internal transaction.
        if (Convert.ToBoolean(Get(manager, "IsEplanTransactionRunning")))
            throw new UnsafeTransactionException("An internal EPLAN transaction is active. No further points were processed. Finish the current interaction and retry.");

        object transaction = Call(manager, "CreateTransaction", Type.EmptyTypes);
        IDisposable disposable = transaction as IDisposable;
        if (disposable == null)
            throw new UnsafeTransactionException("EPLAN returned a transaction without deterministic cleanup. Processing stopped.");
        try
        {
            try
            {
                object location = Get(point, "Location");
                if (!IsTarget(Get(point, "SymbolVariant")))
                    Set(point, "SymbolVariant", target);
                ApplyTargetArrangement(point);
                if (Convert.ToBoolean(Get(transaction, "IsImplicitEplanTransactionCommited")))
                    throw new UnsafeTransactionException("EPLAN committed an internal transaction during the symbol change. Rollback cannot be guaranteed; inspect this point before retrying.");
                if (!IsTarget(Get(point, "SymbolVariant")) || !HasTargetArrangement(point) ||
                    !object.Equals(location, Get(point, "Location")))
                    throw new InvalidOperationException("Symbol, property arrangement, or position readback did not match the requested change.");
                Call(transaction, "Commit", Type.EmptyTypes);
            }
            catch (Exception ex)
            {
                try
                {
                    Call(transaction, "Abort", Type.EmptyTypes);
                }
                catch (Exception rollbackError)
                {
                    throw new UnsafeTransactionException("A point failed and rollback could not be confirmed. Inspect the last point; processing stopped.\n" +
                        ErrorText(ex) + "\nRollback: " + ErrorText(rollbackError));
                }
                throw;
            }
        }
        finally
        {
            try { disposable.Dispose(); }
            catch (Exception ex)
            {
                throw new UnsafeTransactionException("Transaction cleanup failed; the last point's state must be checked. Processing stopped.\n" + ErrorText(ex));
            }
        }
    }

    private static bool HasTargetArrangement(object point)
    {
        object selected = Get(Get(point, "PropertyPlacementsSchemas"), "Selected");
        return selected != null &&
            string.Equals(Convert.ToString(Get(selected, "Name")), TargetArrangementName(point), StringComparison.Ordinal);
    }

    private static void ApplyTargetArrangement(object point)
    {
        string arrangementName = TargetArrangementName(point);
        object schemas = Get(point, "PropertyPlacementsSchemas");
        Array available = Get(schemas, "All") as Array;
        if (available == null)
            throw new InvalidOperationException("EPLAN did not return the available property arrangements.");
        foreach (object schema in available)
        {
            if (schema != null &&
                string.Equals(Convert.ToString(Get(schema, "Name")), arrangementName, StringComparison.Ordinal))
            {
                Set(schemas, "Selected", schema);
                return;
            }
        }
        throw new InvalidOperationException("Property arrangement '" + arrangementName +
            "' is not available for this point's SPECIAL / CDPNG symbol. " +
            "The point's changes will be rolled back.");
    }

    private static bool IsTarget(object variant)
    {
        if (variant == null || !Convert.ToBoolean(Get(variant, "IsValid")) ||
            !string.Equals(Convert.ToString(Get(variant, "SymbolLibraryName")), LIBRARY_NAME, StringComparison.OrdinalIgnoreCase) ||
            Convert.ToInt32(Get(variant, "VariantNr")) != VARIANT_NUMBER)
            return false;

        object symbol = Get(variant, "Parent");
        object number = Get(Get(symbol, "Properties"), "SYMB_NR");
        return Convert.ToInt32(Call(number, "ToInt", Type.EmptyTypes)) == SYMBOL_NUMBER &&
            string.Equals(Convert.ToString(Get(symbol, "Name")), SYMBOL_NAME, StringComparison.OrdinalIgnoreCase);
    }

    private static Type ApiType(string name, string assembly)
    {
        string fullName = "Eplan.EplApi." + name;
        Type type = Type.GetType(fullName + ", Eplan.EplApi." + assembly + "u", false);
        if (type == null)
            throw new InvalidOperationException("Required EPLAN API type is unavailable: " + fullName + ". Check API installation/licensing.");
        return type;
    }

    private static IDisposable CreateDisposable(Type type)
    {
        IDisposable instance = Activator.CreateInstance(type) as IDisposable;
        if (instance == null)
            throw new InvalidOperationException(type.FullName + " does not support deterministic cleanup.");
        return instance;
    }

    private static object Get(object instance, string name)
    {
        if (instance == null) throw new InvalidOperationException("Cannot read " + name + " from a missing EPLAN object.");
        PropertyInfo property = FindProperty(instance.GetType(), name);
        if (property == null || !property.CanRead) throw new MissingMemberException(instance.GetType().FullName, name);
        return property.GetValue(instance, null);
    }

    private static void Set(object instance, string name, object value)
    {
        PropertyInfo property = FindProperty(instance.GetType(), name);
        if (property == null || !property.CanWrite) throw new MissingMemberException(instance.GetType().FullName, name);
        property.SetValue(instance, value, null);
    }

    private static object Call(object instance, string name, Type[] parameterTypes, params object[] arguments)
    {
        for (Type type = instance.GetType(); type != null; type = type.BaseType)
        {
            MethodInfo method = type.GetMethod(name,
                BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly,
                null, parameterTypes, null);
            if (method != null) return method.Invoke(instance, arguments);
        }
        throw new MissingMethodException(instance.GetType().FullName, name);
    }

    private static PropertyInfo FindProperty(Type type, string name)
    {
        // EPLAN hides some base properties with more-specific return types.
        for (Type current = type; current != null; current = current.BaseType)
        {
            PropertyInfo property = current.GetProperty(name,
                BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly,
                null, null, Type.EmptyTypes, null);
            if (property != null) return property;
        }
        return null;
    }

    private static string ErrorText(Exception ex)
    {
        while (ex is TargetInvocationException && ex.InnerException != null) ex = ex.InnerException;
        return ex.Message;
    }

    private static void ShowError(string message)
    {
        MessageBox.Show(message, COMMAND_NAME, MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    private static void ShowReport(string message, bool hasErrors)
    {
        using (var dialog = new Form())
        using (var text = new TextBox())
        using (var close = new Button())
        {
            dialog.Text = COMMAND_NAME + (hasErrors ? " - errors reported" : " - complete");
            dialog.Width = 720;
            dialog.Height = 460;
            dialog.StartPosition = FormStartPosition.CenterScreen;
            text.Multiline = true;
            text.ReadOnly = true;
            text.ScrollBars = ScrollBars.Both;
            text.WordWrap = false;
            text.Dock = DockStyle.Fill;
            text.Text = message.Replace("\r\n", "\n").Replace("\n", Environment.NewLine);
            close.Text = "Close";
            close.Dock = DockStyle.Bottom;
            close.DialogResult = DialogResult.OK;
            dialog.Controls.Add(text);
            dialog.Controls.Add(close);
            dialog.AcceptButton = close;
            dialog.CancelButton = close;
            dialog.ShowDialog();
        }
    }

    private sealed class UnsafeTransactionException : Exception
    {
        public UnsafeTransactionException(string message) : base(message) { }
    }
}
