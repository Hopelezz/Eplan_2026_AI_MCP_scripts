using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Base;
using Eplan.EplApi.Gui;
using Eplan.EplApi.Scripting;

/* Load via File -> Extras -> Interfaces -> Script: Load.
 * Select every placement belonging to one X67 module, including the PLC box,
 * terminals, plugs, support graphics, and texts. Right-click and choose the
 * required X67 model.
 *
 * Replacement actions:
 *   Variant A / 0 - X67DM1321
 *   Variant B / 1 - X67PS1300
 *   Variant C / 2 - X67UM1352
 *   Variant D / 3 - X67BC8331
 *
 * The macro's RX:5 / RY:3 reference point is inserted at X=20 mm, Y=280 mm.
 * The macro's Mod_Num / PS_Num value-set anchor is intentionally not used.
 * The old module DT is captured as its four identifying DT parts and applied
 * to the inserted device with NameService.RenameDevice.
 * All selected objects are captured before deletion. One UndoStep covers the
 * replacement; connection updates are deferred until the final inserted DT is
 * in place, and any failure rolls the complete operation back.
 * Set ShowTiming to true and reload the script to display a phase timing report.
 * Macro: $(MD_MACROS)\STD\PLC\Module_X67.ema.
 * Requires DataModel/HEServices API access. Test on a project copy first.
 */
public class Exchange_Macro_X67_Module
{
    private const string MacroPath = @"$(MD_MACROS)\STD\PLC\Module_X67.ema";
    private const string MenuText = "Replace with X67 Module";
    private const double MacroReferenceX = 4.0;
    private const double MacroReferenceY = 272.0;
    private static readonly bool ShowTiming = false;

    [DeclareMenu]
    public void SetupContextMenu()
    {
        try
        {
            var location = new ContextMenuLocation { DialogName = "Editor", ContextMenuName = "Ged" };
            var menu = new Eplan.EplApi.Gui.ContextMenu();
            menu.AddMenuItem(location, "Replace with X67DM1321 (Variant A)", "ReplaceSelectedX67DM1321", false, false);
            menu.AddMenuItem(location, "Replace with X67PS1300 (Variant B)", "ReplaceSelectedX67PS1300", false, false);
            menu.AddMenuItem(location, "Replace with X67UM1352 (Variant C)", "ReplaceSelectedX67UM1352", false, false);
            menu.AddMenuItem(location, "Replace with X67BC8331 (Variant D)", "ReplaceSelectedX67BC8331", false, false);
        }
        catch (Exception ex) { ShowError("Could not register the context menu:\n" + ErrorText(ex)); }
    }

    [DeclareAction("ReplaceSelectedX67DM1321")]
    public void ReplaceWithX67DM1321() { ReplaceSelection(0, "X67DM1321"); }

    [DeclareAction("ReplaceSelectedX67PS1300")]
    public void ReplaceWithX67PS1300() { ReplaceSelection(1, "X67PS1300"); }

    [DeclareAction("ReplaceSelectedX67UM1352")]
    public void ReplaceWithX67UM1352() { ReplaceSelection(2, "X67UM1352"); }

    [DeclareAction("ReplaceSelectedX67BC8331")]
    public void ReplaceWithX67BC8331() { ReplaceSelection(3, "X67BC8331"); }

    private void ReplaceSelection(int variant, string model)
    {
        bool committed = false;
        var timing = new Timing(ShowTiming);
        try
        {
            string projectName = PathMap.SubstitutePath("$(PROJECTNAME)");
            if (string.IsNullOrEmpty(projectName) || projectName.Contains("$("))
                throw new InvalidOperationException("No project is open.");
            string file = PathMap.SubstitutePath(MacroPath);
            if (file.Contains("$(") || !File.Exists(file))
                throw new FileNotFoundException("Macro not found. Check the EPLAN macro directory:\n" + file);

            Type placementType = ApiType("DataModel.Placement", "DataModel");
            Type functionType = ApiType("DataModel.Function", "DataModel");
            Type groupType = ApiType("DataModel.Group", "DataModel");
            Type namePartsType = ApiType("DataModel.FunctionBasePropertyList", "DataModel");
            using (IDisposable locking = (IDisposable)Activator.CreateInstance(ApiType("DataModel.LockingStep", "DataModel")))
            {
                object selection = Activator.CreateInstance(ApiType("HEServices.SelectionSet", "HEServices"));
                Set(selection, "LockProjectByDefault", true);
                if (Get(selection, "Document") == null)
                    throw new InvalidOperationException("Select the complete X67 module in the graphical editor.");
                BatchRequest batch = ReadSelection(Get(selection, "Selection") as Array,
                    placementType, functionType, groupType);
                timing.Mark("Project and selection");
                Call(batch.Page, "SmartLock", Type.EmptyTypes);
                object transactions = Activator.CreateInstance(ApiType("DataModel.TransactionManager", "DataModel"));
                if (Convert.ToBoolean(Get(transactions, "IsEplanTransactionRunning")))
                    throw new InvalidOperationException("An internal EPLAN transaction is active. Finish the current interaction and retry.");
                object manager = Activator.CreateInstance(ApiType("DataModel.UndoManager", "DataModel"));
                timing.Mark("Page lock and setup");
                using (IDisposable undoManagerLifetime = (IDisposable)manager)
                {
                    using (QuietModeStep quiet = new QuietModeStep(QuietModes.ShowNoDialogs))
                    {
                        ReplaceWithUndo(manager, batch, model, delegate(object original)
                        {
                            if (!Convert.ToBoolean(Get(original, "IsValid"))) return;
                            Call(original, "Remove", Type.EmptyTypes);
                            if (Convert.ToBoolean(Get(original, "IsValid")))
                                throw new InvalidOperationException("EPLAN did not remove a selected original.");
                        }, delegate(Request request)
                        {
                            timing.Mark("Remove originals");
                            Array inserted = InsertMacro(file, request, variant);
                            timing.Mark("Insert macro");
                            RenameInsertedDevice(inserted, groupType, functionType, namePartsType, request);
                            timing.Mark("Find and rename device");
                        });
                    }
                }
                timing.Mark("Finish undo and connection update");
                committed = true;
            }
            timing.Mark("Release locks");
            if (!new CommandLineInterpreter().Execute("gedRedraw"))
                throw new InvalidOperationException("EPLAN did not redraw the editor.");
            timing.Mark("Redraw");
            timing.Show();
        }
        catch (Exception ex)
        {
            ShowError((committed ? "Replacement committed; refresh the editor manually.\n\n" :
                "Replacement batch did not complete.\n\n") + ErrorText(ex));
        }
    }

    internal sealed class BatchRequest
    {
        internal readonly List<object> Originals = new List<object>();
        internal Request Replacement;
        internal object Page;
    }

    internal sealed class Request
    {
        internal object Page;
        internal PointD InsertionPoint;
        internal string DeviceTag;
        internal string Prefix;
        internal string Identifier;
        internal string Counter;
        internal string Suffix;
    }

    internal static BatchRequest ReadSelection(Array items, Type placementType,
        Type functionType, Type groupType)
    {
        if (items == null || items.Length == 0)
            throw new InvalidOperationException("Select the complete X67 module in the graphical editor.");
        var batch = new BatchRequest();
        var originals = new HashSet<object>();
        object module = null;
        foreach (object item in items)
        {
            if (item == null || !originals.Add(item)) continue;
            if (!placementType.IsInstanceOfType(item) || groupType.IsInstanceOfType(item) ||
                !Convert.ToBoolean(Get(item, "IsValid")) || Convert.ToBoolean(Get(item, "IsReadOnly")) ||
                Get(item, "Group") != null)
                throw new InvalidOperationException("Select only editable, ungrouped placements on one page.");
            object page = Get(item, "Page");
            if (page == null || (batch.Page != null && !object.Equals(batch.Page, page)))
                throw new InvalidOperationException("All selected objects must be placed on the same page.");
            batch.Page = page;
            batch.Originals.Add(item);
            if (!functionType.IsInstanceOfType(item)) continue;
            string category = Convert.ToString(Get(item, "FunctionCategory"));
            if (category == "Cable" || category == "Wire") continue;
            if (!string.Equals(category, "PLCBox", StringComparison.OrdinalIgnoreCase)) continue;
            if (module != null)
                throw new InvalidOperationException("Select only one X67 module per replacement.");
            module = item;
        }
        if (module == null)
            throw new InvalidOperationException("The selection contains no PLCBox module.");

        object properties = Get(module, "Properties");
        var request = new Request();
        request.Page = batch.Page;
        request.InsertionPoint = new PointD(MacroReferenceX, MacroReferenceY);
        request.DeviceTag = ReadDeviceTag(module);
        request.Prefix = ReadNamePart(properties, "FUNC_PREFIX");
        request.Identifier = ReadNamePart(properties, "FUNC_CODE");
        request.Counter = ReadNamePart(properties, "FUNC_COUNTER");
        request.Suffix = ReadNamePart(properties, "FUNC_SUFFIX");
        if (string.IsNullOrWhiteSpace(request.Identifier) || string.IsNullOrWhiteSpace(request.Counter))
            throw new InvalidOperationException("DT '" + request.DeviceTag +
                "' does not contain both a device identifier and counter.");
        batch.Replacement = request;
        return batch;
    }

    private static string ReadDeviceTag(object function)
    {
        string tag = Convert.ToString(Get(Get(function, "Properties"), "FUNC_DEVICETAG_FULL")).Trim();
        if (string.IsNullOrEmpty(tag) || tag.IndexOf('?', 0) >= 0)
            throw new InvalidOperationException("The selected module has an empty or incomplete DT.");
        return tag;
    }

    private static string ReadNamePart(object nameParts, string property)
    {
        try
        {
            return Convert.ToString(Get(nameParts, property));
        }
        catch (TargetInvocationException ex)
        {
            if (ex.InnerException == null ||
                ex.InnerException.GetType().Name != "EmptyPropertyException")
                throw;
            return string.Empty;
        }
    }

    private static Array InsertMacro(string file, Request request, int variant)
    {
        Type representation = ApiType("DataModel.MasterData.WindowMacro+Enums+RepresentationType", "DataModel");
        Type move = ApiType("HEServices.Insert+MoveKind", "HEServices");
        Type numeration = ApiType("DataModel.MasterData.WindowMacro+Enums+NumerationMode", "DataModel");
        object insert = Activator.CreateInstance(ApiType("HEServices.Insert", "HEServices"));
        return Call(insert, "WindowMacro", new[] { typeof(string), representation, typeof(int),
            ApiType("DataModel.Page", "DataModel"), typeof(PointD), move, numeration, typeof(bool) },
            file, Enum.Parse(representation, "Default"), variant, request.Page, request.InsertionPoint,
            Enum.Parse(move, "Absolute"), Enum.Parse(numeration, "None"), true) as Array;
    }

    private static void RenameInsertedDevice(Array inserted, Type groupType, Type functionType,
        Type namePartsType, Request request)
    {
        var objects = new List<object>();
        Collect(inserted, groupType, objects);
        if (objects.Count == 0) throw new InvalidOperationException("The macro inserted no objects.");
        object module = null;
        foreach (object item in objects)
        {
            if (!functionType.IsInstanceOfType(item)) continue;
            string category = Convert.ToString(Get(item, "FunctionCategory"));
            if (!string.Equals(category, "PLCBox", StringComparison.OrdinalIgnoreCase)) continue;
            if (module != null)
                throw new InvalidOperationException("The macro variant contains multiple PLCBox functions; cannot choose safely.");
            module = item;
        }
        if (module == null)
            throw new InvalidOperationException("The macro variant contains no PLCBox function.");

        object newNameParts = Get(module, "NameParts");
        SetNamePart(newNameParts, "FUNC_PREFIX", request.Prefix);
        SetNamePart(newNameParts, "FUNC_CODE", request.Identifier);
        SetNamePart(newNameParts, "FUNC_COUNTER", request.Counter);
        SetNamePart(newNameParts, "FUNC_SUFFIX", request.Suffix);

        Type nameServiceType = ApiType("HEServices.NameService", "HEServices");
        object nameService = Activator.CreateInstance(nameServiceType);
        Call(nameService, "RenameDevice",
            new[] { functionType, namePartsType, typeof(bool), typeof(bool) },
            module, newNameParts, false, true);
        string renamedTag = ReadDeviceTag(module);
        if (!string.Equals(renamedTag, request.DeviceTag, StringComparison.Ordinal))
            throw new InvalidOperationException("Inserted macro DT is '" + renamedTag +
                "' instead of old DT '" + request.DeviceTag + "'.");
    }

    private static void SetNamePart(object nameParts, string propertyName, string text)
    {
        PropertyInfo property = FindProperty(nameParts.GetType(), propertyName);
        if (property == null || !property.CanWrite)
            throw new MissingMemberException(nameParts.GetType().FullName, propertyName);
        object value = ConvertToPropertyValue(property.PropertyType, text);
        property.SetValue(nameParts, value, null);
    }

    private static object ConvertToPropertyValue(Type propertyType, string text)
    {
        if (propertyType.IsInstanceOfType(text)) return text;
        foreach (MethodInfo method in propertyType.GetMethods(BindingFlags.Public | BindingFlags.Static))
        {
            ParameterInfo[] parameters = method.GetParameters();
            if ((method.Name == "op_Implicit" || method.Name == "op_Explicit") &&
                method.ReturnType == propertyType && parameters.Length == 1 &&
                parameters[0].ParameterType == typeof(string))
                return method.Invoke(null, new object[] { text });
        }
        throw new InvalidOperationException("Cannot convert a string to " + propertyType.FullName + ".");
    }

    private static void Collect(Array items, Type groupType, List<object> result)
    {
        Collect(items, groupType, result, new HashSet<object>());
    }

    internal static void Collect(Array items, Type groupType, List<object> result, HashSet<object> visited)
    {
        if (items == null) return;
        foreach (object item in items)
        {
            if (item == null || !visited.Add(item)) continue;
            result.Add(item);
            if (groupType.IsInstanceOfType(item))
                Collect(Get(item, "SubPlacements") as Array, groupType, result, visited);
        }
    }

    private sealed class Timing
    {
        private readonly Stopwatch stopwatch;
        private readonly StringBuilder report;
        private long previous;

        internal Timing(bool enabled)
        {
            if (!enabled) return;
            stopwatch = Stopwatch.StartNew();
            report = new StringBuilder();
        }

        internal void Mark(string phase)
        {
            if (stopwatch == null) return;
            long elapsed = stopwatch.ElapsedMilliseconds;
            report.AppendLine(phase + ": " + (elapsed - previous) + " ms");
            previous = elapsed;
        }

        internal void Show()
        {
            if (stopwatch == null) return;
            report.AppendLine("Total: " + stopwatch.ElapsedMilliseconds + " ms");
            MessageBox.Show(report.ToString(), MenuText + " timing",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }

    internal static void ReplaceWithUndo(object manager, BatchRequest batch, string model,
        System.Action<object> removeOriginal, System.Action<Request> insertAndConfigure)
    {
        object undo = Call(manager, "CreateUndoStep", Type.EmptyTypes);
        using (IDisposable cleanup = (IDisposable)undo)
        // Recalculate connections once, after the entire delete/insert/rename batch.
        using (IDisposable deferredConnectionUpdate =
            (IDisposable)Activator.CreateInstance(ApiType("DataModel.DisableConnectionUpdateStep", "DataModel")))
        {
            Call(undo, "SetUndoDescription", new[] { typeof(string) }, MenuText + " " + model);
            try
            {
                foreach (object original in batch.Originals) removeOriginal(original);
                try
                {
                    insertAndConfigure(batch.Replacement);
                }
                catch (Exception ex)
                {
                    throw new InvalidOperationException("Device '" + batch.Replacement.DeviceTag +
                        "': " + ErrorText(ex), ex);
                }
            }
            catch (Exception ex)
            {
                try { Call(undo, "DoUndo", new[] { typeof(bool) }, false); }
                catch (Exception rollback)
                {
                    throw new InvalidOperationException("Undo rollback failed. Inspect the page before retrying.\n" +
                        ErrorText(ex) + "\nUndo: " + ErrorText(rollback), ex);
                }
                throw;
            }
        }
    }

    private static Type ApiType(string name, string assembly)
    {
        string fullName = "Eplan.EplApi." + name;
        Type type = Type.GetType(fullName + ", Eplan.EplApi." + assembly + "u", false);
        if (type == null) throw new InvalidOperationException("Required EPLAN API type is unavailable: " + fullName);
        return type;
    }

    private static PropertyInfo FindProperty(Type type, string name)
    {
        for (Type current = type; current != null; current = current.BaseType)
        {
            PropertyInfo property = current.GetProperty(name, BindingFlags.Public | BindingFlags.Instance |
                BindingFlags.DeclaredOnly, null, null, Type.EmptyTypes, null);
            if (property != null) return property;
        }
        return null;
    }

    private static object Get(object instance, string name)
    {
        if (instance == null) throw new InvalidOperationException("Cannot read " + name + " from a missing EPLAN object.");
        PropertyInfo property = FindProperty(instance.GetType(), name);
        if (property != null && property.CanRead) return property.GetValue(instance, null);
        FieldInfo field = instance.GetType().GetField(name, BindingFlags.Public | BindingFlags.Instance);
        if (field != null) return field.GetValue(instance);
        throw new MissingMemberException(instance.GetType().FullName, name);
    }

    private static void Set(object instance, string name, object value)
    {
        PropertyInfo property = FindProperty(instance.GetType(), name);
        if (property == null || !property.CanWrite) throw new MissingMemberException(instance.GetType().FullName, name);
        property.SetValue(instance, value, null);
    }

    private static object Call(object instance, string name, Type[] parameters, params object[] arguments)
    {
        for (Type type = instance.GetType(); type != null; type = type.BaseType)
        {
            MethodInfo method = type.GetMethod(name, BindingFlags.Public | BindingFlags.Instance |
                BindingFlags.DeclaredOnly, null, parameters, null);
            if (method != null) return method.Invoke(instance, arguments);
        }
        throw new MissingMethodException(instance.GetType().FullName, name);
    }

    private static string ErrorText(Exception ex)
    {
        while (ex is TargetInvocationException && ex.InnerException != null) ex = ex.InnerException;
        return ex.Message;
    }

    private static void ShowError(string message)
    {
        MessageBox.Show(message, MenuText, MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }
}
