using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Base;
using Eplan.EplApi.Gui;
using Eplan.EplApi.Scripting;

/* Load via File -> Extras -> Interfaces -> Script: Load.
 * Select ungrouped devices, one Path Function Text per device, and their
 * support graphics. Right-click > Replace with Sensor / Actuator.
 * Multiple sets must be side-by-side on one page. Devices and texts are sorted
 * independently by insertion-point X and paired left-to-right, NOT by selection order.
 * Unequal counts or equal X coordinates within either list are rejected before changes.
 * Selected cables and wire/connection-definition points are support objects,
 * not additional devices. They are deleted along with the other selected originals.
 * The device number is read from DT (full, without project structures).
 * The source function category selects the macro variant:
 * ProximitySwitch=A, Valve=B, LightBarrier=D, StopSwitch=E.
 * The numeric suffix of the device tag selects the LBL value set.
 * LGTH always uses the value set NAMED "5", not the fifth record.
 * Macro: $(MD_MACROS)\STD\N\SM\Sensor_Actuators.ema.
 * Its saved insertion point is placed at the original device's Location.
 * The macro must contain one Path Function Text and placeholders LBL and LGTH
 * (names #<LBL>/<LBL>/LBL and #<LGTH>/<LGTH>/LGTH are accepted).
 * Original multilingual path text replaces the macro's path text after applying
 * value sets. The old DT is consumed for LBL, NOT copied to the new device.
 * Data is captured first, then selected originals are deleted before insertion
 * to avoid EPLAN's prohibition on placing identical symbols on top of each other.
 * All pairs are captured before deletion. One UndoStep covers the ENTIRE batch;
 * any failure undoes all replacements without offering an incomplete Redo.
 * No outer transaction surrounds macro insertion.
 * Requires DataModel/HEServices API access. Test on a project copy first.
 */
public class Exchange_Macro_SensorActuator
{
    private const string ActionName = "ReplaceSelectedSensorActuator";
    private const string MenuText = "Replace with Sensor / Actuator";
    private const string MacroPath = @"$(MD_MACROS)\STD\N\SM\Sensor_Actuators.ema";

    [DeclareMenu]
    public void SetupContextMenu()
    {
        try
        {
            var location = new ContextMenuLocation { DialogName = "Editor", ContextMenuName = "Ged" };
            new Eplan.EplApi.Gui.ContextMenu().AddMenuItem(location, MenuText, ActionName, false, false);
        }
        catch (Exception ex) { ShowError("Could not register the context menu:\n" + ErrorText(ex)); }
    }

    [DeclareAction(ActionName)]
    public void ReplaceSelection()
    {
        bool committed = false;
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
            Type pathTextType = ApiType("DataModel.Graphics.PathText", "DataModel");
            Type groupType = ApiType("DataModel.Group", "DataModel");
            Type placeholderType = ApiType("DataModel.Graphics.PlaceHolder", "DataModel");
            using (IDisposable locking = (IDisposable)Activator.CreateInstance(ApiType("DataModel.LockingStep", "DataModel")))
            {
                object selection = Activator.CreateInstance(ApiType("HEServices.SelectionSet", "HEServices"));
                Set(selection, "LockProjectByDefault", true);
                if (Get(selection, "Document") == null)
                    throw new InvalidOperationException("Select the device and path function text in the graphical editor.");
                BatchRequest batch = ReadSelection(Get(selection, "Selection") as Array,
                    placementType, functionType, pathTextType, groupType);
                Call(batch.Page, "SmartLock", Type.EmptyTypes);
                object transactions = Activator.CreateInstance(ApiType("DataModel.TransactionManager", "DataModel"));
                if (Convert.ToBoolean(Get(transactions, "IsEplanTransactionRunning")))
                    throw new InvalidOperationException("An internal EPLAN transaction is active. Finish the current interaction and retry.");
                object manager = Activator.CreateInstance(ApiType("DataModel.UndoManager", "DataModel"));
                using (IDisposable undoManagerLifetime = (IDisposable)manager)
                {
                    ReplaceWithUndo(manager, batch, delegate(object original)
                    {
                        Call(original, "Remove", Type.EmptyTypes);
                        if (Convert.ToBoolean(Get(original, "IsValid")))
                            throw new InvalidOperationException("EPLAN did not remove a selected original.");
                    }, delegate(Request request)
                    {
                        Array inserted = InsertMacro(file, request);
                        ConfigureMacro(inserted, groupType, pathTextType, placeholderType, request.Label, request.Text);
                    });
                }
                committed = true;
            }
            if (!new CommandLineInterpreter().Execute("gedRedraw"))
                throw new InvalidOperationException("EPLAN did not redraw the editor.");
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
        internal readonly List<Request> Replacements = new List<Request>();
        internal object Page;
    }

    internal sealed class Request
    {
        internal object Page;
        internal object Location;
        internal object Text;
        internal int Variant;
        internal string Label;
        internal string DeviceTag;
    }

    internal static BatchRequest ReadSelection(Array items, Type placementType, Type functionType, Type pathTextType, Type groupType)
    {
        if (items == null || items.Length == 0)
            throw new InvalidOperationException("Select devices and one Path Function Text per device.");
        var batch = new BatchRequest();
        var functions = new List<object>();
        var texts = new List<object>();
        foreach (object item in items)
        {
            if (item == null || batch.Originals.Contains(item)) continue;
            if (!placementType.IsInstanceOfType(item) || groupType.IsInstanceOfType(item) || !Convert.ToBoolean(Get(item, "IsValid")) ||
                Convert.ToBoolean(Get(item, "IsReadOnly")) || Get(item, "Group") != null)
                throw new InvalidOperationException("Select only editable, ungrouped placements on one page.");
            object page = Get(item, "Page");
            if (page == null || (batch.Page != null && !object.Equals(batch.Page, page)))
                throw new InvalidOperationException("All selected objects must be placed on the same page.");
            batch.Page = page;
            if (functionType.IsInstanceOfType(item))
            {
                string category = Convert.ToString(Get(item, "FunctionCategory"));
                if (category != "Cable" && category != "Wire")
                    functions.Add(item);
            }
            if (pathTextType.IsInstanceOfType(item)) texts.Add(item);
            batch.Originals.Add(item);
        }
        if (functions.Count == 0 || functions.Count != texts.Count)
            throw new InvalidOperationException("Select one Path Function Text per device. Found " +
                functions.Count + " devices and " + texts.Count + " Path Function Texts.");
        SortLeftToRight(functions, "Devices");
        SortLeftToRight(texts, "Path Function Texts");
        for (int i = 0; i < functions.Count; i++)
        {
            var request = new Request();
            request.Page = batch.Page;
            request.DeviceTag = Convert.ToString(Get(Get(functions[i], "Properties"), "FUNC_DEVICETAG_FULL"));
            request.Label = ParseLabel(request.DeviceTag);
            string category = Convert.ToString(Get(functions[i], "FunctionCategory"));
            request.Variant = MacroVariantForCategory(category);
            request.Location = Get(functions[i], "Location");
            request.Text = Get(texts[i], "Contents");
            if (request.Text == null || string.IsNullOrWhiteSpace(Convert.ToString(request.Text)))
                throw new InvalidOperationException("The Path Function Text paired with device '" + request.DeviceTag + "' is empty.");
            batch.Replacements.Add(request);
        }
        return batch;
    }

    private static void SortLeftToRight(List<object> items, string label)
    {
        if (items.Count < 2) return;
        foreach (object item in items) PositionX(item);
        items.Sort(delegate(object left, object right) { return PositionX(left).CompareTo(PositionX(right)); });
        for (int i = 1; i < items.Count; i++)
            if (PositionX(items[i - 1]) == PositionX(items[i]))
                throw new InvalidOperationException(label + " share an X coordinate. Select side-by-side sets; " +
                    "multiple rows/stacked sets cannot be paired safely.");
    }

    private static double PositionX(object placement)
    {
        double x = Convert.ToDouble(Get(Get(placement, "Location"), "X"));
        if (double.IsNaN(x) || double.IsInfinity(x))
            throw new InvalidOperationException("A selected object's X coordinate is invalid.");
        return x;
    }

    internal static string ParseLabel(string tag)
    {
        Match match = Regex.Match(tag == null ? "" : tag.Trim(), @"([0-9]+)$",
            RegexOptions.CultureInvariant);
        if (!match.Success)
            throw new InvalidOperationException("Unsupported DT '" + tag + "'. Expected a numeric suffix.");
        string label = match.Groups[1].Value.TrimStart('0');
        if (label.Length == 0) label = "0";
        return label;
    }

    internal static int MacroVariantForCategory(string category)
    {
        if (string.Equals(category, "ProximitySwitch", StringComparison.OrdinalIgnoreCase)) return 0;
        if (string.Equals(category, "Valve", StringComparison.OrdinalIgnoreCase)) return 1;
        if (string.Equals(category, "LightBarrier", StringComparison.OrdinalIgnoreCase)) return 3;
        if (string.Equals(category, "StopSwitch", StringComparison.OrdinalIgnoreCase)) return 4;
        throw new InvalidOperationException("Unsupported function category '" + category +
            "'. Expected ProximitySwitch, Valve, LightBarrier, or StopSwitch.");
    }

    private static Array InsertMacro(string file, Request request)
    {
        Type representation = ApiType("DataModel.MasterData.WindowMacro+Enums+RepresentationType", "DataModel");
        Type move = ApiType("HEServices.Insert+MoveKind", "HEServices");
        Type numeration = ApiType("DataModel.MasterData.WindowMacro+Enums+NumerationMode", "DataModel");
        object insert = Activator.CreateInstance(ApiType("HEServices.Insert", "HEServices"));
        return Call(insert, "WindowMacro", new[] { typeof(string), representation, typeof(int),
            ApiType("DataModel.Page", "DataModel"), typeof(PointD), move, numeration, typeof(bool) },
            file, Enum.Parse(representation, "Default"), request.Variant, request.Page, request.Location,
            Enum.Parse(move, "Absolute"), Enum.Parse(numeration, "None"), true) as Array;
    }

    internal static void ConfigureMacro(Array inserted, Type groupType, Type pathTextType,
        Type placeholderType, string label, object text)
    {
        var objects = new List<object>();
        Collect(inserted, groupType, objects);
        if (objects.Count == 0) throw new InvalidOperationException("The macro inserted no objects.");
        object targetText = null;
        object lbl = null;
        object length = null;
        foreach (object item in objects)
        {
            if (pathTextType.IsInstanceOfType(item))
            {
                if (targetText != null)
                    throw new InvalidOperationException("The macro has multiple Path Function Texts; cannot choose safely.");
                targetText = item;
            }
            if (!placeholderType.IsInstanceOfType(item)) continue;
            string name = Convert.ToString(Get(item, "Name")).Trim();
            if (name.StartsWith("#", StringComparison.Ordinal)) name = name.Substring(1);
            if (name.StartsWith("<", StringComparison.Ordinal) && name.EndsWith(">", StringComparison.Ordinal))
                name = name.Substring(1, name.Length - 2);
            if (name == "LBL")
            {
                if (lbl != null) throw new InvalidOperationException("The macro has multiple LBL placeholders.");
                lbl = item;
            }
            if (name == "LGTH")
            {
                if (length != null) throw new InvalidOperationException("The macro has multiple LGTH placeholders.");
                length = item;
            }
        }
        if (targetText == null || lbl == null || length == null)
            throw new InvalidOperationException("The macro must contain one Path Function Text and placeholders LBL and LGTH.");
        RequireRecord(lbl, label);
        RequireRecord(length, "5");
        Call(lbl, "ApplyRecord", new[] { typeof(string), typeof(bool) }, label, false);
        Call(length, "ApplyRecord", new[] { typeof(string), typeof(bool) }, "5", false);
        // Apply last: value sets may also assign the macro's default Sensor/Valve text.
        Set(targetText, "Contents", text);
        if (!string.Equals(Convert.ToString(Get(targetText, "Contents")), Convert.ToString(text), StringComparison.Ordinal))
            throw new InvalidOperationException("The macro's Path Function Text did not retain the original text.");
    }

    private static void Collect(Array items, Type groupType, List<object> result)
    {
        if (items == null) return;
        foreach (object item in items)
        {
            if (item == null || result.Contains(item)) continue;
            result.Add(item);
            if (groupType.IsInstanceOfType(item)) Collect(Get(item, "SubPlacements") as Array, groupType, result);
        }
    }

    private static void RequireRecord(object placeholder, string record)
    {
        if (!Convert.ToBoolean(Call(Get(placeholder, "ValueSets"), "Contains", new[] { typeof(string) }, record)))
            throw new InvalidOperationException("Placeholder '" + Convert.ToString(Get(placeholder, "Name")) +
                "' has no value set NAMED '" + record + "'.");
    }

    internal static void ReplaceWithUndo(object manager, BatchRequest batch,
        System.Action<object> removeOriginal, System.Action<Request> insertAndConfigure)
    {
        object undo = Call(manager, "CreateUndoStep", Type.EmptyTypes);
        using (IDisposable cleanup = (IDisposable)undo)
        {
            Call(undo, "SetUndoDescription", new[] { typeof(string) }, MenuText);
            try
            {
                foreach (object original in batch.Originals) removeOriginal(original);
                foreach (Request request in batch.Replacements)
                {
                    try { insertAndConfigure(request); }
                    catch (Exception ex)
                    {
                        throw new InvalidOperationException("Device '" + request.DeviceTag + "': " + ErrorText(ex), ex);
                    }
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
