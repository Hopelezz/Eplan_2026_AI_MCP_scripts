using System;
using System.Collections.Generic;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Base;
using Eplan.EplApi.Gui;
using Eplan.EplApi.Scripting;

/* Load this script in EPLAN, copy address text to the Windows clipboard,
 * select PLC connection points or bus ports in the graphical editor, then
 * right-click "Paste Clipboard to Address". The clipboard text replaces
 * Address (20400). The [JEUS] PLCCPP arrangement is applied as needed.
 * Other selected objects are ignored. Each point is changed in a transaction.
 */
public class Clipboard_to_Address_Property
{
    private const string ActionName = "PasteClipboardToAddress";
    private const string MenuText = "Paste Clipboard to Address";
    private const string ArrangementName = "[JEUS] PLCCPP";

    [DeclareMenu]
    public void SetupContextMenu()
    {
        try
        {
            var location = new ContextMenuLocation { DialogName = "Editor", ContextMenuName = "Ged" };
            new Eplan.EplApi.Gui.ContextMenu().AddMenuItem(location, MenuText, ActionName, false, false);
        }
        catch (Exception ex)
        {
            MessageBox.Show("Could not register the context menu:\n" + ErrorText(ex),
                MenuText, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    [DeclareAction(ActionName)]
    public void PasteClipboardToAddress()
    {
        int changed = 0;
        int unchanged = 0;
        int arrangements = 0;
        int matched = 0;
        int ignored = 0;
        var failures = new List<string>();
        string stopped = null;
        string clipboardText;
        try
        {
            clipboardText = Clipboard.ContainsText()
                ? Clipboard.GetText(TextDataFormat.Text).Trim()
                : "";
        }
        catch (Exception ex)
        {
            clipboardText = "";
            stopped = "Could not read the Windows clipboard: " + ErrorText(ex);
        }
        if (stopped == null && clipboardText.Length == 0)
            stopped = "The clipboard does not contain address text.";

        try
        {
            if (stopped != null)
                throw new InvalidOperationException(stopped);

            string projectName = PathMap.SubstitutePath("$(PROJECTNAME)");
            if (string.IsNullOrEmpty(projectName) || projectName.Contains("$("))
                throw new InvalidOperationException("No project is currently open.");

            Type functionType = ApiType("DataModel.Function", "DataModel");
            Type selectionType = ApiType("HEServices.SelectionSet", "HEServices");
            using (IDisposable locking = CreateDisposable(ApiType("DataModel.LockingStep", "DataModel")))
            {
                object selection = Activator.CreateInstance(selectionType);
                Set(selection, "LockProjectByDefault", true);
                if (Call(selection, "GetCurrentProject", new[] { typeof(bool) }, false) == null)
                    throw new InvalidOperationException("No active project could be resolved.");
                Array items = Get(selection, "Selection") as Array;
                if (items == null)
                    throw new InvalidOperationException("EPLAN did not return the graphical-editor selection.");

                object manager = Activator.CreateInstance(ApiType("DataModel.TransactionManager", "DataModel"));
                var visited = new List<object>();
                int index = 0;
                foreach (object item in items)
                {
                    index++;
                    if (item == null || visited.Contains(item)) continue;
                    visited.Add(item);
                    if (!functionType.IsInstanceOfType(item))
                    {
                        ignored++;
                        continue;
                    }

                    string label = "Selection item " + index;
                    try
                    {
                        if (!Convert.ToBoolean(Get(item, "IsValid")))
                            throw new InvalidOperationException("The selected object is no longer valid.");
                        string category = Convert.ToString(Get(item, "FunctionCategory"));
                        if (category != "PLCTerminal" && category != "PLCTerminalFluid")
                        {
                            ignored++;
                            continue;
                        }

                        matched++;
                        label = PointLabel(item);
                        PointResult result = ChangePoint(item, manager, clipboardText);
                        if (result.AddressChanged) changed++;
                        else unchanged++;
                        if (result.ArrangementChanged) arrangements++;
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

        if (changed > 0 || arrangements > 0)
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

        if (stopped != null || failures.Count > 0)
        {
            var report = new StringBuilder();
            report.AppendLine("Selected PLC connection points / bus ports: " + matched);
            report.AppendLine("Address fields updated from clipboard: " + changed);
            report.AppendLine("Address fields already matching clipboard: " + unchanged);
            report.AppendLine("Arrangements changed to " + ArrangementName + ": " + arrangements);
            report.AppendLine("Other selected objects ignored: " + ignored);
            if (stopped != null) report.AppendLine("\nProcessing stopped:\n" + stopped);
            if (failures.Count > 0) report.AppendLine("\nErrors:\n" + string.Join("\n", failures.ToArray()));
            MessageBox.Show(report.ToString(), MenuText, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private static PointResult ChangePoint(object point, object manager, string clipboardText)
    {
        object properties = Get(point, "Properties");
        object address = Get(properties, "FUNC_PLCADDRESS");
        string oldAddress = PropertyText(address);
        object schemas = Get(point, "PropertyPlacementsSchemas");
        object selected = Get(schemas, "Selected");
        bool arrangementChanged = selected == null ||
            !string.Equals(Convert.ToString(Get(selected, "Name")), ArrangementName, StringComparison.Ordinal);
        object target = arrangementChanged ? FindArrangement(schemas) : null;
        var result = new PointResult
        {
            AddressChanged = !string.Equals(oldAddress, clipboardText, StringComparison.Ordinal),
            ArrangementChanged = arrangementChanged
        };
        if (!result.AddressChanged && !arrangementChanged) return result;
        if (Convert.ToBoolean(Get(point, "IsReadOnly")))
            throw new InvalidOperationException("The point is read-only.");
        if (Convert.ToBoolean(Get(manager, "IsEplanTransactionRunning")))
            throw new UnsafeTransactionException("An internal EPLAN transaction is active; finish the current interaction and retry.");

        object transaction = Call(manager, "CreateTransaction", Type.EmptyTypes);
        IDisposable disposable = transaction as IDisposable;
        if (disposable == null)
            throw new UnsafeTransactionException("EPLAN returned a transaction without deterministic cleanup; processing stopped.");
        try
        {
            try
            {
                if (arrangementChanged) Set(schemas, "Selected", target);
                if (result.AddressChanged)
                {
                    Call(address, "Set", new[] { typeof(string) }, clipboardText);
                    if (!string.Equals(PropertyText(address), clipboardText, StringComparison.Ordinal))
                        throw new InvalidOperationException("Address readback did not match the clipboard text.");
                }
                if (Convert.ToBoolean(Get(transaction, "IsImplicitEplanTransactionCommited")))
                    throw new UnsafeTransactionException("EPLAN committed an internal transaction. Rollback cannot be guaranteed; inspect this point before retrying.");
                object current = Get(schemas, "Selected");
                if (current == null || !string.Equals(Convert.ToString(Get(current, "Name")), ArrangementName, StringComparison.Ordinal) ||
                    !string.Equals(PropertyText(address), result.AddressChanged ? clipboardText : oldAddress, StringComparison.Ordinal))
                    throw new InvalidOperationException("Address or arrangement readback did not match.");
                Call(transaction, "Commit", Type.EmptyTypes);
            }
            catch (Exception ex)
            {
                try { Call(transaction, "Abort", Type.EmptyTypes); }
                catch (Exception rollbackError)
                {
                    throw new UnsafeTransactionException("Rollback could not be confirmed; inspect this point. " +
                        ErrorText(ex) + " Rollback: " + ErrorText(rollbackError));
                }
                throw;
            }
        }
        finally
        {
            try { disposable.Dispose(); }
            catch (Exception ex)
            {
                throw new UnsafeTransactionException("Transaction cleanup failed; inspect this point. " + ErrorText(ex));
            }
        }
        return result;
    }

    private static object FindArrangement(object schemas)
    {
        Array available = Get(schemas, "All") as Array;
        if (available == null)
            throw new InvalidOperationException("EPLAN did not return available property arrangements.");
        foreach (object schema in available)
            if (schema != null && string.Equals(Convert.ToString(Get(schema, "Name")), ArrangementName, StringComparison.Ordinal))
                return schema;
        throw new InvalidOperationException("Property arrangement '" + ArrangementName + "' is unavailable; point not changed.");
    }

    private static string PropertyText(object value)
    {
        if (Convert.ToBoolean(Get(value, "IsEmpty"))) return "";
        return Convert.ToString(Call(value, "ToString", Type.EmptyTypes));
    }

    private static string PointLabel(object point)
    {
        object page = Get(point, "Page");
        return "Page " + (page == null ? "(none)" : Convert.ToString(Get(page, "Name"))) +
            " | Object " + Convert.ToString(Get(point, "ObjectIdentifier"));
    }

    private static Type ApiType(string name, string assembly)
    {
        string fullName = "Eplan.EplApi." + name;
        Type type = Type.GetType(fullName + ", Eplan.EplApi." + assembly + "u", false);
        if (type == null)
            throw new InvalidOperationException("Required EPLAN API type is unavailable: " + fullName);
        return type;
    }

    private static IDisposable CreateDisposable(Type type)
    {
        IDisposable instance = Activator.CreateInstance(type) as IDisposable;
        if (instance == null) throw new InvalidOperationException(type.FullName + " does not support deterministic cleanup.");
        return instance;
    }

    private static PropertyInfo FindProperty(Type type, string name)
    {
        for (Type current = type; current != null; current = current.BaseType)
        {
            PropertyInfo property = current.GetProperty(name,
                BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly,
                null, null, Type.EmptyTypes, null);
            if (property != null) return property;
        }
        return null;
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

    private static string ErrorText(Exception ex)
    {
        while (ex is TargetInvocationException && ex.InnerException != null) ex = ex.InnerException;
        return ex.Message;
    }

    private sealed class PointResult
    {
        public bool AddressChanged;
        public bool ArrangementChanged;
    }

    private sealed class UnsafeTransactionException : Exception
    {
        public UnsafeTransactionException(string message) : base(message) { }
    }
}
