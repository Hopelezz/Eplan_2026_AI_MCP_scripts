using System;
using System.Collections.Generic;
using System.Reflection;
using System.Windows.Forms;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Base;
using Eplan.EplApi.Gui;
using Eplan.EplApi.Scripting;

/* Load with File -> Extras -> Interfaces -> Script: Load.
 * Select terminals in the graphical editor, then right-click > Change Terminal Symbol.
 * IEC_symbol: X becomes X4_2; all other symbols become X. Initially uses Variant A.
 * Applies property arrangement [JEUS] X for X, or [JEUS] X4_2 for X4_2.
 * After redrawing, asks once whether to flip the converted terminals to Variant G.
 * No/closing keeps A. Other selected objects (including PLC points) are ignored.
 * Changes the existing symbol, retaining the terminal's logical definition.
 * Only errors are reported. Requires the DataModel/HEServices API and project symbols.
 */
public class Exchange_Symbol_Terminal_Extension
{
    private const string ActionName = "ChangeSelectedTerminalSymbol";
    private const string MenuText = "Change Terminal Symbol";
    private const string LibraryName = "IEC_symbol";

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
    public void ChangeSelectedTerminals()
    {
        var converted = new List<ConvertedTerminal>();
        var failures = new List<string>();
        object project = null;
        bool safeToFlip = true;
        try
        {
            CheckProject();
            using (IDisposable locking = CreateLock())
            {
                object selection = CreateSelection();
                if (Get(selection, "Document") == null)
                    throw new InvalidOperationException("Select terminals in the graphical editor first.");
                project = CurrentProject(selection);
                Array items = Get(selection, "Selection") as Array;
                if (items == null)
                    throw new InvalidOperationException("EPLAN did not return the graphical-editor selection.");
                ConvertTerminals(items, ApiType("DataModel.Function", "DataModel"), project,
                    CreateManager(), VariantResolver(project), converted, failures);
            }
        }
        catch (Exception ex)
        {
            safeToFlip = false;
            failures.Add("Conversion stopped: " + ErrorText(ex));
        }

        if (converted.Count > 0)
        {
            bool redrawn = Redraw(failures);
            if (safeToFlip && redrawn && MessageBox.Show(
                "Flip the converted terminals?\n\nYes: Variant G\nNo: keep Variant A",
                MenuText, MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                MessageBoxDefaultButton.Button2) == DialogResult.Yes)
            {
                try
                {
                    CheckProject();
                    // The preview prompt must not hold project locks or an API transaction.
                    using (IDisposable locking = CreateLock())
                    {
                        object current = CurrentProject(CreateSelection());
                        if (!object.Equals(project, current))
                            throw new InvalidOperationException("The active project changed. Converted terminals remain in Variant A.");
                        FlipTerminals(converted, current, CreateManager(), VariantResolver(current), failures);
                    }
                }
                catch (Exception ex) { failures.Add("Flipping stopped: " + ErrorText(ex)); }
                Redraw(failures);
            }
        }
        if (failures.Count > 0) ShowError(string.Join("\n\n", failures.ToArray()));
    }

    internal sealed class ConvertedTerminal
    {
        internal object Terminal;
        internal object Identifier;
        internal string Symbol;
    }

    internal static void ConvertTerminals(Array items, Type functionType, object project, object manager,
        Func<string, int, object> resolve, List<ConvertedTerminal> converted, List<string> failures)
    {
        var visited = new List<object>();
        int matched = 0;
        int index = 0;
        foreach (object terminal in items)
        {
            index++;
            if (terminal == null || !functionType.IsInstanceOfType(terminal) || visited.Contains(terminal)) continue;
            visited.Add(terminal);
            string label = "Selection item " + index;
            try
            {
                if (!IsTerminal(terminal)) continue;
                if (Get(terminal, "Page") == null) continue;
                matched++;
                label = TerminalLabel(terminal);
                ValidateTerminal(terminal, project);
                string current = SymbolName(Get(terminal, "SymbolVariant"));
                string targetName = string.Equals(current, "X", StringComparison.OrdinalIgnoreCase) ? "X4_2" : "X";
                ChangeTerminal(terminal, resolve(targetName, 0), manager);
                converted.Add(new ConvertedTerminal
                {
                    Terminal = terminal,
                    Identifier = Get(terminal, "ObjectIdentifier"),
                    Symbol = targetName
                });
            }
            catch (UnsafeTransactionException ex) { throw new UnsafeTransactionException(label + ": " + ex.Message); }
            catch (Exception ex) { failures.Add(label + ": " + ErrorText(ex)); }
        }
        if (matched == 0)
            failures.Add("No placed terminals are selected. Select terminals in the graphical editor and try again.");
    }

    internal static void FlipTerminals(List<ConvertedTerminal> converted, object project, object manager,
        Func<string, int, object> resolve, List<string> failures)
    {
        foreach (ConvertedTerminal item in converted)
        {
            string label = "Terminal " + Convert.ToString(item.Identifier);
            try
            {
                object terminal = item.Terminal;
                ValidateTerminal(terminal, project);
                label = TerminalLabel(terminal);
                if (!object.Equals(item.Identifier, Get(terminal, "ObjectIdentifier")) ||
                    !IsVariant(Get(terminal, "SymbolVariant"), item.Symbol, 0))
                    throw new InvalidOperationException("The terminal changed after conversion; it was not flipped.");
                ChangeTerminal(terminal, resolve(item.Symbol, 6), manager);
            }
            catch (UnsafeTransactionException ex) { throw new UnsafeTransactionException(label + ": " + ex.Message); }
            catch (Exception ex) { failures.Add(label + ": " + ErrorText(ex)); }
        }
    }

    private static bool IsTerminal(object terminal)
    {
        string category = Convert.ToString(Get(terminal, "FunctionCategory"));
        return category == "Terminal" || category == "IsolatingTerminal";
    }

    private static void ValidateTerminal(object terminal, object project)
    {
        if (!Convert.ToBoolean(Get(terminal, "IsValid")))
            throw new InvalidOperationException("The terminal is no longer valid.");
        if (!IsTerminal(terminal) || Get(terminal, "Page") == null ||
            !object.Equals(project, Get(terminal, "Project")))
            throw new InvalidOperationException("The object is no longer a placed terminal in the original project.");
        if (Convert.ToBoolean(Get(terminal, "IsReadOnly")))
            throw new InvalidOperationException("The terminal is read-only.");
    }

    private static void ChangeTerminal(object terminal, object target, object manager)
    {
        string symbol = SymbolName(target);
        string arrangementName = string.Equals(symbol, "X4_2", StringComparison.OrdinalIgnoreCase)
            ? "[JEUS] X4_2" : "[JEUS] X";
        int variant = Convert.ToInt32(Get(target, "VariantNr"));
        if (!IsVariant(target, symbol, variant))
            throw new InvalidOperationException("The requested project symbol variant is unavailable.");
        if (Convert.ToBoolean(Get(manager, "IsEplanTransactionRunning")))
            throw new UnsafeTransactionException("An internal EPLAN transaction is active; finish the current interaction and retry.");

        object transaction = Call(manager, "CreateTransaction", Type.EmptyTypes);
        IDisposable disposable = transaction as IDisposable;
        if (disposable == null)
            throw new UnsafeTransactionException("EPLAN returned a transaction without deterministic cleanup; inspect the terminal.");
        try
        {
            try
            {
                object id = Get(terminal, "ObjectIdentifier");
                object location = Get(terminal, "Location");
                object page = Get(terminal, "Page");
                object name = Get(terminal, "Name");
                object definition = Get(Get(terminal, "FunctionDefinition"), "Id");
                // false retains the terminal's logical definition and connection-point data.
                Call(terminal, "SetSymbolVariant", new[] { target.GetType(), typeof(bool) }, target, false);
                ApplyArrangement(terminal, arrangementName);
                if (Convert.ToBoolean(Get(transaction, "IsImplicitEplanTransactionCommited")))
                    throw new UnsafeTransactionException("EPLAN committed an internal transaction; rollback cannot be guaranteed. Inspect this terminal.");
                object selected = Get(Get(terminal, "PropertyPlacementsSchemas"), "Selected");
                if (!IsVariant(Get(terminal, "SymbolVariant"), symbol, variant) ||
                    selected == null ||
                    !string.Equals(Convert.ToString(Get(selected, "Name")), arrangementName, StringComparison.Ordinal) ||
                    !object.Equals(id, Get(terminal, "ObjectIdentifier")) ||
                    !object.Equals(location, Get(terminal, "Location")) ||
                    !object.Equals(page, Get(terminal, "Page")) ||
                    !object.Equals(name, Get(terminal, "Name")) ||
                    !object.Equals(definition, Get(Get(terminal, "FunctionDefinition"), "Id")))
                    throw new InvalidOperationException("Symbol/property arrangement readback or terminal identity, location, name, or logical definition changed unexpectedly.");
                Call(transaction, "Commit", Type.EmptyTypes);
            }
            catch (Exception ex)
            {
                try { Call(transaction, "Abort", Type.EmptyTypes); }
                catch (Exception rollbackError)
                {
                    throw new UnsafeTransactionException("Rollback failed; inspect this terminal. " +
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
                throw new UnsafeTransactionException("Transaction cleanup failed; inspect this terminal. " + ErrorText(ex));
            }
        }
    }

    private static void ApplyArrangement(object terminal, string name)
    {
        object schemas = Get(terminal, "PropertyPlacementsSchemas");
        Array available = Get(schemas, "All") as Array;
        if (available == null)
            throw new InvalidOperationException("EPLAN did not return available property arrangements.");
        foreach (object schema in available)
        {
            if (schema == null || !string.Equals(Convert.ToString(Get(schema, "Name")), name, StringComparison.Ordinal))
                continue;
            PropertyInfo selected = FindProperty(schemas.GetType(), "Selected");
            if (selected == null || !selected.CanWrite)
                throw new MissingMemberException(schemas.GetType().FullName, "Selected");
            selected.SetValue(schemas, schema, null);
            return;
        }
        throw new InvalidOperationException("Property arrangement '" + name +
            "' is unavailable for the target symbol/variant. This terminal's change will be rolled back.");
    }

    private static Func<string, int, object> VariantResolver(object project)
    {
        Type libraryType = ApiType("DataModel.MasterData.SymbolLibrary", "DataModel");
        Type symbolType = ApiType("DataModel.MasterData.Symbol", "DataModel");
        Type variantType = ApiType("DataModel.MasterData.SymbolVariant", "DataModel");
        object library = null;
        var cache = new Dictionary<string, object>();
        return delegate(string name, int number)
        {
            string key = name + ":" + number;
            object target;
            if (cache.TryGetValue(key, out target)) return target;
            if (library == null)
            {
                library = Activator.CreateInstance(libraryType);
                Call(library, "Initialize", new[] { ApiType("DataModel.Project", "DataModel"), typeof(string) },
                    project, LibraryName);
            }
            object symbol = Activator.CreateInstance(symbolType);
            Call(symbol, "Initialize", new[] { libraryType, typeof(string) }, library, name);
            target = Activator.CreateInstance(variantType);
            Call(target, "Initialize", new[] { symbolType, typeof(int) }, symbol, number);
            if (!IsVariant(target, name, number))
                throw new InvalidOperationException(LibraryName + " / " + name + " / Variant " +
                    (number == 0 ? "A" : "G") + " is unavailable in this project.");
            cache.Add(key, target);
            return target;
        };
    }

    private static string SymbolName(object variant)
    {
        if (variant == null || !Convert.ToBoolean(Get(variant, "IsValid")))
            throw new InvalidOperationException("The symbol variant is missing or invalid.");
        return Convert.ToString(Get(Get(variant, "Parent"), "Name"));
    }

    private static bool IsVariant(object variant, string name, int number)
    {
        return variant != null && Convert.ToBoolean(Get(variant, "IsValid")) &&
            string.Equals(Convert.ToString(Get(variant, "SymbolLibraryName")), LibraryName, StringComparison.OrdinalIgnoreCase) &&
            string.Equals(SymbolName(variant), name, StringComparison.OrdinalIgnoreCase) &&
            Convert.ToInt32(Get(variant, "VariantNr")) == number;
    }

    private static string TerminalLabel(object terminal)
    {
        return "Page " + Convert.ToString(Get(Get(terminal, "Page"), "Name")) +
            " | Terminal " + Convert.ToString(Get(terminal, "Name")) +
            " | Object " + Convert.ToString(Get(terminal, "ObjectIdentifier"));
    }

    private static void CheckProject()
    {
        string name = PathMap.SubstitutePath("$(PROJECTNAME)");
        if (string.IsNullOrEmpty(name) || name.Contains("$("))
            throw new InvalidOperationException("No project is currently open.");
    }

    private static object CreateSelection()
    {
        object selection = Activator.CreateInstance(ApiType("HEServices.SelectionSet", "HEServices"));
        PropertyInfo property = FindProperty(selection.GetType(), "LockProjectByDefault");
        if (property == null || !property.CanWrite)
            throw new MissingMemberException(selection.GetType().FullName, "LockProjectByDefault");
        property.SetValue(selection, true, null);
        return selection;
    }

    private static object CurrentProject(object selection)
    {
        object project = Call(selection, "GetCurrentProject", new[] { typeof(bool) }, false);
        if (project == null) throw new InvalidOperationException("No active project could be resolved.");
        return project;
    }

    private static object CreateManager()
    {
        return Activator.CreateInstance(ApiType("DataModel.TransactionManager", "DataModel"));
    }

    private static IDisposable CreateLock()
    {
        IDisposable locking = Activator.CreateInstance(ApiType("DataModel.LockingStep", "DataModel")) as IDisposable;
        if (locking == null) throw new InvalidOperationException("EPLAN project locking does not support deterministic cleanup.");
        return locking;
    }

    private static bool Redraw(List<string> failures)
    {
        try
        {
            if (!new CommandLineInterpreter().Execute("gedRedraw"))
                throw new InvalidOperationException("EPLAN did not redraw the editor.");
            return true;
        }
        catch (Exception ex)
        {
            failures.Add("Changes may be saved, but refreshing failed. Refresh the editor manually. " + ErrorText(ex));
            return false;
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
            PropertyInfo property = current.GetProperty(name,
                BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly,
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

    private static object Call(object instance, string name, Type[] parameterTypes, params object[] arguments)
    {
        for (Type type = instance.GetType(); type != null; type = type.BaseType)
        {
            MethodInfo method = type.GetMethod(name,
                BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly, null, parameterTypes, null);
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

    private sealed class UnsafeTransactionException : Exception
    {
        public UnsafeTransactionException(string message) : base(message) { }
    }
}
