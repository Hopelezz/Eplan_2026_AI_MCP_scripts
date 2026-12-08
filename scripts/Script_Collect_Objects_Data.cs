using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using Eplan.EplApi.Gui;
using Eplan.EplApi.Scripting;

/* Read-only selection diagnostic. Load via File -> Extras -> Interfaces -> Script: Load.
 * Select objects in the graphical editor, right-click > Collect Selected Object Context.
 * Also supports Script: Run through [Start]. No objects, properties, or selection are changed.
 * Copy Report or Save As exports the report only when requested.
 *
 * For replacement development, collect separate reports for the original selection,
 * a manually inserted macro Variation A, and a manually inserted macro Variation B.
 * Include their placeholder objects so variable names and ALL named value sets are reported.
 * Reports include project/object data: review before sharing.
 *
 * Includes every selected object, nested group contents and attached property placements.
 * Reports public non-indexed CLR getters, existing EPLAN properties (including used indexes),
 * key computed DT/text properties, and placeholder variable/value-set tables.
 * External references are summarized, not recursively followed across the project.
 * Unavailable getters are reported as ERROR; this is a diagnostic, not a project backup.
 */
public class Collect_Objects_Data
{
    private const string ActionName = "CollectSelectedObjectContext";
    private const string MenuText = "Collect Selected Object Context";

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

    [Start]
    public void Run() { Collect(); }

    [DeclareAction(ActionName)]
    public void Collect()
    {
        try
        {
            Type selectionType = Type.GetType("Eplan.EplApi.HEServices.SelectionSet, Eplan.EplApi.HEServicesu", false);
            if (selectionType == null) throw new InvalidOperationException("The EPLAN HEServices API is unavailable.");
            Type lockingType = Type.GetType("Eplan.EplApi.DataModel.LockingStep, Eplan.EplApi.DataModelu", false);
            if (lockingType == null) throw new InvalidOperationException("The EPLAN DataModel API is unavailable.");
            string report = CaptureSelection(selectionType, lockingType);
            ShowReport(report);
        }
        catch (Exception ex) { ShowError(ErrorText(ex)); }
    }

    internal static string CaptureSelection(Type selectionType, Type lockingType)
    {
        using (IDisposable locking = (IDisposable)Activator.CreateInstance(lockingType))
        {
            object selection = Activator.CreateInstance(selectionType);
            // Selection locking defaults to true, even when project locking is false.
            foreach (string name in new[] { "LockProjectByDefault", "LockSelectionByDefault" })
            {
                PropertyInfo property = FindProperty(selectionType, name);
                if (property == null || !property.CanWrite) throw new MissingMemberException(selectionType.FullName, name);
                property.SetValue(selection, false, null);
            }
            if (Read(selection, "Document") == null)
                throw new InvalidOperationException("Select objects in the graphical editor first.");
            return BuildReport(Read(selection, "Selection") as Array);
        }
    }

    internal static string BuildReport(Array selected)
    {
        if (selected == null || selected.Length == 0)
            throw new InvalidOperationException("No objects are selected.");
        return new SelectionReport().Build(selected);
    }

    private sealed class SelectionReport
    {
        private readonly StringBuilder output = new StringBuilder();
        private readonly List<object> objects = new List<object>();
        private readonly List<string> origins = new List<string>();
        private int errors;

        internal string Build(Array selected)
        {
            output.AppendLine("EPLAN SELECTED OBJECT CONTEXT - READ ONLY");
            output.AppendLine("Generated: " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture));
            output.AppendLine("Selection entries: " + selected.Length);
            output.AppendLine("Values are not truncated. Newlines/backslashes in values are escaped.");
            output.AppendLine("Only group contents and attached property placements are expanded.");
            output.AppendLine("Other referenced objects are summarized; select them explicitly for full details.");
            output.AppendLine();
            int entry = 0;
            foreach (object item in selected)
            {
                entry++;
                if (item == null) { output.AppendLine("Selection[" + entry + "] = <null>"); continue; }
                int number = Include(item, "Selection[" + entry + "]");
                output.AppendLine("Selection[" + entry + "] -> Object #" + number);
            }
            for (int i = 0; i < objects.Count; i++) DumpObject(objects[i], i + 1, origins[i]);
            output.AppendLine();
            output.AppendLine("Objects reported: " + objects.Count + "; read errors: " + errors);
            output.AppendLine("END OF REPORT");
            return output.ToString();
        }

        private int Include(object item, string origin)
        {
            int index = objects.IndexOf(item);
            if (index >= 0) return index + 1;
            objects.Add(item);
            origins.Add(origin);
            return objects.Count;
        }

        private void DumpObject(object item, int number, string origin)
        {
            output.AppendLine();
            output.AppendLine("=== Object #" + number + " | " + origin + " ===");
            output.AppendLine("Runtime type: " + item.GetType().FullName);
            output.AppendLine("Assembly: " + item.GetType().Assembly.FullName);
            output.AppendLine("-- Public CLR properties --");
            foreach (PropertyInfo property in ReadableProperties(item.GetType()))
            {
                if (property.Name == "Properties") continue;
                PropertyInfo captured = property;
                Attempt("  " + property.Name, delegate
                {
                    object value = captured.GetValue(item, null);
                    DumpValue("  " + captured.Name, value);
                    if (captured.Name == "SubPlacements" || captured.Name == "PropertyPlacements")
                    {
                        Array children = value as Array;
                        if (children == null && value != null)
                            throw new InvalidOperationException("Expected an array of child placements.");
                        if (children != null)
                            foreach (object child in children)
                                if (child != null)
                                    output.AppendLine("    -> Object #" + Include(child, "Object #" + number + "." + captured.Name));
                    }
                    if (captured.Name == "SymbolVariant" || captured.Name == "FunctionDefinition" ||
                        captured.Name == "NameParts" || captured.Name == "Pen" || captured.Name == "Location")
                        DumpDetails("  " + captured.Name, value);
                });
            }
            PropertyInfo properties = FindProperty(item.GetType(), "Properties");
            if (properties != null)
            {
                output.AppendLine("-- EPLAN properties --");
                Attempt("  Properties", delegate { DumpProperties(properties.GetValue(item, null)); });
            }
            if (FindProperty(item.GetType(), "NumberOfRecords") != null && FindField(item.GetType(), "Values") != null)
                Attempt("  Placeholder table", delegate { DumpPlaceholder(item); });
        }

        private void DumpValue(string label, object value)
        {
            Array array = value as Array;
            if (array == null)
            {
                output.AppendLine(label + " = " + Format(value));
                return;
            }
            output.AppendLine(label + " = " + value.GetType().FullName + " (count " + array.Length + ")");
            int index = 0;
            foreach (object element in array)
            {
                object captured = element;
                string elementLabel = label + "[" + index++ + "]";
                Attempt(elementLabel, delegate { output.AppendLine(elementLabel + " = " + Format(captured)); });
            }
        }

        private void DumpDetails(string label, object value)
        {
            if (value == null) return;
            foreach (PropertyInfo property in ReadableProperties(value.GetType()))
            {
                PropertyInfo captured = property;
                Attempt(label + "." + property.Name,
                    delegate { DumpValue(label + "." + captured.Name, captured.GetValue(value, null)); });
            }
        }

        private void DumpProperties(object properties)
        {
            Array values = Read(properties, "ExistingValues") as Array;
            if (values == null) throw new InvalidOperationException("ExistingValues did not return an array.");
            output.AppendLine("  Existing property entries: " + values.Length);
            foreach (object value in values)
            {
                object captured = value;
                Attempt("  Existing property", delegate
                {
                    string id = Convert.ToString(Read(Read(captured, "Id"), "AsString"), CultureInfo.InvariantCulture);
                    DumpProperty("  ID " + Escape(id), captured);
                });
            }
            output.AppendLine("  Key computed properties (may also appear above):");
            foreach (string name in new[] { "FUNC_DEVICETAG_FULL", "FUNC_DEVICETAG_NESTED_WITHSEPARATOR",
                "FUNC_TEXT", "FUNC_TEXT_AUTOMATIC", "PATHTEXT_FUNCTIONS", "PLACEHOLDER_LASTUSEDVALUESET" })
            {
                PropertyInfo property = FindProperty(properties.GetType(), name);
                if (property == null) continue;
                string capturedName = name;
                PropertyInfo capturedProperty = property;
                Attempt("  " + name,
                    delegate { DumpProperty("  " + capturedName, capturedProperty.GetValue(properties, null)); });
            }
        }

        private void DumpProperty(string label, object value)
        {
            object definition = Read(value, "Definition");
            string description = Format(Read(definition, "Name"));
            string type = Convert.ToString(Read(definition, "Type"), CultureInfo.InvariantCulture);
            output.AppendLine(label + " | " + description + " | type=" + type +
                " | readOnly=" + Format(Read(definition, "IsReadOnly")));
            if (Convert.ToBoolean(Read(definition, "IsIndexed"), CultureInfo.InvariantCulture))
            {
                Array indexes = Read(value, "Indexes") as Array;
                if (indexes == null) throw new InvalidOperationException("Indexes did not return an array.");
                output.AppendLine("    Used indexes: " + indexes.Length);
                foreach (object index in indexes)
                {
                    object captured = index;
                    Attempt("    Index " + Format(index), delegate
                    {
                        DumpPropertyContent("    [" + Format(captured) + "]", Index(value, captured), type);
                    });
                }
            }
            else DumpPropertyContent("    Value", value, type);
        }

        private void DumpPropertyContent(string label, object value, string type)
        {
            if (Convert.ToBoolean(Read(value, "IsEmpty"), CultureInfo.InvariantCulture))
            {
                output.AppendLine(label + " = <empty>");
                return;
            }
            output.AppendLine(label + " = " + Format(value));
            if (type.IndexOf("MultiLang", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                MethodInfo method = value.GetType().GetMethod("ToMultiLangString", Type.EmptyTypes);
                if (method == null) throw new MissingMethodException(value.GetType().FullName, "ToMultiLangString");
                output.AppendLine(label + " (all languages) = " + Format(method.Invoke(value, null)));
            }
        }

        private void DumpPlaceholder(object placeholder)
        {
            output.AppendLine("-- Placeholder variables and ALL value sets --");
            object variables = Read(placeholder, "Variables");
            object table = Read(placeholder, "Values");
            int variableCount = Convert.ToInt32(Read(variables, "Count"), CultureInfo.InvariantCulture);
            int recordCount = Convert.ToInt32(Read(placeholder, "NumberOfRecords"), CultureInfo.InvariantCulture);
            var names = new List<string>();
            for (int i = 0; i < variableCount; i++)
            {
                int index = i;
                Attempt("  Variable[" + i + "]", delegate
                {
                    object variable = Index(variables, index);
                    string name = Convert.ToString(Read(variable, "Name"), CultureInfo.InvariantCulture);
                    names.Add(name);
                    output.AppendLine("  Variable[" + index + "] = " + Escape(name) +
                        " | changeable=" + Format(Read(variable, "IsChangeable")));
                });
            }
            output.AppendLine("  Value set count: " + recordCount);
            for (int i = 0; i < recordCount; i++)
            {
                int index = i;
                Attempt("  ValueSet[" + i + "]", delegate
                {
                    PropertyInfo recordProperty = FindIndexer(placeholder.GetType(), new[] { typeof(int) }, "NameOfRecord");
                    string record = Convert.ToString(recordProperty.GetValue(placeholder, new object[] { index }), CultureInfo.InvariantCulture);
                    output.AppendLine("  ValueSet[" + index + "] = " + Escape(record));
                    foreach (string variable in names)
                    {
                        string name = variable;
                        Attempt("    " + name,
                            delegate { output.AppendLine("    " + Escape(name) + " = " + Format(Index(table, name, record))); });
                    }
                });
            }
        }

        private void Attempt(string label, System.Action action)
        {
            try { action(); }
            catch (Exception ex)
            {
                errors++;
                output.AppendLine(label + " = <ERROR: " + Escape(ErrorText(ex)) + ">");
            }
        }

        private static string Format(object value)
        {
            if (value == null) return "<null>";
            if (FindProperty(value.GetType(), "ObjectIdentifier") != null)
            {
                string summary = value.GetType().FullName;
                foreach (string name in new[] { "DatabaseIdentifier", "ObjectIdentifier", "Name" })
                {
                    PropertyInfo property = FindProperty(value.GetType(), name);
                    if (property == null) continue;
                    try { summary += " | " + name + "=" + Escape(Convert.ToString(property.GetValue(value, null), CultureInfo.InvariantCulture)); }
                    catch (Exception ex) { summary += " | " + name + "=<ERROR: " + Escape(ErrorText(ex)) + ">"; }
                }
                return summary;
            }
            return Escape(Convert.ToString(value, CultureInfo.InvariantCulture));
        }
    }

    private static List<PropertyInfo> ReadableProperties(Type type)
    {
        var properties = new SortedDictionary<string, PropertyInfo>(StringComparer.Ordinal);
        for (Type current = type; current != null; current = current.BaseType)
            foreach (PropertyInfo property in current.GetProperties(BindingFlags.Instance | BindingFlags.Public | BindingFlags.DeclaredOnly))
                if (property.GetGetMethod() != null && property.GetIndexParameters().Length == 0 && !properties.ContainsKey(property.Name))
                    properties.Add(property.Name, property);
        return new List<PropertyInfo>(properties.Values);
    }

    private static PropertyInfo FindProperty(Type type, string name)
    {
        foreach (PropertyInfo property in ReadableProperties(type))
            if (property.Name == name) return property;
        return null;
    }

    private static FieldInfo FindField(Type type, string name)
    {
        return type.GetField(name, BindingFlags.Public | BindingFlags.Instance);
    }

    private static object Read(object instance, string name)
    {
        if (instance == null) throw new InvalidOperationException("Cannot read " + name + " from null.");
        PropertyInfo property = FindProperty(instance.GetType(), name);
        if (property != null) return property.GetValue(instance, null);
        FieldInfo field = FindField(instance.GetType(), name);
        if (field != null) return field.GetValue(instance);
        throw new MissingMemberException(instance.GetType().FullName, name);
    }

    private static PropertyInfo FindIndexer(Type type, Type[] parameters, string name)
    {
        for (Type current = type; current != null; current = current.BaseType)
            foreach (PropertyInfo property in current.GetProperties(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly))
            {
                if (name != null && property.Name != name) continue;
                ParameterInfo[] indexes = property.GetIndexParameters();
                if (indexes.Length != parameters.Length || property.GetGetMethod() == null) continue;
                bool matches = true;
                for (int i = 0; i < indexes.Length; i++)
                    if (indexes[i].ParameterType != parameters[i]) matches = false;
                if (matches) return property;
            }
        throw new MissingMemberException(type.FullName, name == null ? "Indexer" : name);
    }

    private static object Index(object instance, params object[] indexes)
    {
        var types = new Type[indexes.Length];
        for (int i = 0; i < indexes.Length; i++) types[i] = indexes[i].GetType();
        return FindIndexer(instance.GetType(), types, null).GetValue(instance, indexes);
    }

    private static string Escape(string value)
    {
        return value.Replace("\\", "\\\\").Replace("\r", "\\r").Replace("\n", "\\n").Replace("\t", "\\t");
    }

    private static string ErrorText(Exception ex)
    {
        while (ex is TargetInvocationException && ex.InnerException != null) ex = ex.InnerException;
        return ex.GetType().Name + ": " + ex.Message;
    }

    private static void ShowReport(string report)
    {
        using (var form = new Form())
        using (var text = new TextBox())
        using (var buttons = new FlowLayoutPanel())
        using (var copy = new Button())
        using (var save = new Button())
        using (var close = new Button())
        {
            form.Text = MenuText + " (read only)";
            form.Width = 1100;
            form.Height = 780;
            form.StartPosition = FormStartPosition.CenterScreen;
            text.Multiline = true;
            text.ReadOnly = true;
            text.WordWrap = false;
            text.ScrollBars = ScrollBars.Both;
            text.Dock = DockStyle.Fill;
            text.MaxLength = 0;
            text.Text = report;
            buttons.Dock = DockStyle.Bottom;
            buttons.Height = 40;
            copy.Text = "Copy Report";
            copy.AutoSize = true;
            copy.Click += delegate
            {
                try { Clipboard.SetText(report); }
                catch (Exception ex) { ShowError("Could not copy the report:\n" + ErrorText(ex)); }
            };
            save.Text = "Save As...";
            save.AutoSize = true;
            save.Click += delegate
            {
                try
                {
                    using (var dialog = new SaveFileDialog())
                    {
                        dialog.Filter = "Text report (*.txt)|*.txt";
                        dialog.FileName = "EplanSelectionContext-" + DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture) + ".txt";
                        if (dialog.ShowDialog(form) == DialogResult.OK)
                            File.WriteAllText(dialog.FileName, report, Encoding.UTF8);
                    }
                }
                catch (Exception ex) { ShowError("Could not save the report:\n" + ErrorText(ex)); }
            };
            close.Text = "Close";
            close.DialogResult = DialogResult.Cancel;
            buttons.Controls.Add(copy);
            buttons.Controls.Add(save);
            buttons.Controls.Add(close);
            form.Controls.Add(text);
            form.Controls.Add(buttons);
            form.CancelButton = close;
            form.ShowDialog();
        }
    }

    private static void ShowError(string message)
    {
        MessageBox.Show(message, MenuText, MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }
}
