using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using Eplan.EplApi.Scripting;

/* Run with File -> Extras -> Interfaces -> Script: Run.
 * The active project's structure identifiers and their properties are read only.
 * The report can contain project data; review it before sharing.
 */
public class Collect_Structure_Identifier_Data
{
    [Start]
    public void Run()
    {
        try
        {
            Type selectionType = Type.GetType("Eplan.EplApi.HEServices.SelectionSet, Eplan.EplApi.HEServicesu", false);
            Type lockingType = Type.GetType("Eplan.EplApi.DataModel.LockingStep, Eplan.EplApi.DataModelu", false);
            if (selectionType == null || lockingType == null)
                throw new InvalidOperationException("The EPLAN HEServices or DataModel API is unavailable.");
            ShowReport(CaptureProject(selectionType, lockingType));
        }
        catch (Exception ex)
        {
            MessageBox.Show(ErrorText(ex), "Structure Identifier Data", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    internal static string CaptureProject(Type selectionType, Type lockingType)
    {
        using (IDisposable locking = (IDisposable)Activator.CreateInstance(lockingType))
        {
            object selection = Activator.CreateInstance(selectionType);
            foreach (string name in new[] { "LockProjectByDefault", "LockSelectionByDefault" })
            {
                PropertyInfo property = selectionType.GetProperty(name);
                if (property == null || !property.CanWrite) throw new MissingMemberException(selectionType.FullName, name);
                property.SetValue(selection, false, null);
            }
            MethodInfo current = selectionType.GetMethod("GetCurrentProject", new[] { typeof(bool) });
            if (current == null) throw new MissingMethodException(selectionType.FullName, "GetCurrentProject(Boolean)");
            object project = current.Invoke(selection, new object[] { false });
            if (project == null) throw new InvalidOperationException("No active project. Select a project and run the script again.");
            return BuildReport(project);
        }
    }

    internal static string BuildReport(object project)
    {
        if (project == null) throw new ArgumentNullException("project");
        return new StructureReport().Build(project);
    }

    private sealed class StructureReport
    {
        private readonly StringBuilder output = new StringBuilder();
        private int errors;
        private int locations;

        internal string Build(object project)
        {
            Type projectType = project.GetType();
            Type hierarchyType = projectType.GetNestedType("Hierarchy", BindingFlags.Public);
            if (hierarchyType == null || !hierarchyType.IsEnum)
                throw new MissingMemberException(projectType.FullName, "Hierarchy");
            MethodInfo getLocations = projectType.GetMethod("GetLocationObjects", new[] { hierarchyType });
            if (getLocations == null) throw new MissingMethodException(projectType.FullName, "GetLocationObjects(Hierarchy)");

            output.AppendLine("EPLAN STRUCTURE IDENTIFIER DATA - READ ONLY");
            output.AppendLine("Generated: " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture));
            output.AppendLine("Project: " + Format(Read(project, "ProjectName")));
            output.AppendLine("Values are not truncated; backslashes and control characters are escaped.");
            output.AppendLine("Includes empty named LOCATION and designation description properties.");
            foreach (string name in Enum.GetNames(hierarchyType))
            {
                output.AppendLine();
                output.AppendLine("=== Hierarchy: " + name + " ===");
                try
                {
                    object hierarchy = Enum.Parse(hierarchyType, name);
                    Array entries = getLocations.Invoke(project, new[] { hierarchy }) as Array;
                    if (entries == null) throw new InvalidOperationException("GetLocationObjects did not return an array.");
                    output.AppendLine("Location objects: " + entries.Length);
                    foreach (object entry in entries)
                    {
                        if (entry == null) { output.AppendLine("  <null location>"); continue; }
                        locations++;
                        DumpLocation(entry);
                    }
                }
                catch (Exception ex) { AppendError("Hierarchy " + name, ex); }
            }
            output.AppendLine();
            output.AppendLine("Location objects reported: " + locations + "; read errors: " + errors);
            output.AppendLine("END OF REPORT");
            return output.ToString();
        }

        private void DumpLocation(object location)
        {
            output.AppendLine();
            output.AppendLine("-- Location --");
            output.AppendLine("Runtime type: " + location.GetType().FullName);
            foreach (string name in new[] { "Name", "HierarchyId", "ObjectIdentifier", "IsUsed" })
                Attempt(name, delegate { output.AppendLine(name + " = " + Format(Read(location, name))); });
            Attempt("ParentNode.Name", delegate
            {
                object parent = Read(location, "ParentNode");
                output.AppendLine("ParentNode.Name = " + (parent == null ? "<null>" : Format(Read(parent, "Name"))));
            });
            Attempt("Properties", delegate { DumpProperties(Read(location, "Properties")); });
        }

        private void DumpProperties(object properties)
        {
            if (properties == null) throw new InvalidOperationException("Location.Properties is null.");
            output.AppendLine("Property list type: " + properties.GetType().FullName);
            var names = new List<PropertyInfo>();
            foreach (PropertyInfo property in properties.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance))
            {
                if (!property.CanRead || property.GetIndexParameters().Length != 0) continue;
                if (property.Name.StartsWith("LOCATION_", StringComparison.Ordinal) ||
                    (property.Name.StartsWith("DESIGNATION_", StringComparison.Ordinal) &&
                     property.Name.IndexOf("DESCR", StringComparison.Ordinal) >= 0))
                    names.Add(property);
            }
            names.Sort(delegate(PropertyInfo a, PropertyInfo b) { return StringComparer.Ordinal.Compare(a.Name, b.Name); });
            output.AppendLine("Named structure properties: " + names.Count);
            foreach (PropertyInfo property in names)
            {
                PropertyInfo captured = property;
                Attempt(captured.Name, delegate { DumpProperty(captured.Name, captured.GetValue(properties, null)); });
            }

            Attempt("ExistingValues", delegate
            {
                Array values = Read(properties, "ExistingValues") as Array;
                if (values == null) throw new InvalidOperationException("ExistingValues did not return an array.");
                output.AppendLine("Existing property entries: " + values.Length);
                foreach (object value in values)
                {
                    object captured = value;
                    Attempt("Existing property", delegate
                    {
                        object id = Read(captured, "Id");
                        DumpProperty("ID " + Format(Read(id, "AsString")), captured);
                    });
                }
            });
        }

        private void DumpProperty(string label, object value)
        {
            if (value == null) { output.AppendLine(label + " = <null>"); return; }
            object definition = Read(value, "Definition");
            string type = Convert.ToString(Read(definition, "Type"), CultureInfo.InvariantCulture);
            output.AppendLine(label + " | name=" + Format(Read(definition, "Name")) +
                " | type=" + Escape(type ?? string.Empty) +
                " | readOnly=" + Format(Read(definition, "IsReadOnly")));
            if (Convert.ToBoolean(Read(definition, "IsIndexed"), CultureInfo.InvariantCulture))
            {
                Array indexes = Read(value, "Indexes") as Array;
                if (indexes == null) throw new InvalidOperationException("Indexes did not return an array.");
                output.AppendLine("  Used indexes: " + indexes.Length);
                foreach (object index in indexes)
                {
                    object captured = index;
                    Attempt(label + "[" + Format(captured) + "]", delegate
                    {
                        PropertyInfo item = value.GetType().GetProperty("Item", new[] { captured.GetType() });
                        if (item == null) throw new MissingMemberException(value.GetType().FullName, "Item");
                        DumpContent("  [" + Format(captured) + "]", item.GetValue(value, new[] { captured }), type);
                    });
                }
            }
            else DumpContent("  Value", value, type);
        }

        private void DumpContent(string label, object value, string type)
        {
            if (value == null) { output.AppendLine(label + " = <null>"); return; }
            bool empty = Convert.ToBoolean(Read(value, "IsEmpty"), CultureInfo.InvariantCulture);
            output.AppendLine(label + " = " + (empty ? "<empty>" : Format(value)));
            if (!empty && type.IndexOf("MultiLang", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                MethodInfo method = value.GetType().GetMethod("ToMultiLangString", Type.EmptyTypes);
                if (method == null) throw new MissingMethodException(value.GetType().FullName, "ToMultiLangString");
                output.AppendLine(label + " (all languages) = " + Format(method.Invoke(value, null)));
            }
        }

        private void Attempt(string label, System.Action action)
        {
            try { action(); }
            catch (Exception ex) { AppendError(label, ex); }
        }

        private void AppendError(string label, Exception ex)
        {
            errors++;
            output.AppendLine(label + " = <ERROR: " + Escape(ErrorText(ex)) + ">");
        }
    }

    private static object Read(object value, string name)
    {
        if (value == null) throw new InvalidOperationException("Cannot read " + name + " from null.");
        for (Type current = value.GetType(); current != null; current = current.BaseType)
            foreach (PropertyInfo property in current.GetProperties(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly))
                if (property.Name == name && property.GetGetMethod() != null && property.GetIndexParameters().Length == 0)
                    return property.GetValue(value, null);
        throw new MissingMemberException(value.GetType().FullName, name);
    }

    private static string Format(object value)
    {
        return value == null ? "<null>" : Escape(Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty);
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
            form.Text = "Structure Identifier Data (read only)";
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
                catch (Exception ex) { MessageBox.Show(ErrorText(ex), "Copy Error", MessageBoxButtons.OK, MessageBoxIcon.Error); }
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
                        dialog.FileName = "EplanStructureData-" + DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture) + ".txt";
                        if (dialog.ShowDialog(form) == DialogResult.OK) File.WriteAllText(dialog.FileName, report, Encoding.UTF8);
                    }
                }
                catch (Exception ex) { MessageBox.Show(ErrorText(ex), "Save Error", MessageBoxButtons.OK, MessageBoxIcon.Error); }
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
}
