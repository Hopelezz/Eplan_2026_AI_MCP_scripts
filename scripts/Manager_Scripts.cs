using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using System.Xml.Linq;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Base;
using Eplan.EplApi.Gui;
using Eplan.EplApi.Scripting;

// Load once via File > Extras > Interfaces > Script: Load, then open Tools > Scripts > Script Manager.
// The list records only this manager's actions; it is not EPLAN's live registration list.
public class Manager_Scripts
{
    internal const string ScriptsDirectory = @"C:\Codebase\Eplan_2026_AI_MCP_scripts\scripts";
    internal const string ManagerFile = "Manager_Scripts.cs";
    private const string ActionName = "OpenRepositoryScriptManager";
    private const string GroupName = "Scripts";

    [DeclareRegister]
    public void Register()
    {
        try
        {
            RibbonBar bar = new RibbonBar();
            RibbonTab tab = bar.GetTab(TabName(), true) ?? bar.AddTab(TabName());
            RibbonCommandGroup group = tab.GetCommandGroup(GroupName) ?? tab.AddCommandGroup(GroupName);
            RemoveCommand(group);
            group.AddCommand("Script Manager", ActionName, new RibbonIcon(CommandIcon.Application));
        }
        catch (Exception ex) { ShowError("Could not register the Script Manager button:\n" + ex.Message); }
    }

    [DeclareUnregister]
    public void Unregister()
    {
        try
        {
            RibbonTab tab = new RibbonBar().GetTab(TabName(), true);
            RibbonCommandGroup group = tab == null ? null : tab.GetCommandGroup(GroupName);
            if (group != null) RemoveCommand(group);
        }
        catch (Exception ex) { ShowError("Could not remove the Script Manager button:\n" + ex.Message); }
    }

    private static MultiLangString TabName()
    {
        MultiLangString name = new MultiLangString();
        name.AddString(ISOCode.Language.L_en_US, "Tools");
        name.AddString(ISOCode.Language.L_de_DE, "Extras");
        return name;
    }

    private static void RemoveCommand(RibbonCommandGroup group)
    {
        foreach (var command in group.Commands)
        {
            if (command.Value.ActionCommandLine == ActionName)
            {
                command.Value.Remove();
                break;
            }
        }
    }

    [DeclareAction(ActionName)]
    public void OpenManager()
    {
        try
        {
            string path = DefaultStatePath();
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            using (FileStream lease = new FileStream(path + ".lock", FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None))
            {
                try { RemoveInactiveRibbonCommands(); }
                catch (Exception ex) { ShowError("Could not clean up inactive ribbon commands:\n" + ex.Message); }
                using (ManagerWindow window = new ManagerWindow(new StateStore(path)))
                    window.ShowDialog();
            }
        }
        catch (Exception ex) { ShowError("Could not open Script Manager:\n" + ex.Message); }
    }

    private static string DefaultStatePath()
    {
        return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "EplanRepositoryScriptManager", "state.xml");
    }

    private static void ShowError(string message)
    {
        MessageBox.Show(message, "Script Manager", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    internal static bool IsInactiveRepositoryCommand(string commandLine, Func<string, bool> isRegistered)
    {
        switch (commandLine)
        {
            case "CheckProjectWireNumbers":
            case "CopyMasterBOMToProject":
            case "ExportPDFByHighLevel":
            case "ExportPDFByScheme":
            case "ExportPDFRev":
            case "ValidateStructureDescriptions":
            case "SetSelectedConnectionDefinitionPointSymbolCDPNG":
                return !isRegistered(commandLine);
            default:
                return false;
        }
    }

    private static void RemoveInactiveRibbonCommands()
    {
        ActionManager actions = new ActionManager();
        using (RibbonBar bar = new RibbonBar(true))
        {
            RibbonTab tab = bar.GetTab(TabName(), true);
            RibbonCommandGroup group = tab == null ? null : tab.GetCommandGroup(GroupName);
            if (group == null) return;
            List<RibbonCommand> stale = new List<RibbonCommand>();
            foreach (var command in group.Commands)
            {
                if (command.Value.IsCustom && IsInactiveRepositoryCommand(command.Value.ActionCommandLine,
                    delegate(string name) { return actions.FindAction(name, true) != null; }))
                    stale.Add(command.Value);
            }
            foreach (RibbonCommand command in stale) command.Remove();
        }
    }

    internal static List<string> Discover(string directory)
    {
        List<string> names = new List<string>();
        foreach (string path in Directory.GetFiles(directory, "*.cs", SearchOption.TopDirectoryOnly))
        {
            string name = Path.GetFileName(path);
            if (!name.Equals(ManagerFile, StringComparison.OrdinalIgnoreCase))
                names.Add(name);
        }
        names.Sort(StringComparer.OrdinalIgnoreCase);
        return names;
    }

    internal sealed class StateStore
    {
        internal readonly string PathName;
        internal readonly Dictionary<string, string> Entries = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        internal StateStore(string path) { PathName = path; }

        internal void Load()
        {
            Entries.Clear();
            XElement root;
            try { root = XElement.Load(PathName); }
            catch (FileNotFoundException) { return; }
            catch (DirectoryNotFoundException) { return; }
            if (root.Name != "ScriptManager" || (string)root.Attribute("version") != "1")
                throw new InvalidDataException("Unsupported or invalid manager state file: " + PathName);
            foreach (XElement item in root.Elements())
            {
                string name = (string)item.Attribute("name");
                string state = (string)item.Attribute("state");
                if (item.Name != "Script" || string.IsNullOrEmpty(name) || name != Path.GetFileName(name)
                    || !name.EndsWith(".cs", StringComparison.OrdinalIgnoreCase)
                    || name.Equals(ManagerFile, StringComparison.OrdinalIgnoreCase)
                    || (state != "enabled" && state != "enabling" && state != "disabling")
                    || Entries.ContainsKey(name))
                    throw new InvalidDataException("Invalid entry in manager state file: " + PathName);
                Entries.Add(name, state);
            }
        }

        internal void Save()
        {
            string directory = Path.GetDirectoryName(PathName);
            Directory.CreateDirectory(directory);
            XElement root = new XElement("ScriptManager", new XAttribute("version", "1"));
            foreach (KeyValuePair<string, string> entry in Entries)
                root.Add(new XElement("Script", new XAttribute("name", entry.Key), new XAttribute("state", entry.Value)));
            string temporary = PathName + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                root.Save(temporary);
                if (File.Exists(PathName)) File.Replace(temporary, PathName, null);
                else File.Move(temporary, PathName);
            }
            finally
            {
                if (File.Exists(temporary)) File.Delete(temporary);
            }
        }
    }

    // Write intent before invoking EPLAN so interruptions never masquerade as confirmed success.
    internal static void Change(StateStore store, string name, bool enable, Func<string, bool> invoke)
    {
        string current;
        bool exists = store.Entries.TryGetValue(name, out current);
        if ((enable && current == "enabled") || (!enable && !exists))
            throw new InvalidOperationException("The selected script is already in the requested recorded state.");
        store.Entries[name] = enable ? "enabling" : "disabling";
        try { store.Save(); }
        catch
        {
            if (exists) store.Entries[name] = current;
            else store.Entries.Remove(name);
            throw;
        }

        if (!invoke(name))
            throw new InvalidOperationException("EPLAN reported that the operation failed.");
        if (enable) store.Entries[name] = "enabled";
        else store.Entries.Remove(name);
        try { store.Save(); }
        catch
        {
            store.Entries[name] = enable ? "enabling" : "disabling";
            throw;
        }
    }

    private sealed class ManagerWindow : Form
    {
        private readonly StateStore store;
        private readonly DataGridView list = new DataGridView();
        private readonly Label summary = new Label();
        private readonly Func<string, bool, bool> invoke;
        private readonly System.Action cleanup;

        internal ManagerWindow(StateStore stateStore) : this(stateStore, InvokeEplan, RemoveInactiveRibbonCommands) { }

        internal ManagerWindow(StateStore stateStore, Func<string, bool, bool> invokeAction)
            : this(stateStore, invokeAction, delegate { }) { }

        internal ManagerWindow(StateStore stateStore, Func<string, bool, bool> invokeAction, System.Action cleanupAction)
        {
            store = stateStore;
            invoke = invokeAction;
            cleanup = cleanupAction;
            Text = "Script Manager";
            StartPosition = FormStartPosition.CenterScreen;
            Size = new Size(960, 620);
            MinimumSize = new Size(700, 420);
            BackColor = Color.White;
            ForeColor = Color.FromArgb(32, 43, 58);
            Font = new Font("Segoe UI", 9F);
            Padding = new Padding(20, 12, 20, 12);

            Panel header = new Panel();
            header.Dock = DockStyle.Top;
            header.Height = 104;
            Label title = new Label();
            title.Dock = DockStyle.Top;
            title.Height = 35;
            title.Font = new Font("Segoe UI", 16F, FontStyle.Bold);
            title.Text = "Script Manager";
            Label subtitle = new Label();
            subtitle.Dock = DockStyle.Top;
            subtitle.Height = 24;
            subtitle.ForeColor = Color.FromArgb(87, 100, 116);
            subtitle.Text = "Load and unload scripts. Status is recorded by this manager, not live EPLAN data.";
            Label folder = new Label();
            folder.Dock = DockStyle.Top;
            folder.Height = 26;
            folder.AutoEllipsis = true;
            folder.ForeColor = Color.FromArgb(87, 100, 116);
            folder.Text = "Folder:  " + ScriptsDirectory;
            header.Controls.Add(folder);
            header.Controls.Add(subtitle);
            header.Controls.Add(title);

            list.Dock = DockStyle.Fill;
            list.BackgroundColor = Color.White;
            list.BorderStyle = BorderStyle.None;
            list.AllowUserToAddRows = false;
            list.AllowUserToDeleteRows = false;
            list.AllowUserToResizeRows = false;
            list.ReadOnly = true;
            list.RowHeadersVisible = false;
            list.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            list.MultiSelect = false;
            list.AutoGenerateColumns = false;
            list.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            list.RowTemplate.Height = 26;
            list.EnableHeadersVisualStyles = false;
            list.ColumnHeadersHeight = 36;
            list.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            list.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None;
            list.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            list.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(242, 245, 249);
            list.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(60, 67, 77);
            list.ColumnHeadersDefaultCellStyle.SelectionBackColor = Color.FromArgb(242, 245, 249);
            list.ColumnHeadersDefaultCellStyle.SelectionForeColor = Color.FromArgb(60, 67, 77);
            list.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9F, FontStyle.Bold);
            list.ColumnHeadersDefaultCellStyle.Padding = new Padding(8, 0, 0, 0);
            list.DefaultCellStyle.Padding = new Padding(8, 0, 0, 0);
            list.DefaultCellStyle.ForeColor = Color.FromArgb(32, 43, 58);
            list.DefaultCellStyle.SelectionBackColor = Color.FromArgb(237, 244, 253);
            list.DefaultCellStyle.SelectionForeColor = Color.FromArgb(32, 38, 45);
            list.GridColor = Color.FromArgb(235, 238, 242);
            list.Columns.Add(new DataGridViewTextBoxColumn { Name = "Script", HeaderText = "Script", FillWeight = 49 });
            list.Columns.Add(new DataGridViewTextBoxColumn { Name = "Status", HeaderText = "Recorded status", FillWeight = 27 });
            list.Columns.Add(new DataGridViewButtonColumn { Name = "Load", HeaderText = "", FillWeight = 12, FlatStyle = FlatStyle.Flat });
            list.Columns.Add(new DataGridViewButtonColumn { Name = "Unload", HeaderText = "", FillWeight = 12, FlatStyle = FlatStyle.Flat });
            list.CellPainting += PaintButton;
            list.CellContentClick += ChangeScript;

            Panel footer = new Panel();
            footer.Dock = DockStyle.Bottom;
            footer.Height = 64;
            footer.Padding = new Padding(0, 12, 0, 8);
            Button refresh = new Button();
            refresh.Text = "Refresh";
            refresh.Dock = DockStyle.Right;
            refresh.Width = 100;
            refresh.FlatStyle = FlatStyle.Flat;
            refresh.FlatAppearance.BorderColor = Color.FromArgb(199, 209, 222);
            refresh.BackColor = Color.FromArgb(247, 249, 252);
            refresh.Click += delegate { RefreshList(); };
            summary.Dock = DockStyle.Fill;
            summary.ForeColor = Color.FromArgb(87, 100, 116);
            summary.TextAlign = ContentAlignment.MiddleLeft;
            summary.AutoEllipsis = true;
            footer.Controls.Add(summary);
            footer.Controls.Add(refresh);
            Controls.Add(list);
            Controls.Add(footer);
            Controls.Add(header);
            store.Load();
            RefreshList();
        }

        private void RefreshList()
        {
            try
            {
                List<string> files = Discover(ScriptsDirectory);
                HashSet<string> found = new HashSet<string>(files, StringComparer.OrdinalIgnoreCase);
                foreach (string name in store.Entries.Keys)
                    if (!found.Contains(name)) files.Add(name);
                files.Sort(StringComparer.OrdinalIgnoreCase);
                list.Rows.Clear();
                int loaded = 0;
                int unknown = 0;
                foreach (string name in files)
                {
                    string state;
                    store.Entries.TryGetValue(name, out state);
                    bool missing = !found.Contains(name);
                    bool pending = state == "enabling" || state == "disabling";
                    if (state == "enabled") loaded++;
                    if (pending) unknown++;
                    string status = pending ? "Unknown (" + state + ")" : state == "enabled" ? "Loaded" : "Not loaded";
                    if (missing) status += " - file missing";
                    bool canLoad = !missing && (state == null || state == "enabling");
                    bool canUnload = state == "enabled" || state == "disabling" || (state == "enabling" && missing);
                    int index = list.Rows.Add(name, status, "Load", "Unload");
                    list.Rows[index].Cells["Load"].Tag = canLoad;
                    list.Rows[index].Cells["Unload"].Tag = canUnload;
                    list.Rows[index].Cells["Status"].Style.ForeColor = pending ? Color.DarkOrange :
                        state == "enabled" ? Color.SeaGreen : Color.DimGray;
                    list.Rows[index].Cells["Status"].Style.SelectionForeColor =
                        list.Rows[index].Cells["Status"].Style.ForeColor;
                }
                summary.Text = files.Count + " scripts  |  " + loaded + " recorded loaded" +
                    (unknown == 0 ? "" : "  |  " + unknown + " unknown");
            }
            catch (Exception ex) { ShowError("Could not refresh the script list:\n" + ex.Message); }
        }

        private void PaintButton(object sender, DataGridViewCellPaintingEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0 ||
                !(list.Rows[e.RowIndex].Cells[e.ColumnIndex] is DataGridViewButtonCell)) return;
            bool enabled = object.Equals(list.Rows[e.RowIndex].Cells[e.ColumnIndex].Tag, true);
            bool load = e.ColumnIndex == list.Columns["Load"].Index;
            e.Paint(e.ClipBounds, DataGridViewPaintParts.Background | DataGridViewPaintParts.SelectionBackground |
                DataGridViewPaintParts.Border);
            Rectangle bounds = e.CellBounds;
            bounds.Inflate(-4, -2);
            Color background = !enabled ? Color.FromArgb(241, 243, 246) :
                load ? Color.FromArgb(235, 243, 253) : Color.White;
            Color border = !enabled ? Color.FromArgb(224, 228, 233) :
                load ? Color.FromArgb(185, 207, 235) : Color.FromArgb(163, 179, 199);
            Color text = !enabled ? Color.FromArgb(140, 149, 160) :
                Color.FromArgb(35, 77, 132);
            if (SystemInformation.HighContrast)
            {
                background = SystemColors.Control;
                border = SystemColors.ControlText;
                text = enabled ? SystemColors.ControlText : SystemColors.GrayText;
            }
            using (Brush brush = new SolidBrush(background)) e.Graphics.FillRectangle(brush, bounds);
            using (Pen pen = new Pen(border))
                e.Graphics.DrawRectangle(pen, bounds.X, bounds.Y, bounds.Width - 1, bounds.Height - 1);
            TextRenderer.DrawText(e.Graphics, Convert.ToString(e.FormattedValue), e.CellStyle.Font,
                bounds, text, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
            if (list.Focused && list.CurrentCell == list.Rows[e.RowIndex].Cells[e.ColumnIndex])
            {
                bounds.Inflate(-3, -3);
                ControlPaint.DrawFocusRectangle(e.Graphics, bounds, text, background);
            }
            e.Handled = true;
        }

        private void ChangeScript(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
            bool enable = e.ColumnIndex == list.Columns["Load"].Index;
            if (!enable && e.ColumnIndex != list.Columns["Unload"].Index) return;
            DataGridViewRow row = list.Rows[e.RowIndex];
            if (!object.Equals(row.Cells[e.ColumnIndex].Tag, true)) return;
            string name = (string)row.Cells["Script"].Value;
            try
            {
                Change(store, name, enable, delegate(string script) { return invoke(script, enable); });
                if (!enable)
                {
                    try { cleanup(); }
                    catch (Exception ex) { ShowError("The script was unloaded, but ribbon cleanup failed:\n" + ex.Message); }
                }
            }
            catch (Exception ex) { ShowError("Could not " + (enable ? "load " : "unload ") + name + ":\n" + ex.Message); }
            finally { RefreshList(); }
        }

        private static bool InvokeEplan(string name, bool enable)
        {
            ActionCallingContext context = new ActionCallingContext();
            context.AddParameter("ScriptFile", Path.Combine(ScriptsDirectory, name));
            if (enable) context.AddParameter("RegisterAgain", "true");
            return new CommandLineInterpreter().Execute(enable ? "RegisterScript" : "UnregisterScript", context);
        }
    }
}
