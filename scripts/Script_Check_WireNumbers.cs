using System;
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using System.Reflection;
using System.Windows.Forms;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Base;
using Eplan.EplApi.Gui;
using Eplan.EplApi.Scripting;

/* Load with File -> Extras -> Interfaces -> Script: Load, then use
 * right-click the selected pages in the Page Navigator > Check Wire Numbers.
 * Update connections in EPLAN before scanning; this script never changes them.
 * Checks multi-line schematic connections on the pages selected in the Page
 * Navigator, including
 * nonblank designations on their connection definition points (wire markers).
 * Four ASCII digits are required; blank and 0000 mean not set.
 * Full device tags and connection-point designations identify endpoints.
 * A-to-B and B-to-A are equivalent. Interruption-point sub-connections use
 * their logical parent connection's endpoints.
 * Click a result to navigate. The floating window is non-modal, not a docked
 * EPLAN pane. Rescan after changes; closing/unloading discards the snapshot.
 * Requires the EPLAN DataModel/HEServices API and appropriate licensing.
 */
public class Check_WireNumbers
{
    private const string ActionName = "CheckProjectWireNumbers";
    private const string RescanActionName = "CheckProjectWireNumbersRescan";
    private const string NavigateActionName = "CheckProjectWireNumbersGoTo";
    private const string CommandName = "Check Wire Numbers";
    private static ResultsWindow window;

    [DeclareRegister]
    public void Register()
    {
        try
        {
            var menu = new Eplan.EplApi.Gui.ContextMenu();
            menu.AddMenuItem(PageMenuLocation(), CommandName, ActionName, false, false);
            RemoveLegacyRibbonCommand();
        }
        catch (Exception ex) { ShowError("Could not register the command:\n" + ErrorText(ex)); }
    }

    private static ContextMenuLocation PageMenuLocation()
    {
        return new ContextMenuLocation { DialogName = "PmPageObjectTreeDialog", ContextMenuName = "1007" };
    }

    [DeclareUnregister]
    public void UnRegister()
    {
        try
        {
            if (window != null && !window.IsDisposed) window.Close();
            window = null;
            new Eplan.EplApi.Gui.ContextMenu().RemoveMenuItem(PageMenuLocation(), CommandName, ActionName, false, false);
            RemoveLegacyRibbonCommand();
        }
        catch (Exception ex) { ShowError("Could not unload the checker:\n" + ErrorText(ex)); }
    }

    private static void RemoveLegacyRibbonCommand()
    {
        using (var ribbon = new RibbonBar(true))
        {
            var tab = ribbon.GetTab("Tools") ?? ribbon.GetTab("Extras");
            var group = tab == null ? null : tab.GetCommandGroup("Scripts");
            if (group == null) return;
            List<RibbonCommand> commands = new List<RibbonCommand>();
            foreach (var command in group.Commands)
                if (command.Value.IsCustom && command.Value.ActionCommandLine == ActionName)
                    commands.Add(command.Value);
            foreach (RibbonCommand command in commands) command.Remove();
        }
    }

    [Start]
    public void Run() { CheckWireNumbers(); }

    [DeclareAction(ActionName)]
    public void CheckWireNumbers()
    {
        if (window == null || window.IsDisposed) window = new ResultsWindow();
        window.Show();
        window.Activate();
        window.Rescan();
    }

    // Data model access needs an EPLAN action context (LockingStep); form events run outside one.
    [DeclareAction(RescanActionName)]
    public void RescanAction()
    {
        if (window != null && !window.IsDisposed) window.Rescan();
    }

    [DeclareAction(NavigateActionName)]
    public void NavigateAction()
    {
        if (window != null && !window.IsDisposed) window.Navigate();
    }

    private static void RunAction(string action)
    {
        if (!new CommandLineInterpreter().Execute(action))
            ShowError("EPLAN could not run the action '" + action + "'. Reload the script and try again.");
    }

    internal sealed class Wire
    {
        internal string Number = "";
        internal string Source = "";
        internal string Target = "";
        internal string SourceKey = "";
        internal string TargetKey = "";
        internal string Page = "";
        internal string Kind = "Connection";
        internal string Problem = "";
        internal string Detail = "";
        internal object Placement;

        internal void Flag(string problem, string detail)
        {
            Problem += (Problem.Length == 0 ? "" : "; ") + problem;
            Detail += (Detail.Length == 0 ? "" : Environment.NewLine) + detail;
        }
    }

    internal static string Part(string text) { return text.Length + ":" + text; }

    internal static string PairKey(Wire wire)
    {
        return string.CompareOrdinal(wire.SourceKey, wire.TargetKey) <= 0
            ? Part(wire.SourceKey) + Part(wire.TargetKey)
            : Part(wire.TargetKey) + Part(wire.SourceKey);
    }

    internal static void Analyze(List<Wire> wires)
    {
        var byNumber = new Dictionary<string, List<Wire>>(StringComparer.Ordinal);
        var byPair = new Dictionary<string, List<Wire>>(StringComparer.Ordinal);
        foreach (Wire wire in wires)
        {
            if (wire.Number.Length == 0 || wire.Number == "0000")
                wire.Flag("Not set", "Connection designation is blank or the default 0000.");
            else
            {
                bool valid = wire.Number.Length == 4;
                foreach (char digit in wire.Number) valid &= digit >= '0' && digit <= '9';
                if (!valid && !IsPhaseName(wire.Number))
                    wire.Flag("Invalid format", "Expected four digits (0001-9999), L1, L2, L3 or N; found '" + wire.Number + "'.");
            }

            if (wire.SourceKey.Length == 0 || wire.TargetKey.Length == 0)
            {
                wire.Flag("Unresolved endpoints", "Cannot compare this connection safely. Update connections and check its source/target pins.");
                continue;
            }
            // Saddle terminals are drawn on the third connection, so their endpoint pairs are not comparable.
            if (IsSaddle(wire.Source) || IsSaddle(wire.Target)) continue;
            AddGroup(byPair, PairKey(wire), wire);
            if (wire.Number.Length != 0 && wire.Number != "0000" && wire.Number != "N")
                AddGroup(byNumber, wire.Number, wire);
        }
        foreach (var group in byNumber)
        {
            var pairs = new HashSet<string>(StringComparer.Ordinal);
            foreach (Wire wire in group.Value) pairs.Add(PairKey(wire));
            if (pairs.Count > 1)
                foreach (Wire wire in group.Value)
                    wire.Flag("Duplicate number", "Designation '" + group.Key + "' is used on " +
                        pairs.Count + " different endpoint pairs. Inspect the other rows with this number.");
        }
        foreach (var group in byPair)
        {
            var numbers = new SortedSet<string>(StringComparer.Ordinal);
            foreach (Wire wire in group.Value) numbers.Add(wire.Number);
            if (numbers.Count > 1)
            {
                var display = new List<string>();
                foreach (string number in numbers) display.Add(number.Length == 0 ? "(blank)" : "'" + number + "'");
                foreach (Wire wire in group.Value)
                    wire.Flag("Different numbers", "The same endpoint pair has designations: " + string.Join(", ", display.ToArray()) + ".");
            }
        }
    }

    private static bool IsPhaseName(string number)
    {
        return number == "L1" || number == "L2" || number == "L3" || number == "N";
    }

    private static bool IsSaddle(string label)
    {
        foreach (string tag in new[] { "-XL1:1:1", "-XL2:1:1", "-XL3:1:1" })
            if (label.EndsWith(tag, StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    private static void AddGroup(Dictionary<string, List<Wire>> groups, string key, Wire wire)
    {
        List<Wire> group;
        if (!groups.TryGetValue(key, out group))
        {
            group = new List<Wire>();
            groups.Add(key, group);
        }
        group.Add(wire);
    }

    private sealed class ConnectionNode
    {
        internal object Connection;
        internal string Id;
        internal readonly List<ConnectionNode> Children = new List<ConnectionNode>();
    }

    private static ConnectionNode ReadNode(object connection, Dictionary<string, ConnectionNode> nodes,
        HashSet<string> children, HashSet<string> visiting)
    {
        string id = Convert.ToString(Get(connection, "ObjectIdentifier"));
        if (visiting.Contains(id)) throw new InvalidOperationException("Cycle in interruption-point sub-connections: " + id);
        ConnectionNode node;
        if (nodes.TryGetValue(id, out node)) return node;
        node = new ConnectionNode { Connection = connection, Id = id };
        nodes.Add(id, node);
        visiting.Add(id);
        foreach (object child in (IEnumerable)Get(connection, "SubConnections"))
        {
            ConnectionNode childNode = ReadNode(child, nodes, children, visiting);
            node.Children.Add(childNode);
            children.Add(childNode.Id);
        }
        visiting.Remove(id);
        return node;
    }

    private static List<Wire> ReadWires(object project)
    {
        object selection = Activator.CreateInstance(ApiType("HEServices.SelectionSet", "HEServices"));
        Array pages = Call(selection, "GetSelectedPages", Type.EmptyTypes) as Array;
        var pageNames = new HashSet<string>(StringComparer.Ordinal);
        if (pages != null)
            foreach (object page in pages)
                if (page != null) pageNames.Add(Convert.ToString(Get(page, "Name")));
        if (pageNames.Count == 0)
            throw new InvalidOperationException("No pages are selected. Select one or more pages in the Page Navigator and rescan.");
        object finder = Activator.CreateInstance(ApiType("DataModel.DMObjectsFinder", "DataModel"), project);
        return ReadConnections((IEnumerable)Call(finder, "GetConnections",
            new[] { ApiType("DataModel.ConnectionsFilter", "DataModel") }, new object[] { null }), pageNames, true);
    }

    internal static List<Wire> ReadConnections(IEnumerable connections)
    {
        return ReadConnections(connections, null, false);
    }

    internal static List<Wire> ReadConnections(IEnumerable connections, ICollection<string> pageNames)
    {
        return ReadConnections(connections, pageNames, false);
    }

    // markersOnly checks just the wire markers (connection definition points), not the connections themselves.
    internal static List<Wire> ReadConnections(IEnumerable connections, ICollection<string> pageNames, bool markersOnly)
    {
        var nodes = new Dictionary<string, ConnectionNode>(StringComparer.Ordinal);
        var children = new HashSet<string>(StringComparer.Ordinal);
        foreach (object connection in connections)
        {
            if (Convert.ToString(Get(connection, "RepresentationType")) != "Circuit") continue;
            ReadNode(connection, nodes, children, new HashSet<string>(StringComparer.Ordinal));
        }
        var wires = new List<Wire>();
        var owners = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (ConnectionNode root in nodes.Values)
        {
            if (children.Contains(root.Id)) continue;
            string source, sourceKey, target, targetKey;
            Endpoint(Get(root.Connection, "StartPin"), out source, out sourceKey);
            Endpoint(Get(root.Connection, "EndPin"), out target, out targetKey);
            var visited = new HashSet<string>(StringComparer.Ordinal);
            var markers = new HashSet<string>(StringComparer.Ordinal);
            ReadObservations(root, root.Id, source, sourceKey, target, targetKey,             wires, visited, markers, owners, markersOnly);
        }
        if (pageNames != null) wires.RemoveAll(delegate(Wire wire) { return !pageNames.Contains(wire.Page); });
        Analyze(wires);
        return wires;
    }

    private static void Endpoint(object pin, out string label, out string key)
    {
        label = "(unresolved)";
        key = "";
        if (pin == null) return;
        object function = Get(pin, "ParentFunction");
        if (function == null) return;
        string device = Convert.ToString(Get(function, "Name"));
        string point = Convert.ToString(Get(pin, "Name"));
        label = device + ":" + point;
        if (!string.IsNullOrWhiteSpace(device) && !string.IsNullOrWhiteSpace(point))
            key = Part(device) + Part(point);
    }

    private static void ReadObservations(ConnectionNode node, string rootId,
        string source, string sourceKey, string target, string targetKey, List<Wire> wires,
        HashSet<string> visited, HashSet<string> markers, Dictionary<string, string> owners, bool markersOnly)
    {
        if (!visited.Add(node.Id)) return;
        string owner;
        if (owners.TryGetValue(node.Id, out owner) && owner != rootId)
        {
            if (markersOnly) return;
            Wire shared = Observation(node.Connection, Designation(node.Connection), "Connection",
                "(ambiguous)", "", "(ambiguous)", "");
            shared.Flag("Ambiguous ownership", "This sub-connection belongs to multiple logical connections, so its endpoints cannot be determined. Update connections in EPLAN and rescan.");
            wires.Add(shared);
            return;
        }
        owners[node.Id] = rootId;

        // Inspect explicit markers too: the effective connection value can mask a stale 0000.
        foreach (object marker in (IEnumerable)Get(node.Connection, "ConnectionDefPoints"))
        {
            if (!markers.Add(Convert.ToString(Get(marker, "ObjectIdentifier")))) continue;
            string number = Designation(marker);
            if (number.Length != 0)
                wires.Add(Observation(marker, number, "Wire marker", source, sourceKey, target, targetKey));
        }
        if (!markersOnly && node.Children.Count == 0)
        {
            string number = Designation(node.Connection);
            wires.Add(Observation(node.Connection, number, "Connection", source, sourceKey, target, targetKey));
        }
        foreach (ConnectionNode child in node.Children)
            ReadObservations(child, rootId,             source, sourceKey, target, targetKey, wires, visited, markers, owners, markersOnly);
    }

    private static Wire Observation(object placement, string number, string kind,
        string source, string sourceKey, string target, string targetKey)
    {
        object page = Get(placement, "Page");
        var wire = new Wire
        {
            Number = number, Kind = kind, Source = source, SourceKey = sourceKey,
            Target = target, TargetKey = targetKey, Placement = placement,
            Page = page == null ? "(unplaced)" : Convert.ToString(Get(page, "Name"))
        };
        if (page == null)
            wire.Flag("Unplaced", "This observation has no graphical page and cannot be navigated to.");
        return wire;
    }

    private static IDisposable LockingStepScope()
    {
        IDisposable scope = Activator.CreateInstance(ApiType("DataModel.LockingStep", "DataModel")) as IDisposable;
        if (scope == null) throw new InvalidOperationException("LockingStep does not support deterministic cleanup.");
        return scope;
    }

    private static object CurrentProject()
    {
        string name = PathMap.SubstitutePath("$(PROJECTNAME)");
        if (string.IsNullOrEmpty(name) || name.Contains("$("))
            throw new InvalidOperationException("No project is currently open.");
        object selection = Activator.CreateInstance(ApiType("HEServices.SelectionSet", "HEServices"));
        object project = Call(selection, "GetCurrentProject", new[] { typeof(bool) }, false);
        if (project == null) throw new InvalidOperationException("No active project could be resolved.");
        return project;
    }

    private sealed class ResultsWindow : Form
    {
        private readonly DataGridView grid = new DataGridView();
        private readonly Panel resultsPanel = new Panel();
        private readonly Panel successPanel = new Panel();
        private readonly Label successSummary = new Label();
        private readonly Label status = new Label();
        private readonly TextBox details = new TextBox();
        private readonly Button rescan = new Button();
        private object project;

        internal ResultsWindow()
        {
            Text = CommandName;
            Width = 1200;
            Height = 620;
            MinimumSize = new Size(800, 400);
            StartPosition = FormStartPosition.CenterScreen;
            var toolbar = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 38 };
            rescan.Text = "Rescan";
            rescan.AutoSize = true;
            rescan.Click += delegate { RunAction(RescanActionName); };
            var navigate = new Button { Text = "Go to selected", AutoSize = true };
            navigate.Click += delegate { RunAction(NavigateActionName); };
            toolbar.Controls.Add(rescan);
            toolbar.Controls.Add(navigate);
            var hint = new Label
            {
                Text = "Select pages in the Page Navigator, then scan. Click a row to navigate; rescan after edits.",
                AutoSize = true, Padding = new Padding(6, 8, 0, 0)
            };
            toolbar.Controls.Add(hint);
            grid.Dock = DockStyle.Fill;
            grid.ReadOnly = true;
            grid.AllowUserToAddRows = false;
            grid.AllowUserToDeleteRows = false;
            grid.MultiSelect = false;
            grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            grid.RowHeadersVisible = false;
            foreach (string name in new[] { "Issue", "Wire number", "Source", "Target", "Page", "Object" })
                grid.Columns.Add(name, name);
            resultsPanel.Dock = DockStyle.Fill;
            successPanel.Dock = DockStyle.Fill;
            successPanel.BackColor = Color.FromArgb(240, 248, 240);
            var successLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                Padding = new Padding(12)
            };
            successLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 40));
            successLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 25));
            successLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 35));
            successLayout.Controls.Add(new Label
            {
                Text = "\u2713",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.BottomCenter,
                Font = new Font(Font.FontFamily, 38, FontStyle.Bold),
                ForeColor = Color.ForestGreen
            }, 0, 0);
            successLayout.Controls.Add(new Label
            {
                Text = "No issues found!",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font(Font.FontFamily, 22, FontStyle.Bold),
                ForeColor = Color.DarkGreen
            }, 0, 1);
            successSummary.Dock = DockStyle.Fill;
            successSummary.TextAlign = ContentAlignment.TopCenter;
            successSummary.Font = new Font(Font.FontFamily, 11, FontStyle.Regular);
            successSummary.ForeColor = Color.DarkGreen;
            successLayout.Controls.Add(successSummary, 0, 2);
            successPanel.Controls.Add(successLayout);
            resultsPanel.Controls.Add(successPanel);
            resultsPanel.Controls.Add(grid);
            grid.CellClick += delegate(object sender, DataGridViewCellEventArgs e) { if (e.RowIndex >= 0) RunAction(NavigateActionName); };
            grid.SelectionChanged += delegate
            {
                Wire wire = SelectedWire();
                details.Text = wire == null ? "" : wire.Detail;
            };
            grid.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; RunAction(NavigateActionName); }
            };
            details.Dock = DockStyle.Bottom;
            details.Height = 90;
            details.Multiline = true;
            details.ReadOnly = true;
            details.ScrollBars = ScrollBars.Vertical;
            status.Dock = DockStyle.Bottom;
            status.Height = 30;
            Controls.Add(resultsPanel);
            Controls.Add(details);
            Controls.Add(status);
            Controls.Add(toolbar);
            successPanel.Visible = false;
        }

        internal void Rescan()
        {
            rescan.Enabled = false;
            UseWaitCursor = true;
            grid.Rows.Clear();
            successPanel.Visible = false;
            grid.Visible = true;
            details.Clear();
            project = null;
            status.ForeColor = SystemColors.ControlText;
            status.Text = "Scanning...";
            status.Refresh();
            try
            {
                object current;
                List<Wire> wires;
                using (LockingStepScope())
                {
                    current = CurrentProject();
                    wires = ReadWires(current);
                }
                project = current;
                int issues = 0;
                foreach (Wire wire in wires)
                {
                    if (wire.Problem.Length == 0) continue;
                    int index = grid.Rows.Add(wire.Problem, wire.Number.Length == 0 ? "(blank)" : wire.Number,
                        wire.Source, wire.Target, wire.Page, wire.Kind);
                    grid.Rows[index].Tag = wire;
                    issues++;
                }
                grid.ClearSelection();
                status.Text = Convert.ToString(Get(current, "ProjectLinkFilePath")) + " | " +
                    wires.Count + " connection/marker observations; " + issues + " flagged." +
                    (wires.Count == 0 ? " No multi-line connections found; update connections and rescan." :
                        issues == 0 ? " No issues found in this snapshot." : " Click a row for details and navigation.");
                if (wires.Count > 0 && issues == 0)
                {
                    successSummary.Text = "All " + wires.Count + " connection/marker observations passed.";
                    grid.Visible = false;
                    successPanel.Visible = true;
                    status.ForeColor = Color.Green;
                }
            }
            catch (Exception ex)
            {
                grid.Rows.Clear();
                project = null;
                status.ForeColor = SystemColors.ControlText;
                status.Text = "Scan failed. No complete results are available.";
                ShowError("The scan could not be completed:\n" + ErrorText(ex));
            }
            finally { UseWaitCursor = false; rescan.Enabled = true; }
        }

        private Wire SelectedWire()
        {
            return grid.SelectedRows.Count == 0 ? null : grid.SelectedRows[0].Tag as Wire;
        }

        internal void Navigate()
        {
            Wire wire = SelectedWire();
            if (wire == null) return;
            try
            {
              using (LockingStepScope())
              {
                if (project == null || !Convert.ToBoolean(Get(project, "IsValid")) || !project.Equals(CurrentProject()))
                    throw new InvalidOperationException("The scanned project is no longer active. Rescan the current project.");
                if (wire.Placement == null || !Convert.ToBoolean(Get(wire.Placement, "IsValid")))
                    throw new InvalidOperationException("The result is no longer valid. Rescan after changing connections.");
                if (Get(wire.Placement, "Page") == null)
                    throw new InvalidOperationException("This connection is unplaced; there is no graphical page to open.");
                object edit = Activator.CreateInstance(ApiType("HEServices.Edit", "HEServices"));
                Call(edit, "OpenPageWithPlacement", new[] { ApiType("DataModel.Placement", "DataModel") }, wire.Placement);
              }
            }
            catch (Exception ex) { ShowError("Could not navigate to the result:\n" + ErrorText(ex)); }
        }
    }

    // Match the existing scripts: optional APIs are resolved at runtime, not by the script compiler.
    private static Type ApiType(string name, string assembly)
    {
        string fullName = "Eplan.EplApi." + name;
        Type type = Type.GetType(fullName + ", Eplan.EplApi." + assembly + "u", false);
        if (type == null)
            throw new InvalidOperationException("Required EPLAN API type is unavailable: " + fullName + ". Check API installation/licensing.");
        return type;
    }

    private static object Get(object instance, string name)
    {
        if (instance == null) throw new InvalidOperationException("Cannot read " + name + " from a missing EPLAN object.");
        for (Type type = instance.GetType(); type != null; type = type.BaseType)
        {
            PropertyInfo property = type.GetProperty(name, BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly,
                null, null, Type.EmptyTypes, null);
            if (property != null) return property.GetValue(instance, null);
        }
        throw new MissingMemberException(instance.GetType().FullName, name);
    }

    private static object Call(object instance, string name, Type[] parameterTypes, params object[] arguments)
    {
        MethodInfo method = instance.GetType().GetMethod(name, parameterTypes);
        if (method == null) throw new MissingMethodException(instance.GetType().FullName, name);
        return method.Invoke(instance, arguments);
    }

    private static string ErrorText(Exception ex)
    {
        while (ex is TargetInvocationException && ex.InnerException != null) ex = ex.InnerException;
        return ex.Message;
    }

    // An empty EPLAN property throws when converted to text, so test IsEmpty first.
    private static string Designation(object placement)
    {
        object value = Get(Get(placement, "Properties"), "CONNECTION_DESIGNATION");
        if (value == null) return "";
        if (value is string) return (string)value;
        PropertyInfo empty = value.GetType().GetProperty("IsEmpty", BindingFlags.Public | BindingFlags.Instance);
        if (empty != null && Convert.ToBoolean(empty.GetValue(value, null))) return "";
        return Convert.ToString(value);
    }

    private static void ShowError(string message)
    {
        using (var dialog = new Form())
        {
            dialog.Text = CommandName;
            dialog.StartPosition = FormStartPosition.CenterScreen;
            dialog.FormBorderStyle = FormBorderStyle.FixedDialog;
            dialog.MaximizeBox = false;
            dialog.MinimizeBox = false;
            dialog.ClientSize = new Size(520, 190);
            var text = new TextBox
            {
                Text = message.Replace("\r\n", "\n").Replace("\n", Environment.NewLine),
                Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical,
                Location = new Point(10, 10), Size = new Size(500, 135), BackColor = Color.White
            };
            var copy = new Button { Text = "Copy error", Location = new Point(330, 155), Size = new Size(85, 26) };
            copy.Click += delegate
            {
                try { Clipboard.SetText(message); copy.Text = "Copied"; }
                catch (Exception) { copy.Text = "Copy failed"; }
            };
            var ok = new Button { Text = "OK", Location = new Point(425, 155), Size = new Size(85, 26), DialogResult = DialogResult.OK };
            dialog.Controls.Add(text);
            dialog.Controls.Add(copy);
            dialog.Controls.Add(ok);
            dialog.AcceptButton = ok;
            dialog.CancelButton = ok;
            text.Select(0, 0);
            dialog.ShowDialog();
        }
    }
}
