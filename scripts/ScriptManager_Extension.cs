using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Xml.Linq;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Base;
using Eplan.EplApi.Gui;
using Eplan.EplApi.Scripting;

// Load once via File > Extras > Interfaces > Script: Load, then open Tools > Scripts > Script Manager.
// The list records only this manager's actions; it is not EPLAN's live registration list.
public class ScriptManager_Extension
{
    internal const string ScriptsDirectory = @"C:\Codebase\Eplan_2026_AI_MCP_scripts\scripts";
    internal const string ManagerFile = "ScriptManager_Extension.cs";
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
            using (ManagerWindow window = new ManagerWindow(new StateStore(path)))
                window.ShowDialog();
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

    internal static bool IsCandidate(string source)
    {
        string code = StripLiteralsAndComments(source);
        foreach (Match attribute in Regex.Matches(code, @"\[[^\]]*\]", RegexOptions.Singleline))
        {
            if (Regex.IsMatch(attribute.Value,
                @"\b(DeclareAction|DeclareRegister|DeclareMenu|DeclareEventHandler)(Attribute)?\b"))
                return true;
        }
        return false;
    }

    private static string StripLiteralsAndComments(string source)
    {
        return Regex.Replace(source,
            @"//[^\r\n]*|/\*[\s\S]*?\*/|@""(?:""""|[^""])*""|""(?:\\.|[^""\\])*""|'(?:\\.|[^'\\])*'",
            delegate(Match match) { return new string(' ', match.Length); });
    }

    internal static List<string> Discover(string directory)
    {
        List<string> names = new List<string>();
        foreach (string path in Directory.GetFiles(directory, "*.cs", SearchOption.TopDirectoryOnly))
        {
            string name = Path.GetFileName(path);
            if (!name.Equals(ManagerFile, StringComparison.OrdinalIgnoreCase) && IsCandidate(File.ReadAllText(path)))
                names.Add(name);
        }
        names.Sort(StringComparer.OrdinalIgnoreCase);
        return names;
    }

    internal static bool IsVariantPair(string first, string second)
    {
        const string a = "ManageStructureDescriptions_Extension.cs";
        const string b = "MangageStructureDescriptions_Extension.cs";
        return (first.Equals(a, StringComparison.OrdinalIgnoreCase) && second.Equals(b, StringComparison.OrdinalIgnoreCase))
            || (first.Equals(b, StringComparison.OrdinalIgnoreCase) && second.Equals(a, StringComparison.OrdinalIgnoreCase));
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
    internal static void Change(StateStore store, string name, bool enable, Func<string, bool> invoke, Func<string, bool> confirm)
    {
        Change(store, name, enable, invoke, confirm, false);
    }

    private static void Change(StateStore store, string name, bool enable, Func<string, bool> invoke,
        Func<string, bool> confirm, bool allowPendingDisable)
    {
        string current;
        bool exists = store.Entries.TryGetValue(name, out current);
        if ((enable && exists) || (!enable && (!exists || (current != "enabled" &&
            !(allowPendingDisable && (current == "enabling" || current == "disabling"))))))
            throw new InvalidOperationException("The selected script requires reconciliation before it can be changed.");
        store.Entries[name] = enable ? "enabling" : "disabling";
        try { store.Save(); }
        catch
        {
            if (exists) store.Entries[name] = current;
            else store.Entries.Remove(name);
            throw;
        }

        if (!invoke(name))
            throw new InvalidOperationException("EPLAN reported failure. The actual registration state must be checked manually.");
        if (enable && !confirm(name))
            throw new InvalidOperationException("The result was not confirmed. The actual registration state must be checked manually.");
        if (enable) store.Entries[name] = "enabled";
        else store.Entries.Remove(name);
        try { store.Save(); }
        catch
        {
            store.Entries[name] = enable ? "enabling" : "disabling";
            throw;
        }
    }

    internal static void RecoverPending(StateStore store, string name, DialogResult choice, Func<string, bool> invoke)
    {
        string state;
        if (!store.Entries.TryGetValue(name, out state) || (state != "enabling" && state != "disabling"))
            throw new InvalidOperationException("The selected script does not have a pending operation.");
        if (choice == DialogResult.Cancel) return;
        if (choice == DialogResult.Yes)
        {
            Change(store, name, false, invoke, delegate { return true; }, true);
            return;
        }
        if (choice != DialogResult.No) throw new InvalidOperationException("Invalid recovery choice.");
        store.Entries.Remove(name);
        try { store.Save(); }
        catch
        {
            store.Entries[name] = state;
            throw;
        }
    }

    private sealed class Entry
    {
        internal string Name;
        internal string State;
        internal bool Missing;
        public override string ToString()
        {
            string status = State == null ? "not managed" : State == "enabled" ? "recorded enabled; live status unknown" : "needs attention: " + State;
            return Name + "  [" + status + (Missing ? "; file missing or no longer detected" : "") + "]";
        }
    }

    private sealed class ManagerWindow : Form
    {
        private readonly StateStore store;
        private readonly CheckedListBox list = new CheckedListBox();
        private readonly Button apply = new Button();
        private readonly Button refresh = new Button();
        private readonly Button forget = new Button();
        private readonly Func<string, bool, bool> invoke;
        private readonly Func<string, string, DialogResult> chooseRecovery;

        internal ManagerWindow(StateStore stateStore) : this(stateStore, InvokeEplan) { }

        internal ManagerWindow(StateStore stateStore, Func<string, bool, bool> invokeAction)
            : this(stateStore, invokeAction, AskRecovery) { }

        internal ManagerWindow(StateStore stateStore, Func<string, bool, bool> invokeAction,
            Func<string, string, DialogResult> recoveryChoice)
        {
            store = stateStore;
            invoke = invokeAction;
            chooseRecovery = recoveryChoice;
            Text = "Script Manager";
            StartPosition = FormStartPosition.CenterScreen;
            Size = new Size(850, 560);
            MinimumSize = new Size(700, 400);
            Label info = new Label();
            info.Dock = DockStyle.Top;
            info.Height = 88;
            info.Text = "Folder: " + ScriptsDirectory + "\r\n" +
                "Check extensions to enable; uncheck manager-owned entries to disable. Apply changes below.\r\n" +
                "Recorded selections are not live EPLAN status. Scripts loaded outside this manager are not tracked.\r\n" +
                "For a pending operation, uncheck and apply to choose how to resolve it.";
            list.Dock = DockStyle.Fill;
            list.CheckOnClick = true;
            list.HorizontalScrollbar = true;
            FlowLayoutPanel buttons = new FlowLayoutPanel();
            buttons.Dock = DockStyle.Bottom;
            buttons.Height = 43;
            apply.Text = "Apply changes";
            apply.AutoSize = true;
            apply.Click += ApplyChanges;
            refresh.Text = "Refresh";
            refresh.AutoSize = true;
            refresh.Click += delegate { RefreshList(); };
            forget.Text = "Forget record";
            forget.AutoSize = true;
            forget.Click += ForgetRecord;
            Button close = new Button();
            close.Text = "Close";
            close.AutoSize = true;
            close.Click += delegate { Close(); };
            buttons.Controls.AddRange(new Control[] { apply, refresh, forget, close });
            Controls.Add(list);
            Controls.Add(buttons);
            Controls.Add(info);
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
                list.Items.Clear();
                foreach (string name in files)
                {
                    string state;
                    store.Entries.TryGetValue(name, out state);
                    Entry entry = new Entry { Name = name, State = state, Missing = !found.Contains(name) };
                    list.Items.Add(entry, state != null);
                }
            }
            catch (Exception ex) { ShowError("Could not refresh the script list:\n" + ex.Message); }
        }

        private void ApplyChanges(object sender, EventArgs e)
        {
            List<string> failures = new List<string>();
            for (int i = 0; i < list.Items.Count; i++)
            {
                Entry entry = (Entry)list.Items[i];
                bool selected = list.GetItemChecked(i);
                if (entry.State != null && entry.State != "enabled")
                {
                    if (!selected)
                    {
                        try
                        {
                            DialogResult choice = chooseRecovery(entry.Name, entry.State);
                            RecoverPending(store, entry.Name, choice, delegate(string name) { return invoke(name, false); });
                        }
                        catch (Exception ex) { failures.Add(entry.Name + ": " + ex.Message); }
                    }
                    continue;
                }
                if (selected == (entry.State == "enabled")) continue;
                if (selected)
                {
                    string warning = "Before enabling " + entry.Name + ", verify it is NOT already loaded outside this manager. " +
                        "EPLAN may offer to replace an existing registration; cancel that prompt. Do not use quiet mode.\n\n" +
                        "Continue only if this script is not already registered?";
                    foreach (string other in store.Entries.Keys)
                        if (IsVariantPair(entry.Name, other))
                            warning = "WARNING: " + other + " is also recorded by this manager. These variants share an implementation and may conflict.\n\n" + warning;
                    if (MessageBox.Show(warning, "Confirm enable", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                        continue;
                }
                try
                {
                    Change(store, entry.Name, selected,
                        delegate(string name) { return invoke(name, selected); },
                        delegate(string name)
                        {
                            string question = "Did EPLAN successfully register " + name +
                                " as a NEW registration, without replacing an existing script?";
                            return MessageBox.Show(question + "\n\nIf unsure, choose No and inspect EPLAN before reconciling.",
                                "Confirm EPLAN result", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;
                        });
                }
                catch (Exception ex)
                {
                    failures.Add(entry.Name + ": " + ex.Message);
                }
            }
            RefreshList();
            if (failures.Count != 0)
                ShowError("Some changes were not completed:\n\n" + string.Join("\n", failures.ToArray()) +
                    "\n\nCheck EPLAN's registration state before retrying or forgetting a record.");
        }

        private static DialogResult AskRecovery(string name, string state)
        {
            return MessageBox.Show(name + " has an unfinished " + state + " operation. The manager cannot tell whether EPLAN loaded it.\n\n" +
                "Yes: ask EPLAN to unload it (only if it is the manager's registration).\n\n" +
                "No: clear the manager's record without unloading (only if you have verified it is not loaded).\n\n" +
                "Cancel: leave the pending record unchanged.",
                "Resolve pending script", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Warning);
        }

        private static bool InvokeEplan(string name, bool enable)
        {
            ActionCallingContext context = new ActionCallingContext();
            context.AddParameter("ScriptFile", Path.Combine(ScriptsDirectory, name));
            if (enable) context.AddParameter("ShowDecider", "true");
            return new CommandLineInterpreter().Execute(enable ? "RegisterScript" : "UnregisterScript", context);
        }

        private void ForgetRecord(object sender, EventArgs e)
        {
            Entry entry = list.SelectedItem as Entry;
            if (entry == null || entry.State == null)
            {
                ShowError("Select a recorded script first.");
                return;
            }
            if (MessageBox.Show("This removes only the manager's record for " + entry.Name +
                ". It does NOT unregister the script. Check and resolve its actual EPLAN registration first. Continue?",
                "Forget record", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
            string old = store.Entries[entry.Name];
            store.Entries.Remove(entry.Name);
            try { store.Save(); }
            catch (Exception ex)
            {
                store.Entries[entry.Name] = old;
                ShowError("Could not save the manager state:\n" + ex.Message);
            }
            RefreshList();
        }
    }
}
