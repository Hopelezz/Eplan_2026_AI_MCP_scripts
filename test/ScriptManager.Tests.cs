using System;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using Manager = ScriptManager_Extension;

public static class ScriptManagerTests
{
    private static int passed;

    public static int Run()
    {
        string directory = Path.Combine(Path.GetTempPath(), "Script Manager Tests " + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            Test("candidate attributes", delegate
            {
                Assert(Manager.IsCandidate("[DeclareAction(\"go\")] void Go() {}"), "action not detected");
                Assert(Manager.IsCandidate("[DeclareMenu()] void Menu() {}"), "menu not detected");
                Assert(Manager.IsCandidate("[DeclareRegister] void Register() {} [Start] void Run() {}"), "mixed extension not detected");
                Assert(Manager.IsCandidate("[Other, DeclareEventHandler(\"event\")] void Event() {}"), "event not detected");
                Assert(!Manager.IsCandidate("[Start] void Run() {}"), "one-shot included");
                Assert(!Manager.IsCandidate("// [DeclareAction(\"x\")]\n[Start] void Run() {}"), "comment included");
                Assert(!Manager.IsCandidate("string x = \"[DeclareMenu]\"; /* [DeclareRegister] */"), "string or comment included");
            });
            Test("discovery and missing directory", delegate
            {
                File.WriteAllText(Path.Combine(directory, "extension.cs"), "[DeclareMenu] void Go() {}");
                File.WriteAllText(Path.Combine(directory, "once.cs"), "[Start] void Go() {}");
                File.WriteAllText(Path.Combine(directory, Manager.ManagerFile), "[DeclareAction] void Go() {}");
                var files = Manager.Discover(directory);
                Assert(files.Count == 1 && files[0] == "extension.cs", "discovery returned unexpected files");
                Throws(delegate { Manager.Discover(Path.Combine(directory, "missing")); });
            });
            Test("repository extension discovery", delegate
            {
                var files = Manager.Discover(Manager.ScriptsDirectory);
                Assert(files.Contains("CopyMasterBOM_Extension.cs"), "mixed Start extension missing");
                Assert(files.Contains("Insert_PageMacro_Extension.cs"), "menu-only extension missing");
                Assert(files.Contains("PageNavi_ContextMenu_OpenFolders.cs"), "non-Extension filename missing");
                Assert(!files.Contains(Manager.ManagerFile), "manager must not list itself");
            });
            Test("variant collision", delegate
            {
                Assert(Manager.IsVariantPair("ManageStructureDescriptions_Extension.cs", "MangageStructureDescriptions_Extension.cs"), "variants not identified");
                Assert(!Manager.IsVariantPair("ManageStructureDescriptions_Extension.cs", "extension.cs"), "unrelated script flagged");
            });
            string path = Path.Combine(directory, "state", "state.xml");
            Test("successful enable and disable persist", delegate
            {
                var store = new Manager.StateStore(path);
                store.Load();
                Manager.Change(store, "extension.cs", true, delegate { return true; }, delegate { return true; });
                var reopened = new Manager.StateStore(path);
                reopened.Load();
                Assert(reopened.Entries["extension.cs"] == "enabled", "enable not saved");
                Manager.Change(reopened, "extension.cs", false, delegate { return true; }, delegate { return true; });
                store.Load();
                Assert(store.Entries.Count == 0, "disable not saved");
            });
            Test("failed and unconfirmed operations remain pending", delegate
            {
                var store = new Manager.StateStore(path);
                store.Load();
                Throws(delegate { Manager.Change(store, "extension.cs", true, delegate { return false; }, delegate { return true; }); });
                store.Load();
                Assert(store.Entries["extension.cs"] == "enabling", "failed enable lost its journal");
                Throws(delegate { Manager.Change(store, "extension.cs", false, delegate { return true; }, delegate { return true; }); });
                store.Entries.Clear();
                store.Save();
                Throws(delegate { Manager.Change(store, "extension.cs", true, delegate { return true; }, delegate { return false; }); });
                store.Load();
                Assert(store.Entries["extension.cs"] == "enabling", "unconfirmed enable lost its journal");
                store.Entries["extension.cs"] = "enabled";
                store.Save();
                Throws(delegate { Manager.Change(store, "extension.cs", false, delegate { throw new Exception("EPLAN error"); }, delegate { return true; }); });
                store.Load();
                Assert(store.Entries["extension.cs"] == "disabling", "exception lost disable journal");
            });
            Test("partial failures do not erase other records", delegate
            {
                var store = new Manager.StateStore(path);
                store.Entries.Clear();
                store.Entries.Add("missing.cs", "enabled");
                store.Save();
                Throws(delegate { Manager.Change(store, "another.cs", true, delegate { return false; }, delegate { return true; }); });
                store.Load();
                Assert(store.Entries["missing.cs"] == "enabled", "existing missing entry lost");
                Assert(store.Entries["another.cs"] == "enabling", "failed entry lost");
            });
            Test("window displays recorded missing and pending entries", delegate
            {
                var store = new Manager.StateStore(path);
                Type type = typeof(Manager).GetNestedType("ManagerWindow", BindingFlags.NonPublic);
                using (Form form = (Form)Activator.CreateInstance(type, BindingFlags.Instance | BindingFlags.NonPublic,
                    null, new object[] { store }, null))
                {
                    CheckedListBox list = null;
                    foreach (Control control in form.Controls)
                        if (control is CheckedListBox) list = (CheckedListBox)control;
                    Assert(list != null, "list missing");
                    bool missing = false;
                    bool pending = false;
                    foreach (object entry in list.Items)
                    {
                        string label = entry.ToString();
                        missing |= label.Contains("missing.cs") && label.Contains("file missing");
                        pending |= label.Contains("another.cs") && label.Contains("needs attention");
                    }
                    Assert(missing && pending, "missing or pending records are not visible");
                }
            });
            Test("unchecking and applying unloads only the selected managed script", delegate
            {
                var store = new Manager.StateStore(path);
                store.Entries.Clear();
                store.Entries.Add("CopyMasterBOM_Extension.cs", "enabled");
                store.Entries.Add("Insert_PageMacro_Extension.cs", "enabled");
                store.Save();
                int calls = 0;
                string unloaded = null;
                bool enabled = true;
                Func<string, bool, bool> invoke = delegate(string name, bool enable)
                {
                    calls++;
                    unloaded = name;
                    enabled = enable;
                    var journal = new Manager.StateStore(path);
                    journal.Load();
                    Assert(journal.Entries[name] == "disabling", "disable was not journaled before EPLAN call");
                    return true;
                };
                Type type = typeof(Manager).GetNestedType("ManagerWindow", BindingFlags.NonPublic);
                using (Form form = (Form)Activator.CreateInstance(type, BindingFlags.Instance | BindingFlags.NonPublic,
                    null, new object[] { store, invoke }, null))
                {
                    CheckedListBox list = null;
                    foreach (Control control in form.Controls)
                        if (control is CheckedListBox) list = (CheckedListBox)control;
                    Assert(list != null, "list missing");
                    for (int i = 0; i < list.Items.Count; i++)
                        if (list.Items[i].ToString().StartsWith("CopyMasterBOM_Extension.cs  ["))
                            list.SetItemChecked(i, false);
                    type.GetMethod("ApplyChanges", BindingFlags.Instance | BindingFlags.NonPublic)
                        .Invoke(form, new object[] { null, EventArgs.Empty });
                    Assert(calls == 1 && unloaded == "CopyMasterBOM_Extension.cs" && !enabled,
                        "uncheck did not invoke exactly one unload");
                    var reopened = new Manager.StateStore(path);
                    reopened.Load();
                    Assert(!reopened.Entries.ContainsKey("CopyMasterBOM_Extension.cs")
                        && reopened.Entries["Insert_PageMacro_Extension.cs"] == "enabled",
                        "unload did not persist correctly or changed another entry");
                }
            });
            Test("disable does not require confirmation after a successful action", delegate
            {
                var store = new Manager.StateStore(path);
                store.Load();
                bool confirmed = false;
                Manager.Change(store, "Insert_PageMacro_Extension.cs", false, delegate { return true; },
                    delegate { confirmed = true; return false; });
                store.Load();
                Assert(!confirmed && !store.Entries.ContainsKey("Insert_PageMacro_Extension.cs"),
                    "successful unload should not require confirmation");
            });
            Test("unchecking a failed enable can clear its record without unloading", delegate
            {
                var store = new Manager.StateStore(path);
                store.Entries.Clear();
                store.Entries.Add("ValidateProject_Extension.cs", "enabling");
                store.Entries.Add("Insert_PageMacro_Extension.cs", "enabled");
                store.Save();
                int calls = 0;
                Func<string, bool, bool> invoke = delegate { calls++; return true; };
                Func<string, string, DialogResult> choice = delegate(string name, string state)
                {
                    Assert(name == "ValidateProject_Extension.cs" && state == "enabling", "wrong pending script");
                    return DialogResult.No;
                };
                Type type = typeof(Manager).GetNestedType("ManagerWindow", BindingFlags.NonPublic);
                using (Form form = (Form)Activator.CreateInstance(type, BindingFlags.Instance | BindingFlags.NonPublic,
                    null, new object[] { store, invoke, choice }, null))
                {
                    CheckedListBox list = null;
                    foreach (Control control in form.Controls)
                        if (control is CheckedListBox) list = (CheckedListBox)control;
                    Assert(list != null, "list missing");
                    bool found = false;
                    for (int i = 0; i < list.Items.Count; i++)
                        if (list.Items[i].ToString().StartsWith("ValidateProject_Extension.cs  ["))
                        {
                            found = true;
                            list.SetItemChecked(i, false);
                        }
                    Assert(found, "pending entry not found");
                    type.GetMethod("ApplyChanges", BindingFlags.Instance | BindingFlags.NonPublic)
                        .Invoke(form, new object[] { null, EventArgs.Empty });
                    var reopened = new Manager.StateStore(path);
                    reopened.Load();
                    Assert(calls == 0 && !reopened.Entries.ContainsKey("ValidateProject_Extension.cs") &&
                        reopened.Entries["Insert_PageMacro_Extension.cs"] == "enabled", "incorrect recovery state");
                }
            });
            Test("pending recovery can unload or cancel", delegate
            {
                foreach (string state in new[] { "enabling", "disabling" })
                {
                    var store = new Manager.StateStore(path);
                    store.Entries.Clear();
                    store.Entries.Add("extension.cs", state);
                    store.Save();
                    int calls = 0;
                    Manager.RecoverPending(store, "extension.cs", DialogResult.Cancel, delegate { calls++; return true; });
                    store.Load();
                    Assert(calls == 0 && store.Entries["extension.cs"] == state, "cancel changed state");
                    Manager.RecoverPending(store, "extension.cs", DialogResult.Yes, delegate(string name)
                    {
                        calls++;
                        var journal = new Manager.StateStore(path);
                        journal.Load();
                        Assert(journal.Entries[name] == "disabling", "unload not journaled");
                        return true;
                    });
                    store.Load();
                    Assert(calls == 1 && !store.Entries.ContainsKey("extension.cs"), "pending unload not saved");
                }
            });
            Test("failed pending unload retains recovery record", delegate
            {
                var store = new Manager.StateStore(path);
                store.Entries.Clear();
                store.Entries.Add("extension.cs", "enabling");
                store.Save();
                Throws(delegate { Manager.RecoverPending(store, "extension.cs", DialogResult.Yes, delegate { return false; }); });
                store.Load();
                Assert(store.Entries["extension.cs"] == "disabling", "failed unload discarded record");
            });
            Test("failed pending record save restores memory state", delegate
            {
                string invalidParent = Path.Combine(directory, "bad-recovery-parent");
                File.WriteAllText(invalidParent, "x");
                var store = new Manager.StateStore(Path.Combine(invalidParent, "state.xml"));
                store.Entries.Add("extension.cs", "enabling");
                Throws(delegate { Manager.RecoverPending(store, "extension.cs", DialogResult.No, delegate { return true; }); });
                Assert(store.Entries["extension.cs"] == "enabling", "failed save lost pending record");
            });
            Test("save failure does not invoke EPLAN", delegate
            {
                string invalidParent = Path.Combine(directory, "not-a-directory");
                File.WriteAllText(invalidParent, "x");
                var store = new Manager.StateStore(Path.Combine(invalidParent, "state.xml"));
                bool invoked = false;
                Throws(delegate { Manager.Change(store, "extension.cs", true, delegate { invoked = true; return true; }, delegate { return true; }); });
                Assert(!invoked && store.Entries.Count == 0, "operation proceeded without saved intent");
            });
            Test("invalid state rejected", delegate
            {
                File.WriteAllText(path, "<ScriptManager version=\"1\"><Script name=\"..\\outside.cs\" state=\"enabled\" /></ScriptManager>");
                Throws(delegate { new Manager.StateStore(path).Load(); });
                File.WriteAllText(path, "<ScriptManager version=\"2\" />");
                Throws(delegate { new Manager.StateStore(path).Load(); });
            });
            Console.WriteLine("Passed " + passed + " script manager tests.");
            return 0;
        }
        finally { Directory.Delete(directory, true); }
    }

    private static void Test(string name, Action test)
    {
        test();
        passed++;
        Console.WriteLine("PASS " + name);
    }

    private static void Assert(bool condition, string message)
    {
        if (!condition) throw new Exception(message);
    }

    private static void Throws(Action action)
    {
        try { action(); }
        catch (Exception) { return; }
        throw new Exception("Expected an exception.");
    }
}
