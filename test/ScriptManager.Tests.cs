using System;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using Manager = Manager_Scripts;

public static class ScriptManagerTests
{
    private static int passed;

    public static int Run()
    {
        string directory = Path.Combine(Path.GetTempPath(), "Script Manager Tests " + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            Test("discovery lists all scripts except the manager", delegate
            {
                File.WriteAllText(Path.Combine(directory, "extension.cs"), "[DeclareMenu] void Go() {}");
                File.WriteAllText(Path.Combine(directory, "once.cs"), "[Start] void Go() {}");
                File.WriteAllText(Path.Combine(directory, Manager.ManagerFile), "");
                var files = Manager.Discover(directory);
                Assert(files.Count == 2 && files[0] == "extension.cs" && files[1] == "once.cs",
                    "discovery returned unexpected files");
                Throws(delegate { Manager.Discover(Path.Combine(directory, "missing")); });
            });
            Test("ribbon cleanup targets only known unregistered actions", delegate
            {
                int lookups = 0;
                Func<string, bool> registered = delegate(string action)
                {
                    lookups++;
                    return action == "ExportPDFRev";
                };
                Assert(Manager.IsInactiveRepositoryCommand("ExportPDFByScheme", registered), "inactive command retained");
                Assert(!Manager.IsInactiveRepositoryCommand("ExportPDFRev", registered), "registered command removed");
                Assert(!Manager.IsInactiveRepositoryCommand("ExternalAction", registered), "unrelated command removed");
                Assert(!Manager.IsInactiveRepositoryCommand("ExportPDFByScheme /option:1", registered),
                    "customized command removed");
                Assert(lookups == 2, "unrelated commands must not be checked");
            });
            string path = Path.Combine(directory, "state", "state.xml");
            Test("row buttons load and unload only the selected script", delegate
            {
                var store = new Manager.StateStore(path);
                store.Entries.Add("Script_Insert_X67_Pages.cs", "enabled");
                store.Save();
                int calls = 0;
                int cleanups = 0;
                Func<string, bool, bool> invoke = delegate(string name, bool enable)
                {
                    calls++;
                    Assert(name == "Script_BOM_Copy.cs", "wrong script invoked");
                    var journal = new Manager.StateStore(path);
                    journal.Load();
                    Assert(journal.Entries[name] == (enable ? "enabling" : "disabling"), "operation not journaled");
                    return true;
                };
                Type type = typeof(Manager).GetNestedType("ManagerWindow", BindingFlags.NonPublic);
                using (Form form = (Form)Activator.CreateInstance(type, BindingFlags.Instance | BindingFlags.NonPublic,
                    null, new object[] { store, invoke, new Action(delegate { cleanups++; }) }, null))
                {
                    DataGridView list = FindList(form);
                    Label summary = (Label)type.GetField("summary", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(form);
                    Assert(summary.Text.Contains("1 recorded loaded"), "initial summary incorrect");
                    int row = FindRow(list, "Script_BOM_Copy.cs");
                    Assert((string)list.Rows[row].Cells["Status"].Value == "Not loaded", "new script status incorrect");
                    AssertButtons(list, row, true, false);
                    ClickAction(type, form, list, row, "Unload");
                    Assert(calls == 0, "disabled unload invoked EPLAN");
                    ClickAction(type, form, list, row, "Load");
                    row = FindRow(list, "Script_BOM_Copy.cs");
                    Assert((string)list.Rows[row].Cells["Status"].Value == "Loaded", "loaded status missing");
                    Assert(summary.Text.Contains("2 recorded loaded"), "summary did not update after load");
                    Assert(cleanups == 0, "load triggered ribbon cleanup");
                    AssertButtons(list, row, false, true);
                    ClickAction(type, form, list, row, "Load");
                    Assert(calls == 1, "disabled load invoked EPLAN");
                    ClickAction(type, form, list, row, "Unload");
                    row = FindRow(list, "Script_BOM_Copy.cs");
                    Assert((string)list.Rows[row].Cells["Status"].Value == "Not loaded", "unloaded status incorrect");
                    Assert(summary.Text.Contains("1 recorded loaded"), "summary did not update after unload");
                    Assert(cleanups == 1, "unload did not trigger ribbon cleanup");
                    AssertButtons(list, row, true, false);
                    var reopened = new Manager.StateStore(path);
                    reopened.Load();
                    Assert(calls == 2 && !reopened.Entries.ContainsKey("Script_BOM_Copy.cs")
                        && reopened.Entries["Script_Insert_X67_Pages.cs"] == "enabled", "incorrect saved state");
                }
            });
            Test("failures remain unknown and retries can succeed", delegate
            {
                var store = new Manager.StateStore(path);
                store.Load();
                Throws(delegate { Manager.Change(store, "extension.cs", true, delegate { return false; }); });
                store.Load();
                Assert(store.Entries["extension.cs"] == "enabling", "failed load lost its journal");
                Manager.Change(store, "extension.cs", true, delegate { return true; });
                store.Load();
                Assert(store.Entries["extension.cs"] == "enabled", "load retry not saved");
                Throws(delegate { Manager.Change(store, "extension.cs", false, delegate { throw new Exception("EPLAN error"); }); });
                store.Load();
                Assert(store.Entries["extension.cs"] == "disabling", "failed unload lost its journal");
                Manager.Change(store, "extension.cs", false, delegate { return true; });
                store.Load();
                Assert(!store.Entries.ContainsKey("extension.cs"), "unload retry not saved");
            });
            Test("legacy pending and missing records remain actionable", delegate
            {
                var store = new Manager.StateStore(path);
                store.Entries.Clear();
                store.Entries.Add("missing.cs", "enabled");
                store.Entries.Add("missing-pending.cs", "enabling");
                store.Entries.Add("Script_BOM_Copy.cs", "enabling");
                store.Entries.Add("Script_Insert_X67_Pages.cs", "disabling");
                store.Save();
                Type type = typeof(Manager).GetNestedType("ManagerWindow", BindingFlags.NonPublic);
                using (Form form = (Form)Activator.CreateInstance(type, BindingFlags.Instance | BindingFlags.NonPublic,
                    null, new object[] { store, new Func<string, bool, bool>(delegate { return true; }) }, null))
                {
                    DataGridView list = FindList(form);
                    Label summary = (Label)type.GetField("summary", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(form);
                    Assert(summary.Text.Contains("3 unknown"), "unknown summary incorrect");
                    int missing = FindRow(list, "missing.cs");
                    int pending = FindRow(list, "Script_BOM_Copy.cs");
                    Assert(((string)list.Rows[missing].Cells["Status"].Value).Contains("file missing"), "missing status absent");
                    AssertButtons(list, missing, false, true);
                    Assert(((string)list.Rows[pending].Cells["Status"].Value).StartsWith("Unknown"), "pending status absent");
                    AssertButtons(list, pending, true, false);
                    AssertButtons(list, FindRow(list, "Script_Insert_X67_Pages.cs"), false, true);
                    AssertButtons(list, FindRow(list, "missing-pending.cs"), false, true);
                }
            });
            Test("save failure does not invoke EPLAN", delegate
            {
                string invalidParent = Path.Combine(directory, "not-a-directory");
                File.WriteAllText(invalidParent, "x");
                var store = new Manager.StateStore(Path.Combine(invalidParent, "state.xml"));
                bool invoked = false;
                Throws(delegate { Manager.Change(store, "extension.cs", true, delegate { invoked = true; return true; }); });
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

    private static DataGridView FindList(Form form)
    {
        foreach (Control control in form.Controls)
            if (control is DataGridView) return (DataGridView)control;
        throw new Exception("Script list missing.");
    }

    private static int FindRow(DataGridView list, string name)
    {
        foreach (DataGridViewRow row in list.Rows)
            if ((string)row.Cells["Script"].Value == name) return row.Index;
        throw new Exception("Script row missing: " + name);
    }

    private static void AssertButtons(DataGridView list, int row, bool load, bool unload)
    {
        Assert((string)list.Rows[row].Cells["Load"].Value == "Load"
            && (string)list.Rows[row].Cells["Unload"].Value == "Unload"
            && object.Equals(list.Rows[row].Cells["Load"].Tag, load)
            && object.Equals(list.Rows[row].Cells["Unload"].Tag, unload), "incorrect button state");
    }

    private static void ClickAction(Type type, Form form, DataGridView list, int row, string action)
    {
        type.GetMethod("ChangeScript", BindingFlags.Instance | BindingFlags.NonPublic)
            .Invoke(form, new object[] { list, new DataGridViewCellEventArgs(list.Columns[action].Index, row) });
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
