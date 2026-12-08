using System;
using System.Collections.Generic;
using Replace = Exchange_Macro_SensorActuator;

public static class ReplaceSensorActuatorTests
{
    public static int Run()
    {
        try
        {
            Label("-X01", "1");
            Label("Q0023", "23");
            Label("-q000", "0");
            Label("-B004", "4");
            foreach (string invalid in new[] { "", "-X", "ABC", "-Q1A" })
                Throws(delegate { Replace.ParseLabel(invalid); });

            var source = new Function();
            var text = new PathText { Contents = "en_US@AT ONGOING STOP;de_DE@STOPP;" };
            Replace.BatchRequest batch = ReadBatch(new object[] { source, text, source, new Placement() });
            Replace.Request request = batch.Replacements[0];
            Assert(batch.Originals.Count == 3 && request.Variant == 0 && request.Label == "1",
                "Selection deduplication / category mapping and DT label parsing failed.");
            Assert(object.Equals(request.Location, source.Location) && object.Equals(request.Text, text.Contents),
                "Device location / multilingual path text not captured.");
            Throws(delegate { Read(new object[] { source }); });
            Throws(delegate { Read(new object[] { source, text, new Function() }); });
            Throws(delegate { Read(new object[] { source, text, new PathText() }); });
            Throws(delegate { Read(new object[] { source, new PathText { Page = new object() } }); });
            Throws(delegate { Read(new object[] { source, text, new Group() }); });
            Throws(delegate { Read(new object[] { source, text, new Placement { Group = new object() } }); });
            Throws(delegate { Read(new object[] { source, text, new Placement { IsReadOnly = true } }); });
            var unsupportedCategory = new Function { FunctionCategory = "GeneralDevice" };
            Throws(delegate { Read(new object[] { unsupportedCategory, text }); }, "Unsupported function category");

            var stopSwitch = new Function { FunctionCategory = "StopSwitch" };
            stopSwitch.Properties.FUNC_DEVICETAG_FULL = "W27";
            Replace.Request stopSwitchRequest = Read(new object[] { stopSwitch, text });
            Assert(stopSwitchRequest.Variant == 4 && stopSwitchRequest.Label == "27",
                "Limit switch NC category StopSwitch must select macro Variant E.");

            var valve = new Function { FunctionCategory = "Valve" };
            valve.Properties.FUNC_DEVICETAG_FULL = "Q01";
            var path = new PathText { Contents = "??_??@ONGOING\nSTOP;" };
            var cable = new Function { FunctionCategory = "Cable" };
            cable.Properties.FUNC_DEVICETAG_FULL = "";
            var wire1 = new Function { FunctionCategory = "Wire" };
            var wire2 = new Function { FunctionCategory = "Wire" };
            wire1.Properties.FUNC_DEVICETAG_FULL = "";
            wire2.Properties.FUNC_DEVICETAG_FULL = "";
            batch = ReadBatch(new object[] { new Placement(), new Placement(), new Placement(), path,
                new Placement(), valve, cable, wire1, wire2 });
            request = batch.Replacements[0];
            Assert(batch.Originals.Count == 9 && request.Variant == 1 && request.Label == "1" &&
                object.Equals(request.Location, valve.Location) && object.Equals(request.Text, path.Contents),
                "The reported nine-object valve must select macro B from its category, not its source symbol variant.");
            Throws(delegate { Read(new object[] { cable, wire1, path }); });
            Throws(delegate { Read(new object[] { valve, source, cable, path }); });
            valve.Properties.FUNC_DEVICETAG_FULL = "";
            Throws(delegate { Read(new object[] { valve, path }); });
            request = Read(new object[] { source, text });

            var target = new PathText { Contents = "Sensor" };
            var lbl = new Placeholder("#<LBL>", "1");
            var length = new Placeholder("<LGTH>", "5");
            lbl.OnApply = delegate { target.Contents = "Sensor"; };
            length.OnApply = delegate { target.Contents = "Valve"; };
            var nested = new Group { SubPlacements = new object[] { target, lbl, length } };
            var macro = new object[] { nested, target };
            var manager = new Manager();
            bool deleted = false;
            Execute(manager, delegate { deleted = true; },
                delegate
                {
                    Assert(deleted, "Originals still occupy the insertion point; EPLAN would reject overlapping symbols.");
                    Configure(macro, request.Text);
                });
            Assert(deleted && manager.Step.Disposed && manager.Step.Undos == 0,
                "Valid replacement must retain its changes in a completed undo step.");
            Assert(object.Equals(target.Contents, text.Contents),
                "The saved path text was not transferred after removing the originals.");
            Assert(lbl.Applied == "1" && length.Applied == "5" && !lbl.AppliedPageData && !length.AppliedPageData,
                "Named value sets were not applied, or page/project data was modified.");

            var missing = new Placeholder("LGTH", "4", "6");
            manager = new Manager { OnUndo = delegate { deleted = false; } };
            deleted = false;
            Throws(delegate
            {
                Execute(manager,
                    delegate { deleted = true; },
                    delegate { Configure(new object[] { target, lbl, missing }, request.Text); });
            });
            Assert(!deleted && manager.Step.Undos == 1 && !manager.Step.AllowRedo && manager.Step.Disposed,
                "Missing value set must restore deleted originals, with no incomplete Redo.");
            Throws(delegate { Configure(new object[] { lbl, length }, request.Text); });
            Throws(delegate { Configure(new object[] { target, new PathText(), lbl, length }, request.Text); });
            Throws(delegate { Configure(new object[] { target, lbl, length, new Placeholder("LBL", "1") }, request.Text); });
            Throws(delegate { Configure(new object[0], request.Text); });

            bool inserted = false;
            manager = new Manager { OnUndo = delegate { inserted = false; deleted = false; } };
            Throws(delegate
            {
                Execute(manager,
                    delegate { deleted = true; throw new InvalidOperationException("Delete failed"); },
                    delegate { inserted = true; });
            }, "Delete failed");
            Assert(!inserted && !deleted && manager.Step.Undos == 1 && manager.Step.Disposed,
                "Delete failure must restore partial deletion and must not insert the macro.");

            manager = new Manager { OnUndo = delegate { inserted = false; deleted = false; } };
            Throws(delegate
            {
                Execute(manager, delegate { deleted = true; },
                    delegate
                    {
                        Assert(deleted, "Insertion must follow deletion.");
                        inserted = true;
                        throw new InvalidOperationException("Macro insertion failed after partial placement");
                    });
            }, "Macro insertion failed after partial placement");
            Assert(!inserted && !deleted && manager.Step.Undos == 1 && !manager.Step.AllowRedo,
                "Insertion failure must remove partial placements and restore the originals.");

            manager = new Manager();
            deleted = false;
            Execute(manager,
                delegate { deleted = true; },
                delegate { manager.InternalCommits++; });
            Assert(deleted && manager.InternalCommits == 1 && manager.Step.Undos == 0,
                "An API-internal commit must not block a successful undo-scoped replacement.");
            manager = new Manager { FailUndo = true };
            Throws(delegate
            {
                Execute(manager,
                    delegate { }, delegate { throw new InvalidOperationException("Insertion failed"); });
            }, "Undo rollback failed");
            Assert(manager.Step.Disposed, "Undo scope leaked after a rollback failure.");

            TestMultipleDevices();
            TestReportedFortyObjectSelection();
            Console.WriteLine("PASS: function-category mapping, DT labels, selection safety, left-to-right pairing, whole-batch undo, macro configuration, and failure paths.");
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex);
            return 1;
        }
    }

    private static Replace.Request Read(object[] items)
    {
        return ReadBatch(items).Replacements[0];
    }

    private static Replace.BatchRequest ReadBatch(object[] items)
    {
        return Replace.ReadSelection(items, typeof(Placement), typeof(Function), typeof(PathText), typeof(Group));
    }

    private static void Execute(Manager manager, Action remove, Action insert)
    {
        var batch = new Replace.BatchRequest();
        batch.Originals.Add(new object());
        batch.Replacements.Add(new Replace.Request { DeviceTag = "X01" });
        Replace.ReplaceWithUndo(manager, batch, delegate(object item) { remove(); },
            delegate(Replace.Request request) { insert(); });
    }

    private static void TestMultipleDevices()
    {
        var left = new Function { Location = new Point(36, 104) };
        var right = new Function { Location = new Point(136, 104), FunctionCategory = "Valve" };
        right.Properties.FUNC_DEVICETAG_FULL = "Q02";
        var leftText = new PathText { Location = new Point(52, 72), Contents = "en_US@LEFT SENSOR;" };
        var rightText = new PathText { Location = new Point(152, 72), Contents = "en_US@RIGHT VALVE;" };
        var cable = new Function { FunctionCategory = "Cable" };
        Replace.BatchRequest batch = ReadBatch(new object[] { rightText, leftText, cable, right, left, cable, rightText });
        Assert(batch.Originals.Count == 5 && batch.Replacements.Count == 2,
            "Multiple selection must retain all unique originals and one request per device.");
        Replace.Request first = batch.Replacements[0];
        Replace.Request second = batch.Replacements[1];
        Assert(first.Variant == 0 && first.Label == "1" && object.Equals(first.Text, leftText.Contents) &&
            object.Equals(first.Location, left.Location), "Leftmost device/text pairing is incorrect.");
        Assert(second.Variant == 1 && second.Label == "2" && object.Equals(second.Text, rightText.Contents) &&
            object.Equals(second.Location, right.Location), "Rightmost device/text pairing is incorrect.");

        var removed = new List<object>();
        var placed = new List<Replace.Request>();
        var manager = new Manager();
        Replace.ReplaceWithUndo(manager, batch, removed.Add, delegate(Replace.Request request)
        {
            Assert(removed.Count == batch.Originals.Count, "All originals must be removed before the first macro is inserted.");
            var target = new PathText { Contents = "Default" };
            var lbl = new Placeholder("LBL", request.Label);
            var length = new Placeholder("LGTH", "5");
            Replace.ConfigureMacro(new object[] { target, lbl, length }, typeof(Group), typeof(PathText),
                typeof(Placeholder), request.Label, request.Text);
            Assert(lbl.Applied == request.Label && object.Equals(target.Contents, request.Text),
                "Each macro must receive its own label and text.");
            placed.Add(request);
        });
        Assert(removed.Count == 5 && placed.Count == 2 && manager.Step.Undos == 0 && manager.Step.Disposed,
            "Successful batch did not replace every device under one undo step.");

        removed.Clear();
        placed.Clear();
        manager = new Manager { OnUndo = delegate { removed.Clear(); placed.Clear(); } };
        int attempted = 0;
        Throws(delegate
        {
            Replace.ReplaceWithUndo(manager, batch, removed.Add, delegate(Replace.Request request)
            {
                placed.Add(request);
                attempted++;
                if (request == second) throw new InvalidOperationException("Second macro failed");
            });
        }, "Device 'Q02'");
        Assert(attempted == 2 && removed.Count == 0 && placed.Count == 0 &&
            manager.Step.Undos == 1 && !manager.Step.AllowRedo,
            "Failure of a later macro must undo earlier replacements and all deletions.");

        Throws(delegate { ReadBatch(new object[] { left, right, leftText }); }, "2 devices and 1 Path Function Texts");
        right.Location = new Point(36, 200);
        Throws(delegate { ReadBatch(new object[] { left, right, leftText, rightText }); }, "Devices share an X coordinate");
        right.Location = new Point(136, 104);
        rightText.Location = new Point(52, 20);
        Throws(delegate { ReadBatch(new object[] { left, right, leftText, rightText }); }, "Path Function Texts share an X coordinate");
        rightText.Location = new Point(152, 72);
        right.Location = new Point(double.NaN, 104);
        Throws(delegate { ReadBatch(new object[] { left, right, leftText, rightText }); }, "X coordinate is invalid");
        right.Location = new Point(136, 104);
        rightText.Contents = "";
        Throws(delegate { ReadBatch(new object[] { left, right, leftText, rightText }); }, "Q02");
        rightText.Contents = "RIGHT";
        right.Properties.FUNC_DEVICETAG_FULL = "K02";
        batch = ReadBatch(new object[] { left, right, leftText, rightText });
        Assert(batch.Replacements[1].Variant == 1 && batch.Replacements[1].Label == "2",
            "The device-tag prefix must not override its symbol variant or numeric label.");
    }

    private static void Configure(object[] items, object text)
    {
        Replace.ConfigureMacro(items, typeof(Group), typeof(PathText), typeof(Placeholder), "1", text);
    }

    private static void TestReportedFortyObjectSelection()
    {
        string[] tags = { "X01", "X03", "B04", "X07", "X10" };
        string[] texts = { "??_??@AT ON-GOING\nSTOP;", "??_??@AT DISCHARGER\nSTOP;", "??_??@BAG EMPTY;",
            "??_??@OFF-GOING\nBUFFER\nFULL/RESET;", "??_??@ON-GOING\nBUFFER\nFULL/RESET;" };
        string[] labels = { "1", "3", "4", "7", "10" };
        var items = new List<object>();
        for (int i = 0; i < tags.Length; i++)
        {
            double x = 36 + i * 44;
            items.Add(new Placement { Location = new Point(x, 84) });
            items.Add(new PathText { Location = new Point(x + 8, 72), Contents = texts[i] });
            items.Add(new Placement { Location = new Point(x + 16, 84) });
        }
        for (int i = 0; i < tags.Length; i++)
        {
            double x = 36 + i * 44;
            items.Add(new Function { FunctionCategory = "Cable", Location = new Point(x - 4, 148) });
            items.Add(new Function { FunctionCategory = "Wire", Location = new Point(x, 148) });
            var device = new Function
            {
                FunctionCategory = i == 1 ? "Valve" : i == 2 ? "LightBarrier" : "ProximitySwitch",
                Location = new Point(x, 104)
            };
            device.Properties.FUNC_DEVICETAG_FULL = tags[i];
            device.SymbolVariant.VariantNr = 0;
            items.Add(device);
            items.Add(new Function { FunctionCategory = "Wire", Location = new Point(x + 8, 148) });
            items.Add(new Function { FunctionCategory = "Wire", Location = new Point(x + 16, 148) });
        }
        Replace.BatchRequest batch = ReadBatch(items.ToArray());
        Assert(batch.Originals.Count == 40 && batch.Replacements.Count == 5,
            "The supplied forty-object selection must produce exactly five replacements.");
        for (int i = 0; i < tags.Length; i++)
        {
            Replace.Request request = batch.Replacements[i];
            var point = (Point)request.Location;
            int expectedVariant = i == 1 ? 1 : i == 2 ? 3 : 0;
            Assert(request.DeviceTag == tags[i] && request.Variant == expectedVariant && request.Label == labels[i] &&
                object.Equals(request.Text, texts[i]) && point.X == 36 + i * 44 && point.Y == 104,
                "Incorrect device category/text/label/location pairing for " + tags[i]);
        }
        int removed = 0;
        int inserted = 0;
        var manager = new Manager();
        Replace.ReplaceWithUndo(manager, batch, delegate(object item) { removed++; },
            delegate(Replace.Request request)
            {
                Assert(removed == 40, "The complete original selection must be cleared before placing any macro.");
                inserted++;
            });
        Assert(inserted == 5 && manager.Step.Disposed && manager.Step.Undos == 0,
            "The supplied selection must finish all five replacements under one undo step.");
    }

    private static void Label(string tag, string label)
    {
        string actualLabel = Replace.ParseLabel(tag);
        Assert(actualLabel == label, "Wrong label for " + tag);
    }

    private static void Assert(bool condition, string message)
    {
        if (!condition) throw new Exception(message);
    }

    private static void Throws(Action action, string message = null)
    {
        try { action(); }
        catch (Exception ex)
        {
            Assert(message == null || ex.Message.Contains(message), "Unexpected error: " + ex.Message);
            return;
        }
        throw new Exception("Expected operation to be rejected.");
    }

    public class Placement
    {
        private static readonly object DefaultPage = new object();
        public bool IsValid { get { return true; } }
        public bool IsReadOnly { get; set; }
        public object Group { get; set; }
        public object Page { get; set; }
        public object Location { get; set; }
        public Placement() { Page = DefaultPage; Location = new object(); }
    }

    public class Point
    {
        public double X { get; private set; }
        public double Y { get; private set; }
        public Point(double x, double y) { X = x; Y = y; }
    }

    public class Function : Placement
    {
        public string FunctionCategory { get; set; }
        public FunctionProperties Properties { get; private set; }
        public SymbolVariant SymbolVariant { get; set; }
        public Function()
        {
            FunctionCategory = "ProximitySwitch";
            Properties = new FunctionProperties { FUNC_DEVICETAG_FULL = "-X01" };
            SymbolVariant = new SymbolVariant { VariantNr = 0 };
        }
    }

    public class SymbolVariant
    {
        public int VariantNr { get; set; }
    }

    public class FunctionProperties
    {
        public string FUNC_DEVICETAG_FULL { get; set; }
        public string FUNC_DEVICETAG_NESTED_WITHSEPARATOR { get { return ""; } }
    }

    public class PathText : Placement
    {
        public object Contents { get; set; }
    }

    public class Group : Placement
    {
        public object[] SubPlacements { get; set; }
    }

    public class Placeholder : Placement
    {
        public string Name { get; set; }
        public HashSet<string> ValueSets;
        public string Applied;
        public bool AppliedPageData;
        public Action OnApply;
        public Placeholder(string name, params string[] records)
        {
            Name = name;
            ValueSets = new HashSet<string>(records);
        }
        public void ApplyRecord(string record, bool pageData)
        {
            Applied = record;
            AppliedPageData = pageData;
            if (OnApply != null) OnApply();
        }
    }

    public class Manager
    {
        public bool FailUndo;
        public int InternalCommits;
        public Action OnUndo;
        public UndoStep Step;
        public UndoStep CreateUndoStep() { return Step = new UndoStep { FailUndo = FailUndo, OnUndo = OnUndo }; }
    }

    public class UndoStep : IDisposable
    {
        public bool FailUndo;
        public bool AllowRedo;
        public bool Disposed;
        public int Undos;
        public Action OnUndo;
        public void SetUndoDescription(string description) { }
        public void DoUndo(bool allowRedo)
        {
            if (FailUndo) throw new InvalidOperationException("Undo failed");
            Undos++;
            AllowRedo = allowRedo;
            if (OnUndo != null) OnUndo();
        }
        public void Dispose() { Disposed = true; }
    }
}

// Compile-only checks keep reflective script calls aligned with the installed API.
internal static class SensorActuatorApiContract
{
    internal static void Check(Eplan.EplApi.HEServices.SelectionSet selection,
        Eplan.EplApi.DataModel.Function function, Eplan.EplApi.DataModel.Graphics.PathText text,
        Eplan.EplApi.DataModel.Graphics.PlaceHolder placeholder, Eplan.EplApi.DataModel.Group group,
        Eplan.EplApi.DataModel.TransactionManager manager)
    {
        selection.LockProjectByDefault = true;
        object document = selection.Document;
        Eplan.EplApi.DataModel.StorableObject[] items = selection.Selection;
        Eplan.EplApi.DataModel.Placement parent = function.Group;
        string tag = function.Properties.FUNC_DEVICETAG_FULL.ToString();
        string category = function.FunctionCategory.ToString();
        double x = function.Location.X;
        Eplan.EplApi.Base.MultiLangString contents = text.Contents;
        text.Contents = contents;
        string name = placeholder.Name;
        bool contains = placeholder.ValueSets.Contains("5");
        placeholder.ApplyRecord("5", false);
        Eplan.EplApi.DataModel.Placement[] children = group.SubPlacements;
        function.Page.SmartLock();
        new Eplan.EplApi.HEServices.Insert().WindowMacro("macro.ema",
            Eplan.EplApi.DataModel.MasterData.WindowMacro.Enums.RepresentationType.Default,
            0, function.Page, function.Location, Eplan.EplApi.HEServices.Insert.MoveKind.Absolute,
            Eplan.EplApi.DataModel.MasterData.WindowMacro.Enums.NumerationMode.None, true);
        if (!manager.IsEplanTransactionRunning)
        {
            using (var undoManager = new Eplan.EplApi.DataModel.UndoManager())
            using (Eplan.EplApi.DataModel.UndoStep undo = undoManager.CreateUndoStep())
            {
                undo.SetUndoDescription("Replace with Sensor / Actuator");
                undo.DoUndo(false);
            }
        }
        if (function.IsValid && !function.IsReadOnly) function.Remove();
        GC.KeepAlive(new object[] { document, items, parent, tag, category, x, name, contains, children });
    }
}
