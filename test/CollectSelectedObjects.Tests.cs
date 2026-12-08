using System;
using System.Runtime.CompilerServices;
using Collect = Collect_Objects_Data;

public static class CollectSelectedObjectsTests
{
    public static int Run()
    {
        try
        {
            string originalText = "en_US@AT ONGOING STOP;\r\nde_DE@STOPP;\\literal\\text;" + new string('z', 40000);
            var child = new Item { Contents = originalText };
            var root = new Item { SubPlacements = new object[] { child } };
            child.PropertyPlacements = new object[] { root };
            string report = Collect.BuildReport(new object[] { root, child, root });
            Contains(report, "Objects reported: 2");
            Contains(report, "Object #1 | Selection[1]");
            Contains(report, "AT ONGOING STOP;\\r\\nde_DE@STOPP;\\\\literal\\\\text;");
            Contains(report, new string('z', 40000));
            Contains(report, "Location.X = 12.5");
            Contains(report, "Location.Y = -25");
            Assert(child.Contents == originalText, "The diagnostic changed source text.");

            var indexed = new Value
            {
                Id = new PropertyId("20201"),
                Definition = new Definition { Name = "Indexed text", IsIndexed = true, Type = "MultiLangString" }
            };
            var properties = new Properties { ExistingValues = new[] { indexed } };
            report = Collect.BuildReport(new object[] { new Item { Properties = properties } });
            Contains(report, "ID 20201 | Indexed text");
            Contains(report, "[3] = value 3");
            Contains(report, "[9] = value 9");
            Contains(report, "[9] (all languages) = en_US@value 9;de_DE@Wert 9;");
            Contains(report, "FUNC_TEXT_AUTOMATIC");

            report = Collect.BuildReport(new object[] { new BrokenItem(), new Item { Contents = "AFTER ERROR" } });
            Contains(report, "ERROR: InvalidOperationException: Getter unavailable");
            Contains(report, "AFTER ERROR");
            Contains(report, "read errors: 1");

            report = Collect.BuildReport(new object[] { new Placeholder() });
            Contains(report, "Variable[0] = LBL");
            Contains(report, "ValueSet[0] = 1");
            Contains(report, "ValueSet[1] = 5");
            Contains(report, "ValueSet[2] = 12");
            Contains(report, "LBL = en_US@LBL:12;");
            Contains(report, "read errors: 0");

            SelectionFixture.Data = new object[] { new RequiresScopeItem() };
            string captured = Collect.CaptureSelection(typeof(SelectionFixture), typeof(LockingScope));
            Contains(captured, "Captured inside scope");
            Assert(!LockingScope.Active && LockingScope.Disposals == 1, "Scope leaked after collection.");
            SelectionFixture.Data = new object[0];
            Throws(delegate { Collect.CaptureSelection(typeof(SelectionFixture), typeof(LockingScope)); });
            Assert(!LockingScope.Active && LockingScope.Disposals == 2, "Scope leaked after failure.");
            Throws(delegate { Collect.BuildReport(null); });
            Throws(delegate { Collect.BuildReport(new object[0]); });
            Console.WriteLine("PASS: locking-scope regression, read-only capture, nested/cyclic selections, untruncated text, indexed multilingual properties, read errors, and placeholder tables.");
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex);
            return 1;
        }
    }

    private static void Contains(string text, string expected)
    {
        Assert(text.Contains(expected), "Missing report content: " + expected);
    }

    private static void Assert(bool condition, string message)
    {
        if (!condition) throw new Exception(message);
    }

    private static void Throws(System.Action action)
    {
        try { action(); }
        catch (InvalidOperationException) { return; }
        throw new Exception("Expected operation to fail.");
    }

    public class Item
    {
        public string Name { get { return "Original"; } }
        public string Contents { get; set; }
        public object[] SubPlacements { get; set; }
        public object[] PropertyPlacements { get; set; }
        public Properties Properties { get; set; }
        public Point Location { get { return new Point(); } }
        public Item() { Properties = new Properties { ExistingValues = new Value[0] }; }
    }

    public class Point
    {
        public double X { get { return 12.5; } }
        public double Y { get { return -25; } }
    }

    public class BrokenItem
    {
        public string Failure { get { throw new InvalidOperationException("Getter unavailable"); } }
    }

    public class Properties
    {
        public Value[] ExistingValues { get; set; }
        public Value FUNC_TEXT_AUTOMATIC { get { return new Value { Id = new PropertyId("20011") }; } }
    }

    public class Definition
    {
        public string Name { get; set; }
        public string Type { get; set; }
        public bool IsIndexed { get; set; }
        public bool IsReadOnly { get { return true; } }
    }

    public class Value
    {
        public PropertyId Id { get; set; }
        public Definition Definition { get; set; }
        public bool IsEmpty { get { return false; } }
        public int[] Indexes { get { return new[] { 3, 9 }; } }
        private int index;
        public Value() { Definition = new Definition { Name = "Function text", Type = "MultiLangString" }; }
        public Value this[int number] { get { return new Value { index = number }; } }
        public override string ToString() { return "value " + index; }
        public string ToMultiLangString() { return "en_US@value " + index + ";de_DE@Wert " + index + ";"; }
    }

    public class PropertyId
    {
        public string AsString { get; private set; }
        public PropertyId(string value) { AsString = value; }
    }

    public class Placeholder
    {
        public string Name { get { return "#<LBL>"; } }
        public int NumberOfRecords { get { return 3; } }
        public VariableList Variables = new VariableList();
        public ValueTable Values = new ValueTable();
        [IndexerName("NameOfRecord")]
        public string this[int i] { get { return new[] { "1", "5", "12" }[i]; } }
    }

    public class VariableList
    {
        public int Count { get { return 1; } }
        public Variable this[int i] { get { return new Variable(); } }
    }

    public class Variable
    {
        public string Name { get { return "LBL"; } }
        public bool IsChangeable { get { return false; } }
    }

    public class ValueTable
    {
        public string this[string variable, string record] { get { return "en_US@" + variable + ":" + record + ";"; } }
    }

    public class LockingScope : IDisposable
    {
        public static bool Active;
        public static int Disposals;
        public LockingScope() { Assert(!Active, "Nested scope"); Active = true; }
        public void Dispose() { Active = false; Disposals++; }
    }

    public class SelectionFixture
    {
        public static object[] Data;
        public bool LockSelectionByDefault { get; set; }
        public bool LockProjectByDefault { get; set; }
        public SelectionFixture()
        {
            Assert(LockingScope.Active, "Selection constructed without scope.");
            LockSelectionByDefault = true;
            LockProjectByDefault = true;
        }
        public object Document
        {
            get
            {
                Assert(LockingScope.Active && !LockSelectionByDefault && !LockProjectByDefault,
                    "Read-only locking flags were not set before accessing the document.");
                return this;
            }
        }
        public object[] Selection { get { return Data; } }
    }

    public class RequiresScopeItem
    {
        public string Contents
        {
            get
            {
                Assert(LockingScope.Active, "Report built outside scope.");
                return "Captured inside scope";
            }
        }
    }
}

internal static class SelectedObjectsApiContract
{
    internal static void Check(Eplan.EplApi.HEServices.SelectionSet selection,
        Eplan.EplApi.DataModel.UniversalPropertyList properties, Eplan.EplApi.DataModel.PropertyValue value,
        Eplan.EplApi.DataModel.Graphics.PlaceHolder placeholder)
    {
        using (var scope = new Eplan.EplApi.DataModel.LockingStep())
        {
            selection.LockSelectionByDefault = false;
            selection.LockProjectByDefault = false;
            object document = selection.Document;
            Eplan.EplApi.DataModel.StorableObject[] items = selection.Selection;
            Eplan.EplApi.DataModel.PropertyValue[] values = properties.ExistingValues;
            Eplan.EplApi.DataModel.AnyPropertyId id = value.Id;
            string propertyId = id.AsString;
            Eplan.EplApi.DataModel.PropertyDefinition definition = value.Definition;
            bool indexed = definition.IsIndexed;
            string name = definition.Name;
            bool readOnly = definition.IsReadOnly;
            object type = definition.Type;
            int[] indexes = value.Indexes;
            object content = value[1].ToMultiLangString();
            bool empty = value.IsEmpty;
            string record = placeholder.get_NameOfRecord(0);
            int count = placeholder.NumberOfRecords;
            int variables = placeholder.Variables.Count;
            string variableName = placeholder.Variables[0].Name;
            bool changeable = placeholder.Variables[0].IsChangeable;
            object cell = placeholder.Values[variableName, record];
            GC.KeepAlive(new object[] { document, items, values, id, propertyId, indexed, name, readOnly, type, indexes,
                content, empty, count, variables, changeable, cell });
        }
    }
}
