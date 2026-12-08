using System;
using System.Collections.Generic;
using Script = Exchange_Symbol_ConnectionDefinitionPoint;

public static class ConnectionDefinitionPointSelectionTests
{
    public static int Run()
    {
        try
        {
            var groups = new Group[10];
            var expected = new List<object>();
            for (int i = 0; i < groups.Length; i++)
            {
                var point = new Point();
                expected.Add(point);
                groups[i] = new Group { SubPlacements = new object[] { point } };
            }
            var points = new List<object>();
            Collect(points, groups);
            Assert(points.Count == 10, "Points inside the ten selected groups were missed.");
            foreach (object point in expected)
                Assert(points.Contains(point), "A grouped point was not collected.");

            var nested = new Group { SubPlacements = groups };
            var root = new Group();
            root.SubPlacements = new object[] { nested, root, groups[0], null, new OtherObject() };
            points.Clear();
            Collect(points, new object[] { root, expected[0], new OtherObject(), null });
            Assert(points.Count == 10, "Nested groups, cycles, or duplicate selections were handled incorrectly.");
            Collect(points, groups);
            Assert(points.Count == 10, "Points repeated across placement arrays were duplicated.");

            points.Clear();
            Collect(points, new object[] { expected[0], new OtherObject() });
            Assert(points.Count == 1 && points[0] == expected[0], "Direct selection behavior changed.");
            Throws(delegate { Collect(points, new object[] { new Group() }); });
            Throws(delegate { Collect(points, null); });

            CheckExchange("", "[JEUS] CDPNG");
            CheckExchange("BK", "[JEUS] CDPNG");
            CheckExchange(" sd ", "[JEUS] CDPNG (SD)");
            Console.WriteLine("PASS: grouped/nested selections, duplicates, unavailable placements, SPECIAL_en_US exchange to SPECIAL, and empty/normal/SD arrangements.");
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex);
            return 1;
        }
    }

    private static void Collect(List<object> points, Array items)
    {
        Script.AddPoints(points, items, typeof(Point), typeof(Group));
    }

    private static void CheckExchange(string colorNumber, string arrangement)
    {
        var target = new Variant { SymbolLibraryName = "SPECIAL" };
        var point = new ExchangePoint
        {
            SymbolVariant = new Variant { SymbolLibraryName = "SPECIAL_en_US" },
            Properties = new PointProperties { CONNECTION_WIRENUMBER = new Value(colorNumber) },
            PropertyPlacementsSchemas = new Schemas
            {
                Selected = new Schema { Name = arrangement },
                All = new[] { new Schema { Name = "[JEUS] CDPNG" }, new Schema { Name = "[JEUS] CDPNG (SD)" } }
            }
        };
        object location = point.Location;
        var manager = new Manager();
        Script.ChangePoint(point, target, manager);
        Assert(object.ReferenceEquals(point.SymbolVariant, target), "SPECIAL_en_US was incorrectly accepted as equivalent.");
        Assert(point.PropertyPlacementsSchemas.Selected.Name == arrangement, "Wrong arrangement for '" + colorNumber + "'.");
        Assert(object.Equals(point.Location, location), "The point moved during exchange.");
        Assert(point.Properties.CONNECTION_WIRENUMBER.ToString() == colorNumber, "Color / Number was changed.");
        Assert(manager.Transaction.Committed && !manager.Transaction.Aborted && manager.Transaction.Disposed,
            "The exchange was not committed and cleaned up.");
    }

    private static void Assert(bool condition, string message)
    {
        if (!condition) throw new Exception(message);
    }

    private static void Throws(Action action)
    {
        try { action(); }
        catch (InvalidOperationException) { return; }
        throw new Exception("Unavailable placements must be reported.");
    }

    public class Point { }
    public class ExchangePoint
    {
        public Variant SymbolVariant { get; set; }
        public PointProperties Properties { get; set; }
        public Schemas PropertyPlacementsSchemas { get; set; }
        public object Location { get; private set; }
        public ExchangePoint() { Location = new object(); }
    }
    public class Variant
    {
        public bool IsValid { get { return true; } }
        public string SymbolLibraryName { get; set; }
        public int VariantNr { get { return 0; } }
        public Symbol Parent { get { return new Symbol(); } }
    }
    public class Symbol
    {
        public string Name { get { return "CDPNG"; } }
        public SymbolProperties Properties { get { return new SymbolProperties(); } }
    }
    public class SymbolProperties
    {
        public Number SYMB_NR { get { return new Number(); } }
    }
    public class Number { public int ToInt() { return 311; } }
    public class PointProperties { public Value CONNECTION_WIRENUMBER { get; set; } }
    public class Value
    {
        private readonly string text;
        public Value(string value) { text = value; }
        public bool IsEmpty { get { return text.Length == 0; } }
        public override string ToString() { return text; }
    }
    public class Schemas
    {
        public Schema Selected { get; set; }
        public Schema[] All { get; set; }
    }
    public class Schema { public string Name { get; set; } }
    public class Manager
    {
        public readonly Transaction Transaction = new Transaction();
        public bool IsEplanTransactionRunning { get { return false; } }
        public Transaction CreateTransaction() { return Transaction; }
    }
    public class Transaction : IDisposable
    {
        public bool IsImplicitEplanTransactionCommited { get { return false; } }
        public bool Committed { get; private set; }
        public bool Aborted { get; private set; }
        public bool Disposed { get; private set; }
        public void Commit() { Committed = true; }
        public void Abort() { Aborted = true; }
        public void Dispose() { Disposed = true; }
    }
    public class Group { public object[] SubPlacements { get; set; } }
    public class OtherObject
    {
        public object[] SubPlacements
        {
            get { throw new Exception("Non-group objects must not be expanded."); }
        }
    }
}
