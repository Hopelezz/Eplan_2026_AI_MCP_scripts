using System;
using System.Collections.Generic;
using Checker = CheckWireNumbers_Extension;

public static class CheckWireNumbersTests
{
    private static int passed;

    [STAThread]
    public static int Run()
    {
        try
        {
            Test("valid designation and allowed continuation", delegate
            {
                var wires = Analyze(Wire("1234", "A:1", "B:1"), Wire("1234", "A:1", "B:1"));
                Assert(wires[0].Problem == "" && wires[1].Problem == "", "Identical endpoint pairs must be allowed.");
            });
            Test("reversed endpoints", delegate
            {
                var wires = Analyze(Wire("1234", "A:1", "B:1"), Wire("1234", "B:1", "A:1"));
                Assert(wires[0].Problem == "" && wires[1].Problem == "", "Direction must not affect matching.");
            });
            Test("blank and default designation", delegate
            {
                foreach (string value in new[] { "", "0000" })
                {
                    var wires = Analyze(Wire(value, "A:1", "B:1"));
                    Has(wires[0], "Not set");
                }
            });
            Test("exact four ASCII digits", delegate
            {
                foreach (string value in new[] { "123", "12345", "12A4", " 1234", "1234 ", "\u0661\u0662\u0663\u0664" })
                    Has(Analyze(Wire(value, "A:1", "B:1"))[0], "Invalid format");
                foreach (string value in new[] { "0001", "9999" })
                    Assert(Analyze(Wire(value, "A:1", "B:1"))[0].Problem == "", "Valid range boundary rejected.");
            });
            Test("duplicate number across different pins", delegate
            {
                var wires = Analyze(Wire("1234", "A:1", "B:1"), Wire("1234", "A:2", "B:1"));
                foreach (var wire in wires) Has(wire, "Duplicate number");
            });
            Test("duplicate and conflicting numbers can coexist", delegate
            {
                var wires = Analyze(Wire("1234", "A:1", "B:1"), Wire("5678", "B:1", "A:1"),
                    Wire("1234", "C:1", "D:1"));
                Has(wires[0], "Duplicate number");
                Has(wires[0], "Different numbers");
                Has(wires[1], "Different numbers");
                Has(wires[2], "Duplicate number");
            });
            Test("placeholder and blank conflict with a set number", delegate
            {
                foreach (string value in new[] { "", "0000" })
                {
                    var wires = Analyze(Wire(value, "A:1", "B:1"), Wire("1234", "A:1", "B:1"));
                    foreach (var wire in wires) Has(wire, "Different numbers");
                    Assert(!wires[0].Problem.Contains("Duplicate number"), "Unassigned values are not real duplicates.");
                }
            });
            Test("unresolved endpoints are not grouped", delegate
            {
                var wires = Analyze(Wire("1234", "", "B:1"), Wire("1234", "", "C:1"), Wire("1234", "A:1", "D:1"));
                Has(wires[0], "Unresolved endpoints");
                Has(wires[1], "Unresolved endpoints");
                Assert(wires[2].Problem == "", "An unknown endpoint must not create a false duplicate.");
            });
            Test("pair keys do not collide on delimiters", delegate
            {
                var first = Wire("1234", "A", "B:C");
                var second = Wire("1234", "A:B", "C");
                Assert(Checker.PairKey(first) != Checker.PairKey(second), "Endpoint separators must not collide.");
            });
            Test("multi-line only", delegate
            {
                var singleLine = Connection("single", "0000", "A", "1", "B", "1");
                singleLine.RepresentationType = "CircuitSingleLine";
                var wires = Checker.ReadConnections(new[] { singleLine, Connection("multi", "1234", "A", "1", "B", "1") });
                Assert(wires.Count == 1 && wires[0].Problem == "", "Non-multi-line connections must be excluded.");
            });
            Test("full device tags distinguish structure identifiers", delegate
            {
                var wires = Checker.ReadConnections(new[] {
                    Connection("one", "1234", "=F1+L1-A1", "1", "=F1+L1-B1", "1"),
                    Connection("two", "1234", "=F2+L1-A1", "1", "=F2+L1-B1", "1") });
                foreach (var wire in wires) Has(wire, "Duplicate number");
            });
            Test("interruption children use logical parent endpoints", delegate
            {
                var first = Connection("first", "1234", "A", "1", "INT1", "1");
                var second = Connection("second", "1234", "INT2", "1", "B", "1");
                first.Page.Name = "/1";
                second.Page.Name = "/2";
                var root = Connection("root", "1234", "A", "1", "B", "1");
                root.SubConnections = new[] { first, second };
                var wires = Checker.ReadConnections(new[] { second, root, first, root });
                Assert(wires.Count == 2, "Sub-connections must only be read once.");
                foreach (var wire in wires)
                    Assert(wire.Problem == "" && wire.Source == "A:1" && wire.Target == "B:1", "Logical endpoints were lost.");
                Assert(wires[0].Page != wires[1].Page, "Each segment must retain its own page.");
                Assert(wires[0].Placement == first && wires[1].Placement == second, "Navigation must retain segment placements.");
            });
            Test("different numbers across interruption points", delegate
            {
                var root = Connection("root", "1234", "A", "1", "B", "1");
                root.SubConnections = new[] {
                    Connection("first", "1234", "A", "1", "INT1", "1"),
                    Connection("second", "5678", "INT2", "1", "B", "1") };
                var wires = Checker.ReadConnections(new[] { root });
                foreach (var wire in wires) Has(wire, "Different numbers");
            });
            Test("nested interruption chains", delegate
            {
                var leaf = Connection("leaf", "1234", "INT2", "1", "B", "1");
                var middle = Connection("middle", "1234", "INT1", "1", "B", "1");
                middle.SubConnections = new[] { leaf };
                var root = Connection("root", "1234", "A", "1", "B", "1");
                root.SubConnections = new[] { middle };
                var wires = Checker.ReadConnections(new[] { leaf, middle, root });
                Assert(wires.Count == 1 && wires[0].Source == "A:1" && wires[0].Problem == "", "Nested chain was not resolved.");
            });
            Test("explicit marker default is not masked by effective number", delegate
            {
                var connection = Connection("connection", "1234", "A", "1", "B", "1");
                var marker = new FakeMarker { ObjectIdentifier = "marker", Properties = new FakeProperties { CONNECTION_DESIGNATION = "0000" } };
                connection.ConnectionDefPoints = new[] { marker, marker };
                var wires = Checker.ReadConnections(new[] { connection });
                Assert(wires.Count == 2, "Repeated marker references must be deduplicated.");
                Has(wires[0], "Not set");
                foreach (var wire in wires) Has(wire, "Different numbers");
                Assert(wires[0].Placement == marker && wires[0].Kind == "Wire marker", "Marker must be the navigation target.");
            });
            Test("blank marker override does not invalidate numbered connection", delegate
            {
                var connection = Connection("connection", "1234", "A", "1", "B", "1");
                connection.ConnectionDefPoints = new[] { new FakeMarker { ObjectIdentifier = "marker" } };
                var wires = Checker.ReadConnections(new[] { connection });
                Assert(wires.Count == 1 && wires[0].Problem == "", "Empty local override should use the effective number.");
            });
            Test("same marker on parent and child appears once", delegate
            {
                var marker = new FakeMarker { ObjectIdentifier = "marker", Properties = new FakeProperties { CONNECTION_DESIGNATION = "1234" } };
                var child = Connection("child", "1234", "INT1", "1", "B", "1");
                var root = Connection("root", "1234", "A", "1", "B", "1");
                root.SubConnections = new[] { child };
                root.ConnectionDefPoints = child.ConnectionDefPoints = new[] { marker };
                var wires = Checker.ReadConnections(new[] { root, child });
                Assert(wires.Count == 2, "Parent and child marker references must be deduplicated.");
                foreach (var wire in wires) Assert(wire.Problem == "", "A marker is not a distinct endpoint pair.");
            });
            Test("unplaced results are explicit", delegate
            {
                var connection = Connection("connection", "1234", "A", "1", "B", "1");
                connection.Page = null;
                var wires = Checker.ReadConnections(new[] { connection });
                Has(wires[0], "Unplaced");
                Assert(wires[0].Page == "(unplaced)", "Unplaced result must be visible.");
            });
            Test("missing pin is explicit", delegate
            {
                var connection = Connection("connection", "1234", "A", "1", "B", "1");
                connection.StartPin = null;
                Has(Checker.ReadConnections(new[] { connection })[0], "Unresolved endpoints");
            });
            Test("read errors are not silently skipped", delegate
            {
                var connection = Connection("connection", "1234", "A", "1", "B", "1");
                connection.Properties = null;
                Throws(delegate { Checker.ReadConnections(new[] { connection }); }, "Cannot read");
            });
            Test("cyclic graph fails explicitly", delegate
            {
                var root = Connection("root", "1234", "A", "1", "B", "1");
                root.SubConnections = new[] { root };
                Throws(delegate { Checker.ReadConnections(new[] { root }); }, "Cycle");
            });
            Test("ambiguous logical ownership is flagged, not fatal", delegate
            {
                var shared = Connection("shared", "1234", "INT1", "1", "INT2", "1");
                var one = Connection("one", "1234", "A", "1", "B", "1");
                var two = Connection("two", "1234", "C", "1", "D", "1");
                one.SubConnections = two.SubConnections = new[] { shared };
                var wires = Checker.ReadConnections(new[] { one, two });
                bool flagged = false;
                foreach (var wire in wires) flagged |= wire.Problem.Contains("Ambiguous ownership");
                Assert(flagged, "Shared sub-connection must be flagged.");
            });
            Test("empty project", delegate
            {
                Assert(Checker.ReadConnections(new FakeConnection[0]).Count == 0, "Empty input must remain empty.");
            });
            Console.WriteLine("Passed " + passed + " wire checker tests.");
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
    }

    private static Checker.Wire Wire(string number, string source, string target)
    {
        return new Checker.Wire { Number = number, SourceKey = source, TargetKey = target };
    }

    private static List<Checker.Wire> Analyze(params Checker.Wire[] values)
    {
        var wires = new List<Checker.Wire>(values);
        Checker.Analyze(wires);
        return wires;
    }

    private static FakeConnection Connection(string id, string number, string source, string sourcePin, string target, string targetPin)
    {
        return new FakeConnection
        {
            ObjectIdentifier = id, Properties = new FakeProperties { CONNECTION_DESIGNATION = number },
            StartPin = new FakePin { Name = sourcePin, ParentFunction = new FakeFunction { Name = source } },
            EndPin = new FakePin { Name = targetPin, ParentFunction = new FakeFunction { Name = target } }
        };
    }

    private static void Test(string name, Action action)
    {
        action();
        passed++;
        Console.WriteLine("PASS " + name);
    }

    private static void Assert(bool condition, string message)
    {
        if (!condition) throw new Exception(message);
    }

    private static void Has(Checker.Wire wire, string problem)
    {
        Assert(wire.Problem.Contains(problem), "Expected " + problem + "; found: " + wire.Problem);
    }

    private static void Throws(Action action, string message)
    {
        try { action(); }
        catch (InvalidOperationException ex) { Assert(ex.Message.Contains(message), ex.Message); return; }
        throw new Exception("Expected an explicit failure containing: " + message);
    }

    public class FakePage
    {
        public FakePage() { Name = "/1"; }
        public string Name { get; set; }
    }
    public class FakeProperties
    {
        public FakeProperties() { CONNECTION_DESIGNATION = ""; }
        public string CONNECTION_DESIGNATION { get; set; }
    }
    public class FakeFunction { public string Name { get; set; } }
    public class FakePin
    {
        public string Name { get; set; }
        public FakeFunction ParentFunction { get; set; }
    }
    public class FakeMarker
    {
        public FakeMarker() { Properties = new FakeProperties(); Page = new FakePage(); }
        public string ObjectIdentifier { get; set; }
        public FakeProperties Properties { get; set; }
        public FakePage Page { get; set; }
    }
    public class FakeConnection : FakeMarker
    {
        public FakeConnection()
        {
            RepresentationType = "Circuit";
            SubConnections = new FakeConnection[0];
            ConnectionDefPoints = new FakeMarker[0];
        }
        public string RepresentationType { get; set; }
        public FakePin StartPin { get; set; }
        public FakePin EndPin { get; set; }
        public FakeConnection[] SubConnections { get; set; }
        public FakeMarker[] ConnectionDefPoints { get; set; }
    }
}
