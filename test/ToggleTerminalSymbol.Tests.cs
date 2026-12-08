using System;
using System.Collections.Generic;
using Toggle = Exchange_Symbol_Terminal_Extension;

public static class ToggleTerminalSymbolTests
{
    private static int passed;

    public static int Run()
    {
        try
        {
            Test("mixed selection toggles each placed terminal once", delegate
            {
                var x = new Terminal("X");
                var x4 = new Terminal("X4_2");
                var other = new Terminal("OTHER");
                var isolating = new Terminal("OTHER") { FunctionCategory = "IsolatingTerminal" };
                var plc = new Terminal("X") { FunctionCategory = "PLCTerminal" };
                var unplaced = new Terminal("X") { Page = null };
                var f = new Fixture(x, x4, other, isolating, plc, unplaced);
                f.Convert(new object[] { null, new object(), x, x4, other, x, isolating, plc, unplaced });
                Assert(f.Changed.Count == 4 && f.Errors.Count == 0, "Incorrect filtering/deduplication.");
                AssertVariant(x, "X4_2", 0);
                AssertVariant(x4, "X", 0);
                AssertVariant(other, "X", 0);
                AssertVariant(isolating, "X", 0);
                AssertVariant(plc, "X", 3);
                AssertVariant(unplaced, "X", 3);
                AssertArrangement(x, "[JEUS] X4_2");
                AssertArrangement(x4, "[JEUS] X");
                AssertArrangement(other, "[JEUS] X");
                AssertArrangement(plc, "Original");
                Assert(f.Manager.Commits == 4 && !x.UsedSymbolLogic, "Logical definition must be retained.");
            });
            Test("one failed conversion does not discard successful terminals", delegate
            {
                var first = new Terminal("X");
                var readOnly = new Terminal("X") { IsReadOnly = true };
                var missing = new Terminal("X4_2");
                var last = new Terminal("X");
                var f = new Fixture(first, readOnly, missing, last);
                f.Resolve = delegate(string symbol, int variant)
                {
                    if (symbol == "X") throw new InvalidOperationException("Missing project symbol X");
                    return Variant(symbol, variant);
                };
                f.Convert(f.Terminals);
                Assert(f.Changed.Count == 2 && f.Errors.Count == 2, "Partial success was not retained.");
                AssertVariant(first, "X4_2", 0);
                AssertVariant(readOnly, "X", 3);
                AssertVariant(missing, "X4_2", 3);
                AssertVariant(last, "X4_2", 0);
            });
            Test("post-write failures roll back only the failed terminal", delegate
            {
                var bad = new Terminal("X") { FailAfterWrite = true };
                var good = new Terminal("OTHER");
                var f = new Fixture(bad, good);
                f.Convert(f.Terminals);
                Assert(f.Changed.Count == 1 && f.Errors.Count == 1, "Failed terminal counted as converted.");
                AssertVariant(bad, "X", 3);
                AssertVariant(good, "X", 0);
                Assert(f.Manager.Aborts == 1 && f.Manager.Commits == 1, "Incorrect rollback scope.");
            });
            Test("unexpected identity change is detected and rolled back", delegate
            {
                var terminal = new Terminal("X") { ChangeName = true };
                string original = terminal.Name;
                var f = new Fixture(terminal);
                f.Convert(f.Terminals);
                Assert(f.Changed.Count == 0 && f.Errors.Count == 1 && terminal.Name == original,
                    "Identity change was accepted.");
                AssertVariant(terminal, "X", 3);
            });
            Test("symbol readback mismatch is rolled back", delegate
            {
                var terminal = new Terminal("X") { IgnoreWrite = true };
                var f = new Fixture(terminal);
                f.Convert(f.Terminals);
                Assert(f.Changed.Count == 0 && f.Manager.Aborts == 1 && f.Errors.Count == 1,
                    "A failed symbol change must not look successful.");
            });
            Test("flip changes only successful conversions to G without retoggling", delegate
            {
                var x = new Terminal("X");
                var x4 = new Terminal("X4_2");
                var readOnly = new Terminal("X") { IsReadOnly = true };
                var f = new Fixture(x, x4, readOnly);
                f.Convert(f.Terminals);
                f.Flip();
                AssertVariant(x, "X4_2", 6);
                AssertVariant(x4, "X", 6);
                AssertVariant(readOnly, "X", 3);
                AssertArrangement(x, "[JEUS] X4_2");
                AssertArrangement(x4, "[JEUS] X");
                Assert(f.Manager.Commits == 4 && f.Errors.Count == 1, "Flip touched failed conversions.");
            });
            Test("missing target arrangement rolls back conversion and continues", delegate
            {
                var missing = new Terminal("X") { MissingArrangement = true };
                var good = new Terminal("X4_2");
                var f = new Fixture(missing, good);
                f.Convert(f.Terminals);
                AssertVariant(missing, "X", 3);
                AssertArrangement(missing, "Original");
                AssertVariant(good, "X", 0);
                AssertArrangement(good, "[JEUS] X");
                Assert(f.Changed.Count == 1 && f.Errors.Count == 1 && f.Manager.Aborts == 1,
                    "Missing arrangement must roll back only the failed conversion.");
                Assert(f.Errors[0].Contains("[JEUS] X4_2"), "Error must identify the missing arrangement.");
            });
            Test("missing G arrangement retains converted A and its arrangement", delegate
            {
                var terminal = new Terminal("X");
                var f = new Fixture(terminal);
                f.Convert(f.Terminals);
                terminal.MissingArrangement = true;
                f.Flip();
                AssertVariant(terminal, "X4_2", 0);
                AssertArrangement(terminal, "[JEUS] X4_2");
                Assert(f.Errors.Count == 1 && f.Manager.Aborts == 1 && f.Manager.Commits == 1,
                    "Failed flip must restore the converted symbol and arrangement.");
            });
            Test("arrangement readback mismatch rolls back symbol and arrangement", delegate
            {
                var terminal = new Terminal("X4_2") { IgnoreArrangementWrite = true };
                var f = new Fixture(terminal);
                f.Convert(f.Terminals);
                AssertVariant(terminal, "X4_2", 3);
                AssertArrangement(terminal, "Original");
                Assert(f.Errors.Count == 1 && f.Changed.Count == 0 && f.Manager.Aborts == 1,
                    "A failed arrangement write must not count as a successful conversion.");
            });
            Test("changed or deleted terminals are not flipped after preview", delegate
            {
                var changed = new Terminal("X");
                var deleted = new Terminal("X");
                var good = new Terminal("X4_2");
                var f = new Fixture(changed, deleted, good);
                f.Convert(f.Terminals);
                changed.SymbolVariant = Variant("OTHER", 0);
                deleted.IsValid = false;
                f.Flip();
                AssertVariant(changed, "OTHER", 0);
                AssertVariant(deleted, "X4_2", 0);
                AssertVariant(good, "X", 6);
                Assert(f.Errors.Count == 2, "Stale terminal state must be reported.");
            });
            Test("unavailable G leaves converted A intact", delegate
            {
                var terminal = new Terminal("X");
                var f = new Fixture(terminal);
                f.Convert(f.Terminals);
                f.Resolve = delegate(string symbol, int variant) { throw new InvalidOperationException("Variant G unavailable"); };
                f.Flip();
                AssertVariant(terminal, "X4_2", 0);
                Assert(f.Errors.Count == 1 && f.Manager.Commits == 1, "Missing G undid conversion or failed silently.");
            });
            Test("project mismatch and empty terminal selection are reported", delegate
            {
                var terminal = new Terminal("X") { Project = new object() };
                var f = new Fixture(terminal);
                f.Convert(f.Terminals);
                Assert(f.Errors.Count == 1 && f.Manager.Commits == 0, "Wrong-project terminal changed.");
                var empty = new Fixture();
                empty.Convert(new object[] { new object() });
                Assert(empty.Errors.Count == 1 && empty.Changed.Count == 0, "No-terminals error missing.");
            });
            Test("active EPLAN transaction stops before any write", delegate
            {
                var terminal = new Terminal("X");
                var f = new Fixture(terminal);
                f.Manager.IsEplanTransactionRunning = true;
                ExpectStopped(delegate { f.Convert(f.Terminals); });
                AssertVariant(terminal, "X", 3);
                Assert(f.Manager.Commits == 0, "Changed terminal inside an internal EPLAN transaction.");
            });
            Test("rollback failure stops the batch", delegate
            {
                var bad = new Terminal("X") { FailAfterWrite = true };
                var untouched = new Terminal("X");
                var f = new Fixture(bad, untouched);
                f.Manager.FailAbort = true;
                ExpectStopped(delegate { f.Convert(f.Terminals); });
                AssertVariant(untouched, "X", 3);
                Assert(f.Changed.Count == 0, "Unsafe batch continued.");
            });
            Console.WriteLine("Passed " + passed + " terminal-symbol tests.");
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex);
            return 1;
        }
    }

    private static readonly object Project = new object();
    private static int nextId;

    private static SymbolVariant Variant(string name, int variant)
    {
        return new SymbolVariant { Parent = new Symbol { Name = name }, VariantNr = variant };
    }

    private static void AssertVariant(Terminal terminal, string symbol, int variant)
    {
        Assert(terminal.SymbolVariant.Parent.Name == symbol && terminal.SymbolVariant.VariantNr == variant,
            "Unexpected symbol/variant for " + terminal.ObjectIdentifier);
    }

    private static void AssertArrangement(Terminal terminal, string name)
    {
        Assert(terminal.PropertyPlacementsSchemas.Selected.Name == name,
            "Unexpected property arrangement for " + terminal.ObjectIdentifier);
    }

    private static void ExpectStopped(Action action)
    {
        try { action(); }
        catch (Exception ex)
        {
            Assert(ex.GetType().Name == "UnsafeTransactionException", "Unexpected exception: " + ex);
            return;
        }
        throw new Exception("Unsafe transaction did not stop processing.");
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

    private sealed class Fixture
    {
        internal readonly Terminal[] Terminals;
        internal readonly Manager Manager;
        internal readonly List<Toggle.ConvertedTerminal> Changed = new List<Toggle.ConvertedTerminal>();
        internal readonly List<string> Errors = new List<string>();
        internal Func<string, int, object> Resolve = delegate(string symbol, int variant) { return Variant(symbol, variant); };

        internal Fixture(params Terminal[] terminals)
        {
            Terminals = terminals;
            Manager = new Manager(terminals);
        }

        internal void Convert(Array items)
        {
            Toggle.ConvertTerminals(items, typeof(Terminal), Project, Manager, Resolve, Changed, Errors);
        }

        internal void Flip()
        {
            Toggle.FlipTerminals(Changed, Project, Manager, Resolve, Errors);
        }
    }

    public sealed class Terminal
    {
        public bool IsValid { get; set; }
        public bool IsReadOnly { get; set; }
        public object Project { get; set; }
        public Page Page { get; set; }
        public string Name { get; set; }
        public int ObjectIdentifier { get; private set; }
        public int Location { get; set; }
        public Definition FunctionDefinition { get; private set; }
        public string FunctionCategory { get; set; }
        public SymbolVariant SymbolVariant { get; set; }
        public Schemas PropertyPlacementsSchemas { get; set; }
        internal bool FailAfterWrite;
        internal bool ChangeName;
        internal bool IgnoreWrite;
        internal bool UsedSymbolLogic;
        internal bool MissingArrangement;
        internal bool IgnoreArrangementWrite;

        internal Terminal(string symbol)
        {
            IsValid = true;
            Project = ToggleTerminalSymbolTests.Project;
            Page = new Page();
            Name = "-X1:1";
            ObjectIdentifier = ++nextId;
            FunctionDefinition = new Definition();
            FunctionCategory = "Terminal";
            SymbolVariant = Variant(symbol, 3);
            PropertyPlacementsSchemas = new Schemas
            {
                All = new Arrangement[0],
                Selected = new Arrangement { Name = "Original" }
            };
        }

        public void SetSymbolVariant(SymbolVariant target, bool useLogicalDefinitionFromSymbol)
        {
            UsedSymbolLogic = useLogicalDefinitionFromSymbol;
            if (!IgnoreWrite) SymbolVariant = target;
            PropertyPlacementsSchemas = new Schemas
            {
                All = MissingArrangement ? new Arrangement[0] : new[] {
                    new Arrangement { Name = target.Parent.Name == "X4_2" ? "[JEUS] X4_2" : "[JEUS] X" } },
                Selected = new Arrangement { Name = "Default" },
                IgnoreWrite = IgnoreArrangementWrite
            };
            if (ChangeName) Name = "Unexpected name";
            if (FailAfterWrite) throw new InvalidOperationException("Simulated write failure");
        }
    }

    public sealed class Arrangement { public string Name { get; set; } }
    public sealed class Schemas
    {
        private Arrangement selected;
        internal bool IgnoreWrite;
        public Arrangement[] All { get; set; }
        public Arrangement Selected
        {
            get { return selected; }
            set { if (!IgnoreWrite) selected = value; }
        }
    }

    public sealed class Page { public string Name { get { return "=F1+L1/1"; } } }
    public sealed class Definition { public int Id { get { return 1; } } }
    public sealed class Symbol { public string Name { get; set; } }
    public sealed class SymbolVariant
    {
        public bool IsValid { get { return true; } }
        public string SymbolLibraryName { get { return "IEC_symbol"; } }
        public Symbol Parent { get; set; }
        public int VariantNr { get; set; }
    }

    public sealed class Manager
    {
        private readonly Terminal[] terminals;
        internal int Commits;
        internal int Aborts;
        internal bool FailAbort;
        public bool IsEplanTransactionRunning { get; set; }
        internal Manager(Terminal[] items) { terminals = items; }
        public Transaction CreateTransaction() { return new Transaction(this, terminals); }
    }

    public sealed class Transaction : IDisposable
    {
        private readonly Manager manager;
        private readonly Terminal[] terminals;
        private readonly SymbolVariant[] variants;
        private readonly string[] names;
        private readonly Schemas[] schemas;
        public bool IsImplicitEplanTransactionCommited { get { return false; } }

        internal Transaction(Manager owner, Terminal[] items)
        {
            manager = owner;
            terminals = items;
            variants = new SymbolVariant[items.Length];
            names = new string[items.Length];
            schemas = new Schemas[items.Length];
            for (int i = 0; i < items.Length; i++)
            {
                variants[i] = items[i].SymbolVariant;
                names[i] = items[i].Name;
                schemas[i] = items[i].PropertyPlacementsSchemas;
            }
        }

        public void Commit() { manager.Commits++; }
        public void Abort()
        {
            if (manager.FailAbort) throw new InvalidOperationException("Simulated rollback failure");
            manager.Aborts++;
            for (int i = 0; i < terminals.Length; i++)
            {
                terminals[i].SymbolVariant = variants[i];
                terminals[i].Name = names[i];
                terminals[i].PropertyPlacementsSchemas = schemas[i];
            }
        }
        public void Dispose() { }
    }
}
