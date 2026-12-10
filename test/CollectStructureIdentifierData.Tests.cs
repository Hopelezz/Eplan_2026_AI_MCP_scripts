using System;
using Collect = Collect_Structure_Identifier_Data;

public static class CollectStructureIdentifierDataTests
{
    public static void ApiContract(Eplan.EplApi.DataModel.Project project,
        Eplan.EplApi.DataModel.Location location,
        Eplan.EplApi.DataModel.PropertyValue value,
        Eplan.EplApi.HEServices.SelectionSet selection)
    {
        Eplan.EplApi.DataModel.Project.Hierarchy hierarchy = default(Eplan.EplApi.DataModel.Project.Hierarchy);
        Array locations = project.GetLocationObjects(hierarchy);
        Array values = location.Properties.ExistingValues;
        Array indexes = value.Indexes;
        value.Set(new Eplan.EplApi.Base.MultiLangString());
        project.LockObject();
        location.LockObject();
        object[] members = { locations, values, indexes, project.ProjectName, location.Name,
            location.HierarchyId, location.ObjectIdentifier, location.IsUsed, location.ParentNode,
            value.Id.AsString, value.Definition.Name, value.Definition.Type,
            value.Definition.IsReadOnly, value.Definition.IsIndexed, value.IsEmpty,
            value[1], value.ToMultiLangString(), selection.GetCurrentProject(false),
            new Eplan.EplApi.DataModel.ProjectManager().OpenProjects, project.ProjectFullName,
            project.ProjectLinkFilePath, project.IsReadOnly,
            new Eplan.EplApi.DataModel.ProjectManager().OpenProject(@"C:\Test.elk",
                Eplan.EplApi.DataModel.ProjectManager.OpenMode.Standard, false),
            Eplan.EplApi.DataModel.Project.Hierarchy.Plant,
            Eplan.EplApi.DataModel.Project.Hierarchy.Place, Eplan.EplApi.DataModel.Project.Hierarchy.Location,
            Eplan.EplApi.DataModel.Project.Hierarchy.Document };
        GC.KeepAlive(members);
    }

    public static int Run()
    {
        try
        {
            var project = new ProjectFixture();
            SelectionFixture.Project = project;
            string report = Collect.CaptureProject(typeof(SelectionFixture), typeof(LockingScope));
            Contains(report, "Project: Test Project");
            Contains(report, "=== Hierarchy: Functional ===");
            Contains(report, "Name = BD1");
            Contains(report, "ParentNode.Name = PARENT");
            Contains(report, "LOCATION_DESCRIPTION | name=Description");
            Contains(report, "  Value = <empty>");
            Contains(report, "en_US@Example;de_DE@Beispiel;");
            Contains(report, "[3] (all languages) = en_US@Indexed;");
            Contains(report, "ERROR: InvalidOperationException: Property unavailable");
            Contains(report, "=== Hierarchy: Place ===");
            Contains(report, "Name = HS");
            Contains(report, "ID 1002");
            Contains(report, "read errors: 3");
            Assert(!LockingScope.Active && LockingScope.Disposals == 1, "Scope was not disposed.");
            Assert(!SelectionFixture.LockProject && !SelectionFixture.LockSelection, "Read-only locking flags were not set.");
            Assert(project.First.Properties.LOCATION_DESCRIPTION.IsEmpty, "The diagnostic changed a description.");

            SelectionFixture.Project = null;
            try
            {
                Collect.CaptureProject(typeof(SelectionFixture), typeof(LockingScope));
                throw new Exception("Missing project was accepted.");
            }
            catch (InvalidOperationException ex)
            {
                Contains(ex.Message, "No active project");
            }
            Assert(!LockingScope.Active && LockingScope.Disposals == 2, "Scope leaked on failure.");
            Console.WriteLine("PASS: structure hierarchy reporting, empty and multilingual values, indexed values, errors, and read-only capture.");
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

    public sealed class LockingScope : IDisposable
    {
        public static bool Active;
        public static int Disposals;
        public LockingScope() { Active = true; }
        public void Dispose() { Active = false; Disposals++; }
    }

    public sealed class SelectionFixture
    {
        public static object Project;
        public static bool LockProject = true;
        public static bool LockSelection = true;
        public bool LockProjectByDefault { set { LockProject = value; } }
        public bool LockSelectionByDefault { set { LockSelection = value; } }
        public object GetCurrentProject(bool showDialog)
        {
            Assert(LockingScope.Active && !showDialog, "Project read outside scope or with selection dialog.");
            return Project;
        }
    }

    public sealed class ProjectFixture
    {
        public enum Hierarchy { Functional, Plant, Place }
        public string ProjectName { get { return "Test Project"; } }
        public readonly LocationFixture First = new LocationFixture("BD1");
        public LocationFixture[] GetLocationObjects(Hierarchy hierarchy)
        {
            Assert(LockingScope.Active, "Hierarchy read outside scope.");
            if (hierarchy == Hierarchy.Plant) throw new InvalidOperationException("Hierarchy unavailable");
            if (hierarchy == Hierarchy.Functional) return new[] { First };
            return new[] { new LocationFixture("HS") };
        }
    }

    public class LocationBaseFixture
    {
        public object Properties { get { throw new Exception("Base Properties should not be read."); } }
    }

    public sealed class LocationFixture : LocationBaseFixture
    {
        public string Name { get; private set; }
        public string HierarchyId { get { return "Hierarchy"; } }
        public int ObjectIdentifier { get { return 123; } }
        public bool IsUsed { get { return true; } }
        public ParentFixture ParentNode { get { return new ParentFixture(); } }
        public new PropertyList Properties { get; private set; }
        public LocationFixture(string name) { Name = name; Properties = new PropertyList(); }
    }

    public sealed class ParentFixture { public string Name { get { return "PARENT"; } } }

    public sealed class PropertyList
    {
        public Value LOCATION_DESCRIPTION { get; private set; }
        public Value LOCATION_DESCRIPTION_2 { get { return new Value("en_US@Example;de_DE@Beispiel;"); } }
        public Value LOCATION_INDEXED { get { return new Value("indexed", true); } }
        public Value LOCATION_BROKEN { get { throw new InvalidOperationException("Property unavailable"); } }
        public Value[] ExistingValues { get { return new[] { LOCATION_DESCRIPTION }; } }
        public PropertyList() { LOCATION_DESCRIPTION = new Value(null); }
    }

    public sealed class Definition
    {
        private readonly bool indexed;
        public Definition(bool isIndexed) { indexed = isIndexed; }
        public string Name { get { return "Description"; } }
        public string Type { get { return "MultiLangString"; } }
        public bool IsReadOnly { get { return false; } }
        public bool IsIndexed { get { return indexed; } }
    }

    public sealed class Identifier { public string AsString { get { return "1002"; } } }

    public sealed class Value
    {
        private readonly string value;
        private readonly bool indexed;
        public Value(string text) : this(text, false) { }
        public Value(string text, bool isIndexed) { value = text; indexed = isIndexed; }
        public Definition Definition { get { return new Definition(indexed); } }
        public Identifier Id { get { return new Identifier(); } }
        public bool IsEmpty { get { return value == null; } }
        public int[] Indexes { get { return new[] { 3 }; } }
        public Value this[int index] { get { return new Value("en_US@Indexed;"); } }
        public string ToMultiLangString() { return value; }
        public override string ToString() { return value ?? string.Empty; }
    }
}
