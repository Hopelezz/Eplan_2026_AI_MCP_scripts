using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using Typical = Structure_Descriptions;

namespace Eplan.EplApi.Scripting
{
    public sealed class Start : Attribute { }
}

namespace Eplan.EplApi.Base
{
    public static class ISOCode
    {
        public enum Language { L_en_US }
    }

    public sealed class MultiLangString
    {
        private string value;
        public void AddString(ISOCode.Language language, string text) { value = text; }
        public string GetString(ISOCode.Language language) { return value; }
    }
}

public static class StructureDescriptionsTypicalTests
{
    public static int Run(string workbookPath)
    {
        try
        {
            var rules = new List<Typical.Rule> {
                new Typical.Rule("BD{n}", "Bag Distribution {n}"),
                new Typical.Rule("FIXED", "Fixed")
            };
            Equal("Bag Distribution 12", Typical.ResolveDescription(rules, "bd12"));
            Equal("Fixed", Typical.ResolveDescription(rules, "fixed"));
            Equal(null, Typical.ResolveDescription(rules, "BDx"));
            Equal(null, Typical.ResolveDescription(rules, "BD"));
            var actualRules = Typical.LoadRules(workbookPath);
            Equal("Bag Distribution 12", Typical.ResolveDescription(actualRules["MountingLocation"], "BD12"));
            Equal("Primary", Typical.ResolveDescription(actualRules["HighLevel"], "P"));
            CheckWorkbookFixtures();

            var blank = new Location("BD12", null);
            var existing = new Location("BD3", "de_DE existing");
            var unmatched = new Location("OTHER", null);
            var project = new Project("Example", @"C:\Projects\Example.elk",
                new[] { blank, existing, unmatched });
            Typical.Apply(project, Project.Hierarchy.Location, rules);
            Equal("Bag Distribution 12", blank.Properties.Value);
            Equal("de_DE existing", existing.Properties.Value);
            Equal(null, unmatched.Properties.Value);
            Typical.Apply(project, Project.Hierarchy.Location, rules);
            Equal(1, blank.Properties.Writes);
            Equal(0, existing.Properties.Writes);
            var changedDuringLock = new Location("BD2", null);
            changedDuringLock.ValueOnLock = "Set by another user";
            Typical.Apply(new Project("Test", @"C:\Test.elk", new[] { changedDuringLock }), Project.Hierarchy.Location, rules);
            Equal("Set by another user", changedDuringLock.Properties.Value);
            Equal(0, changedDuringLock.Properties.Writes);
            var manager = new ProjectManager(new[] { project });
            Equal(project, Typical.FindProject(manager, "Example"));
            Equal(project, Typical.FindProject(manager, @"C:\Projects\Example.elk"));
            manager.ResolvedProject = project;
            Equal(project, Typical.FindProject(manager, @"Y:\Projects\Example.elk"));
            Equal(@"Y:\Projects\Example.elk", manager.LastRequestedPath);
            manager.ResolvedProject = null;
            manager.OpenedProject = project;
            Equal(project, Typical.FindProject(manager, @"Y:\Projects\Target.elk"));
            Equal(@"Y:\Projects\Target.elk", manager.LastOpenedPath);
            Equal(ProjectManager.OpenMode.Standard, manager.LastOpenMode);
            Equal(false, manager.UpgradeRequested);
            manager.OpenedProject = null;
            try
            {
                Typical.FindProject(manager, @"Y:\Projects\Different.elk");
                throw new Exception("Unmatched path was accepted.");
            }
            catch (InvalidOperationException ex)
            {
                if (!ex.Message.Contains("Open projects (1)") || !ex.Message.Contains(@"C:\Projects\Example.elk"))
                    throw new Exception("Missing project lookup diagnostics: " + ex.Message);
            }
            Throws<InvalidOperationException>(delegate { Typical.FindProject(new ProjectManager(new[] { project, project }), "Example"); });
            Throws<InvalidOperationException>(delegate { Typical.FindProject(new ProjectManager(new Project[0]), @"Y:\Projects\Missing.elk"); });
            Typical.EnsureWritable(project, "Example");
            project.IsReadOnly = true;
            Throws<InvalidOperationException>(delegate { Typical.EnsureWritable(project, "Example"); });
            project.IsReadOnly = false;
            manager.Error = true;
            try
            {
                Typical.FindProject(manager, @"Y:\Projects\Missing.elk");
                throw new Exception("Lookup error was not propagated.");
            }
            catch (InvalidOperationException ex)
            {
                if (ex.InnerException == null || !ex.Message.Contains("lookup failed") || !ex.Message.Contains("Open projects (1)"))
                    throw new Exception("Missing lookup error details: " + ex.Message);
            }
            manager.Error = false;
            manager.OpenError = true;
            try
            {
                Typical.FindProject(manager, @"Y:\Projects\Missing.elk");
                throw new Exception("Open error was not propagated.");
            }
            catch (InvalidOperationException ex)
            {
                if (ex.InnerException == null || !ex.Message.Contains("open failed"))
                    throw new Exception("Missing open error details: " + ex.Message);
            }
            var failing = new Location("FIXED", null);
            failing.Properties.IgnoreWrites = true;
            Throws<InvalidOperationException>(delegate {
                Typical.Apply(new Project("Test", @"C:\Test.elk", new[] { failing }), Project.Hierarchy.Location, rules);
            });
            Console.WriteLine("PASS: matching, blank-only updates, readback, and project selection.");
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
    }

    private static void Equal(object expected, object actual)
    {
        if (!object.Equals(expected, actual))
            throw new Exception("Expected " + expected + ", got " + actual);
    }

    private static void Throws<T>(Action action) where T : Exception
    {
        try { action(); }
        catch (T) { return; }
        throw new Exception("Expected " + typeof(T).Name);
    }

    private static void CheckWorkbookFixtures()
    {
        string path = Path.Combine(Path.GetTempPath(), "structure-rules-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            WriteWorkbook(path, "<c r=\"B2\" t=\"str\"><f>formula</f><v>Preferred {n}</v></c>");
            var rules = Typical.LoadRules(path);
            Equal("Preferred 12", Typical.ResolveDescription(rules["HighLevel"], "BD12"));
            WriteWorkbook(path, "");
            rules = Typical.LoadRules(path);
            Equal("Fallback 12", Typical.ResolveDescription(rules["HighLevel"], "BD12"));
            WriteWorkbook(path, "<c r=\"B2\" t=\"e\"><v>#NAME?</v></c>");
            Throws<InvalidDataException>(delegate { Typical.LoadRules(path); });
            WriteWorkbook(path, "<c r=\"B2\"><f>formula</f></c>");
            Throws<InvalidDataException>(delegate { Typical.LoadRules(path); });
        }
        finally { if (File.Exists(path)) File.Delete(path); }
    }

    private static void WriteWorkbook(string path, string preferredCell)
    {
        const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        string[] names = { "HighLevel", "InstallationLocation", "MountingLocation", "DocType" };
        using (var file = new FileStream(path, FileMode.Create, FileAccess.ReadWrite))
        using (var zip = new ZipArchive(file, ZipArchiveMode.Create))
        {
            var workbook = new System.Text.StringBuilder("<workbook xmlns=\"" + main + "\" xmlns:r=\"" + relation + "\"><sheets>");
            var rels = new System.Text.StringBuilder("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            for (int i = 0; i < names.Length; i++)
            {
                string id = "rId" + (i + 1);
                workbook.Append("<sheet name=\"" + names[i] + "\" r:id=\"" + id + "\"/>");
                rels.Append("<Relationship Id=\"" + id + "\" Target=\"worksheets/s" + (i + 1) + ".xml\"/>");
                string sheet = "<worksheet xmlns=\"" + main + "\"><sheetData>" +
                    "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>Pattern</t></is></c>" +
                    "<c r=\"B1\" t=\"s\"><v>0</v></c><c r=\"D1\" t=\"inlineStr\"><is><t>de_DE</t></is></c></row>" +
                    "<row r=\"2\"><c r=\"A2\" t=\"s\"><v>1</v></c>" + preferredCell +
                    "<c r=\"D2\" t=\"inlineStr\"><is><t>Fallback {n}</t></is></c></row></sheetData></worksheet>";
                WriteEntry(zip, "xl/worksheets/s" + (i + 1) + ".xml", sheet);
            }
            workbook.Append("</sheets></workbook>");
            rels.Append("</Relationships>");
            WriteEntry(zip, "xl/workbook.xml", workbook.ToString());
            WriteEntry(zip, "xl/_rels/workbook.xml.rels", rels.ToString());
            WriteEntry(zip, "xl/sharedStrings.xml", "<sst xmlns=\"" + main + "\"><si><t>en_US</t></si><si><r><t>BD</t></r><r><t>{n}</t></r></si></sst>");
        }
    }

    private static void WriteEntry(ZipArchive zip, string name, string content)
    {
        using (var writer = new StreamWriter(zip.CreateEntry(name).Open())) writer.Write(content);
    }

    public sealed class Project
    {
        public enum Hierarchy { Location }
        private readonly Location[] locations;
        public string ProjectName { get; private set; }
        public string ProjectLinkFilePath { get; private set; }
        public bool IsReadOnly { get; set; }
        public string ProjectFullName { get { return System.IO.Path.ChangeExtension(ProjectLinkFilePath, null); } }
        public Project(string name, string path, Location[] values)
        {
            ProjectName = name; ProjectLinkFilePath = path; locations = values;
        }
        public Location[] GetLocationObjects(Hierarchy hierarchy) { return locations; }
    }

    public sealed class ProjectManager
    {
        public enum OpenMode { Standard }
        public Project[] OpenProjects { get; private set; }
        public Project ResolvedProject;
        public Project OpenedProject;
        public string LastRequestedPath;
        public string LastOpenedPath;
        public OpenMode LastOpenMode;
        public bool UpgradeRequested;
        public bool Error;
        public bool OpenError;
        public ProjectManager(Project[] projects) { OpenProjects = projects; }
        public Project GetProject(string path)
        {
            LastRequestedPath = path;
            if (Error) throw new ArgumentException("lookup failed");
            return ResolvedProject;
        }
        public Project OpenProject(string path, OpenMode mode, bool upgrade)
        {
            LastOpenedPath = path; LastOpenMode = mode; UpgradeRequested = upgrade;
            if (OpenError) throw new InvalidOperationException("open failed");
            return OpenedProject;
        }
    }

    public class BaseLocation
    {
        public object Properties { get { throw new Exception("Incorrect base property."); } }
    }

    public sealed class Location : BaseLocation
    {
        public string Name { get; private set; }
        public new PropertyList Properties { get; private set; }
        public string ValueOnLock;
        public Location(string name, string value) { Name = name; Properties = new PropertyList(value); }
        public void LockObject() { if (ValueOnLock != null) Properties.Value = ValueOnLock; }
    }

    public sealed class PropertyList
    {
        public string Value;
        public int Writes;
        public bool IgnoreWrites;
        public PropertyList(string value) { Value = value; }
        public PropertyValue LOCATION_DESCRIPTION { get { return new PropertyValue(this); } }
    }

    public sealed class PropertyValue
    {
        private readonly PropertyList parent;
        public PropertyValue(PropertyList properties) { parent = properties; }
        public bool IsEmpty { get { return parent.Value == null; } }
        public void Set(Eplan.EplApi.Base.MultiLangString text)
        {
            parent.Writes++;
            if (!parent.IgnoreWrites) parent.Value = text.GetString(Eplan.EplApi.Base.ISOCode.Language.L_en_US);
        }
        public Eplan.EplApi.Base.MultiLangString ToMultiLangString()
        {
            var text = new Eplan.EplApi.Base.MultiLangString();
            text.AddString(Eplan.EplApi.Base.ISOCode.Language.L_en_US, parent.Value);
            return text;
        }
    }

}
