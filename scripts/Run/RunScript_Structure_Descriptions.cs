using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Xml;
using Eplan.EplApi.Base;
using Eplan.EplApi.Scripting;

// Run via Script: Run (or ExecuteScript) with no parameters; it targets the currently selected project.
// The workbook path below must be accessible on the EPLAN workstation.
// Reads saved workbook values without Excel. Save current formula results first.
// Only empty primary descriptions are filled; other languages and descriptions are preserved.
// If the supplied project is not visible to the API, open it in standard mode and leave it open.
// Errors are propagated to EPLAN. Test on a copy before using on a production project.
public class RunScript_Structure_Descriptions
{
    private const string WorkbookPath = @"C:\Codebase\Eplan_2026_AI_MCP_scripts\scripts\StructureDescriptions.xlsx";

    [Start]
    public void Run()
    {
        string ProjectName = PathMap.SubstitutePath("$(PROJECTPATH)");
        if (string.IsNullOrWhiteSpace(ProjectName) || ProjectName.Contains("$("))
            throw new InvalidOperationException("No project is currently open/selected.");
        ProjectName = Path.Combine(ProjectName.TrimEnd('\\', '/') + "\\..", PathMap.SubstitutePath("$(PROJECTNAME)") + ".elk");
        ProjectName = Path.GetFullPath(ProjectName);

        Dictionary<string, List<Rule>> rules = LoadRules(WorkbookPath);
        Type managerType = Type.GetType("Eplan.EplApi.DataModel.ProjectManager, Eplan.EplApi.DataModelu", true);
        Type lockingType = Type.GetType("Eplan.EplApi.DataModel.LockingStep, Eplan.EplApi.DataModelu", true);
        using (var step = (IDisposable)Activator.CreateInstance(lockingType))
        {
            object manager = Activator.CreateInstance(managerType);
            managerType.GetProperty("LockProjectByDefault").SetValue(manager, false, null);
            object project = FindProject(manager, ProjectName);
            EnsureWritable(project, ProjectName);
            Invoke(project, "LockObject", Type.EmptyTypes);

            Type hierarchyType = project.GetType().GetNestedType("Hierarchy", BindingFlags.Public);
            if (hierarchyType == null || !hierarchyType.IsEnum)
                throw new MissingMemberException(project.GetType().FullName, "Hierarchy");
            Apply(project, Enum.Parse(hierarchyType, "Plant"), rules["HighLevel"]);
            Apply(project, Enum.Parse(hierarchyType, "Place"), rules["InstallationLocation"]);
            Apply(project, Enum.Parse(hierarchyType, "Location"), rules["MountingLocation"]);
            Apply(project, Enum.Parse(hierarchyType, "Document"), rules["DocType"]);
        }
    }

    internal static object FindProject(object manager, string supplied)
    {
        string value = supplied.Trim();
        bool isPath = Path.IsPathRooted(value);
        if (isPath) value = Path.GetFullPath(value);
        Array projects = Read(manager, "OpenProjects") as Array;
        if (projects == null) throw new InvalidOperationException("EPLAN did not return the open-project list.");
        var candidates = new List<string>();
        foreach (object project in projects)
            candidates.Add((string)Read(project, "ProjectName") + " [" + (string)Read(project, "ProjectLinkFilePath") + "]");
        string details = "Open projects (" + candidates.Count + "): " +
            (candidates.Count == 0 ? "<none>" : string.Join("; ", candidates.ToArray()));
        if (isPath && string.Equals(Path.GetExtension(value), ".elk", StringComparison.OrdinalIgnoreCase))
        {
            try
            {
                object resolved = Invoke(manager, "GetProject", new[] { typeof(string) }, value);
                if (resolved != null) return resolved;
            }
            catch (TargetInvocationException ex)
            {
                Exception cause = ex.InnerException ?? ex;
                throw new InvalidOperationException("EPLAN could not resolve ProjectName: " + supplied +
                    ". " + cause.Message + ". " + details, cause);
            }
        }
        object match = null;
        foreach (object project in projects)
        {
            string linkPath = (string)Read(project, "ProjectLinkFilePath");
            string fullName = (string)Read(project, "ProjectFullName");
            string projectName = (string)Read(project, "ProjectName");
            bool matches = isPath
                ? string.Equals(value, linkPath, StringComparison.OrdinalIgnoreCase) ||
                  string.Equals(value, fullName, StringComparison.OrdinalIgnoreCase)
                : string.Equals(value, projectName, StringComparison.OrdinalIgnoreCase);
            if (!matches) continue;
            if (match != null) throw new InvalidOperationException("ProjectName matches more than one open project: " + supplied);
            match = project;
        }
        if (match == null && isPath && string.Equals(Path.GetExtension(value), ".elk", StringComparison.OrdinalIgnoreCase))
        {
            Type openMode = manager.GetType().GetNestedType("OpenMode", BindingFlags.Public);
            if (openMode == null || !openMode.IsEnum) throw new MissingMemberException(manager.GetType().FullName, "OpenMode");
            try
            {
                match = Invoke(manager, "OpenProject", new[] { typeof(string), openMode, typeof(bool) },
                    value, Enum.Parse(openMode, "Standard"), false);
            }
            catch (TargetInvocationException ex)
            {
                Exception cause = ex.InnerException ?? ex;
                throw new InvalidOperationException("EPLAN could not open the supplied target project: " + supplied +
                    ". " + cause.Message + ". " + details, cause);
            }
        }
        if (match == null) throw new InvalidOperationException("Could not resolve eBuild ProjectName: " + supplied + ". " + details);
        return match;
    }

    internal static void EnsureWritable(object project, string projectName)
    {
        if ((bool)Read(project, "IsReadOnly"))
            throw new InvalidOperationException("The eBuild target project is read-only: " + projectName);
    }

    internal static void Apply(object project, object hierarchy, List<Rule> rules)
    {
        Array locations = Invoke(project, "GetLocationObjects", new[] { hierarchy.GetType() }, hierarchy) as Array;
        if (locations == null) throw new InvalidOperationException("Could not enumerate hierarchy " + hierarchy + ".");
        foreach (object location in locations)
        {
            string name = (string)Read(location, "Name");
            string expected = ResolveDescription(rules, name);
            if (string.IsNullOrWhiteSpace(expected)) continue;
            object properties = Read(location, "Properties");
            object description = Read(properties, "LOCATION_DESCRIPTION");
            if ((bool)Read(description, "IsEmpty") == false) continue;
            Invoke(location, "LockObject", Type.EmptyTypes);
            properties = Read(location, "Properties");
            description = Read(properties, "LOCATION_DESCRIPTION");
            if ((bool)Read(description, "IsEmpty") == false) continue;

            var text = new MultiLangString();
            text.AddString(ISOCode.Language.L_en_US, expected);
            Invoke(description, "Set", new[] { typeof(MultiLangString) }, text);
            object written = Read(properties, "LOCATION_DESCRIPTION");
            var actual = (MultiLangString)Invoke(written, "ToMultiLangString", Type.EmptyTypes);
            if ((bool)Read(written, "IsEmpty") || actual.GetString(ISOCode.Language.L_en_US) != expected)
                throw new InvalidOperationException("Description write could not be verified for " + hierarchy + ": " + name);
        }
    }

    private static object Read(object obj, string name)
    {
        if (obj == null) throw new InvalidOperationException("Cannot read " + name + " from null.");
        for (Type type = obj.GetType(); type != null; type = type.BaseType)
            foreach (PropertyInfo property in type.GetProperties(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly))
                if (property.Name == name && property.GetGetMethod() != null && property.GetIndexParameters().Length == 0)
                    return property.GetValue(obj, null);
        throw new MissingMemberException(obj.GetType().FullName, name);
    }

    private static object Invoke(object obj, string name, Type[] parameterTypes, params object[] args)
    {
        MethodInfo method = obj.GetType().GetMethod(name, parameterTypes);
        if (method == null) throw new MissingMethodException(obj.GetType().FullName, name);
        return method.Invoke(obj, args);
    }

    internal sealed class Rule
    {
        internal readonly string Pattern;
        internal readonly string Description;
        internal Rule(string pattern, string description) { Pattern = pattern; Description = description; }
    }

    internal static string ResolveDescription(List<Rule> rules, string name)
    {
        string code = (name ?? string.Empty).Trim();
        if (code.Length == 0) return null;
        foreach (Rule rule in rules)
        {
            string pattern = rule.Pattern;
            int marker = pattern.IndexOf("{n}", StringComparison.OrdinalIgnoreCase);
            if (marker < 0)
            {
                if (string.Equals(code, pattern, StringComparison.OrdinalIgnoreCase)) return rule.Description;
                continue;
            }
            string prefix = pattern.Substring(0, marker);
            string suffix = pattern.Substring(marker + 3);
            if (!code.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) ||
                !code.EndsWith(suffix, StringComparison.OrdinalIgnoreCase)) continue;
            int length = code.Length - prefix.Length - suffix.Length;
            if (length <= 0) continue;
            string number = code.Substring(prefix.Length, length);
            bool digits = true;
            foreach (char character in number) if (!char.IsDigit(character)) { digits = false; break; }
            if (digits) return rule.Description.Replace("{n}", number);
        }
        return null;
    }

    internal static Dictionary<string, List<Rule>> LoadRules(string path)
    {
        if (!File.Exists(path)) throw new FileNotFoundException("Structure descriptions workbook not found.", path);
        const string compressionAssembly = "System.IO.Compression, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089";
        Type archiveType = Type.GetType("System.IO.Compression.ZipArchive, " + compressionAssembly, true);
        Type modeType = archiveType.Assembly.GetType("System.IO.Compression.ZipArchiveMode", true);
        using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var archive = (IDisposable)Activator.CreateInstance(archiveType, stream, Enum.Parse(modeType, "Read"), false))
        {
            XmlDocument workbook = ReadXml(archive, "xl/workbook.xml");
            XmlDocument relationships = ReadXml(archive, "xl/_rels/workbook.xml.rels");
            XmlDocument sharedDocument = ReadXmlOptional(archive, "xl/sharedStrings.xml");
            var strings = new List<string>();
            if (sharedDocument != null)
            {
                XmlNamespaceManager ns = SpreadsheetNamespaces(sharedDocument);
                foreach (XmlNode item in sharedDocument.SelectNodes("/m:sst/m:si", ns))
                    strings.Add(RichText(item, ns));
            }
            XmlNamespaceManager workbookNs = SpreadsheetNamespaces(workbook);
            workbookNs.AddNamespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            var result = new Dictionary<string, List<Rule>>(StringComparer.Ordinal);
            foreach (string name in new[] { "HighLevel", "InstallationLocation", "MountingLocation", "DocType" })
            {
                XmlNode sheet = workbook.SelectSingleNode("/m:workbook/m:sheets/m:sheet[@name='" + name + "']", workbookNs);
                if (sheet == null) throw new InvalidDataException("Workbook sheet missing: " + name);
                string id = sheet.Attributes["id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"].Value;
                XmlNamespaceManager relNs = new XmlNamespaceManager(relationships.NameTable);
                relNs.AddNamespace("p", "http://schemas.openxmlformats.org/package/2006/relationships");
                XmlNode relation = relationships.SelectSingleNode("/p:Relationships/p:Relationship[@Id='" + id + "']", relNs);
                if (relation == null || relation.Attributes["Target"] == null ||
                    (relation.Attributes["TargetMode"] != null && relation.Attributes["TargetMode"].Value == "External"))
                    throw new InvalidDataException("Invalid workbook relationship for sheet " + name);
                var baseUri = new Uri("http://xlsx.invalid/xl/workbook.xml");
                var target = new Uri(baseUri, relation.Attributes["Target"].Value);
                if (target.Host != baseUri.Host || !target.AbsolutePath.StartsWith("/xl/", StringComparison.Ordinal))
                    throw new InvalidDataException("Invalid workbook sheet target: " + target);
                XmlDocument document = ReadXml(archive, Uri.UnescapeDataString(target.AbsolutePath.TrimStart('/')));
                result.Add(name, ReadSheet(document, strings, name));
            }
            return result;
        }
    }

    private static List<Rule> ReadSheet(XmlDocument sheet, List<string> strings, string name)
    {
        XmlNamespaceManager ns = SpreadsheetNamespaces(sheet);
        XmlNodeList rows = sheet.SelectNodes("/m:worksheet/m:sheetData/m:row", ns);
        var header = new SortedDictionary<int, XmlNode>();
        foreach (XmlNode row in rows)
        {
            if (row.Attributes["r"] != null && row.Attributes["r"].Value == "1")
                header = Cells(row, ns);
        }
        var locales = new SortedDictionary<int, string>();
        int preferred = -1;
        foreach (var cell in header)
        {
            if (cell.Key == 1) continue;
            string locale = CellValue(cell.Value, strings, ns, name);
            if (locale.Length == 0) continue;
            locales.Add(cell.Key, locale);
            if (string.Equals(locale, "en_US", StringComparison.OrdinalIgnoreCase)) preferred = cell.Key;
        }
        if (!header.ContainsKey(1) || locales.Count == 0)
            throw new InvalidDataException("Invalid workbook header in sheet " + name);
        var result = new List<Rule>();
        foreach (XmlNode row in rows)
        {
            if (row.Attributes["r"] == null) throw new InvalidDataException("Missing row number in sheet " + name);
            if (int.Parse(row.Attributes["r"].Value, CultureInfo.InvariantCulture) <= 1) continue;
            SortedDictionary<int, XmlNode> cells = Cells(row, ns);
            XmlNode cell;
            if (!cells.TryGetValue(1, out cell)) continue;
            string pattern = CellValue(cell, strings, ns, name);
            if (pattern.Length == 0) continue;
            string description = preferred > 0 && cells.TryGetValue(preferred, out cell)
                ? CellValue(cell, strings, ns, name) : string.Empty;
            foreach (var locale in locales)
            {
                if (description.Length != 0) break;
                if (locale.Key != preferred && cells.TryGetValue(locale.Key, out cell))
                    description = CellValue(cell, strings, ns, name);
            }
            result.Add(new Rule(pattern, description));
        }
        return result;
    }

    private static SortedDictionary<int, XmlNode> Cells(XmlNode row, XmlNamespaceManager ns)
    {
        var cells = new SortedDictionary<int, XmlNode>();
        foreach (XmlNode cell in row.SelectNodes("m:c", ns))
        {
            if (cell.Attributes["r"] == null) throw new InvalidDataException("Missing cell reference.");
            string reference = cell.Attributes["r"].Value;
            int column = 0;
            foreach (char character in reference)
            {
                if (character >= 'A' && character <= 'Z') column = checked(column * 26 + character - 'A' + 1);
                else break;
            }
            if (column == 0) throw new InvalidDataException("Invalid cell reference: " + reference);
            cells.Add(column, cell);
        }
        return cells;
    }

    private static string CellValue(XmlNode cell, List<string> strings, XmlNamespaceManager ns, string sheet)
    {
        string type = cell.Attributes["t"] == null ? "" : cell.Attributes["t"].Value;
        string reference = cell.Attributes["r"].Value;
        XmlNode value = cell.SelectSingleNode("m:v", ns);
        if (type == "e") throw new InvalidDataException("Workbook error in " + sheet + "!" + reference + ": " + (value == null ? "" : value.InnerText));
        if (cell.SelectSingleNode("m:f", ns) != null && (value == null || value.InnerText.Length == 0))
            throw new InvalidDataException("Formula has no saved result in " + sheet + "!" + reference + ". Recalculate and save the workbook.");
        if (type == "inlineStr") return RichText(cell, ns).Trim();
        if (value == null) return string.Empty;
        if (type == "s")
        {
            int index;
            if (!int.TryParse(value.InnerText, NumberStyles.None, CultureInfo.InvariantCulture, out index) || index < 0 || index >= strings.Count)
                throw new InvalidDataException("Invalid shared string in " + sheet + "!" + reference);
            return strings[index].Trim();
        }
        return value.InnerText.Trim();
    }

    private static string RichText(XmlNode node, XmlNamespaceManager ns)
    {
        var text = new System.Text.StringBuilder();
        foreach (XmlNode item in node.SelectNodes(".//m:t[not(ancestor::m:rPh)]", ns)) text.Append(item.InnerText);
        return text.ToString();
    }

    private static XmlNamespaceManager SpreadsheetNamespaces(XmlDocument document)
    {
        var ns = new XmlNamespaceManager(document.NameTable);
        ns.AddNamespace("m", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
        return ns;
    }

    private static XmlDocument ReadXml(object archive, string path)
    {
        XmlDocument document = ReadXmlOptional(archive, path);
        if (document == null) throw new InvalidDataException("Missing workbook entry: " + path);
        return document;
    }

    private static XmlDocument ReadXmlOptional(object archive, string path)
    {
        object entry = Invoke(archive, "GetEntry", new[] { typeof(string) }, path);
        if (entry == null) return null;
        using (var stream = (Stream)Invoke(entry, "Open", Type.EmptyTypes))
        using (var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
        {
            var document = new XmlDocument { XmlResolver = null };
            document.Load(reader);
            return document;
        }
    }
}
