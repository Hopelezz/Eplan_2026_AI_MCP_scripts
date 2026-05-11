namespace ManageStructureDescriptionsScript
{
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text;
using System.Windows.Forms;
using Eplan.EplApi.Gui;
using Eplan.EplApi.Scripting;

// Created by Mark Spratt

/* How to use this script:
 * 1. Copy this script AND StructureDescriptions.xlsx into your EPLAN Scripts directory.
 * 2. Open EPLAN and go to File -> Extras -> Interfaces -> Script: Load
 * 3. Select "ManageStructureDescriptions_Extension.cs" and open.
 * 4. Use Tools > Scripts > Validate Structure Descriptions.
 *
 * RULE MAINTENANCE:
 *   Edit StructureDescriptions.xlsx. Each sheet is named after the structure prefix:
 *     "+"   = Mounting Location
 *     "++"  = Installation Location
 *     "="   = High Level (Functional Assignment)
 *     "&"   = Document Type
 *   Row 1 = header: Column A is a label (ignored), Column B+ are locale codes (en_US, de_DE, fr_FR, ...)
 *   Row 2+ = data:  Column A = pattern (e.g. BD{n}), Column B+ = description per locale
 *   Other columns can use Excel TRANSLATE formula - the script reads the computed cell value.
 */

/// <summary>
/// Validates and applies structure descriptions for all EPLAN structure identifier types.
/// Rules are loaded from StructureDescriptions.xlsx located in the same folder as this script.
/// </summary>
public class ManageStructureDescriptions_Extension
{
    #region Constants
    private const string TAB_NAME        = "Tools";
    private const string GROUP_NAME      = "Scripts";
    private const string ACTION_VALIDATE = "ValidateStructureDescriptions";
    private const string COMMAND_VALIDATE = "Validate Structure Descriptions";
    private const string PREFERRED_LOCALE = "en_US";
    private const string UNKNOWN_LOCALE   = "??_??";
    private const string EXCEL_FILENAME   = "StructureDescriptions.xlsx";
    private const string CSV_FILE_EQ      = "=.csv";
    private const string CSV_FILE_PLUS    = "+.csv";
    private const string CSV_FILE_PLUS2   = "++.csv";
    private const string CSV_FILE_AMP     = "&.csv";

    private static readonly bool INCLUDE_NO_RULE_MISSING_IN_REPORT = false;
    private static readonly bool INCLUDE_MATCH_ROWS_IN_REPORT      = true;
    private static readonly bool APPLY_UPDATE_FUNCTION_DESCRIPTIONS = false;
    #endregion

    #region Structure type definitions
    private static readonly string[] STRUCTURE_TYPES =
    {
        "=", "++", "+", "&"
    };
    private static readonly string[] STRUCTURE_TYPE_LABELS =
    {
        "High Level (=)",
        "Installation Location (++)",
        "Mounting Location (+)",
        "Document Type (&)"
    };

    private static Dictionary<string, List<StructureDescriptionRule>> _rulesByType;
    private static List<string> _localeColumns = new List<string>();
    #endregion

    #region Fallback built-in rules (used if Excel file not found)
    private static readonly StructureDescriptionRule[] FALLBACK_RULES_MOUNTING =
    {
        new StructureDescriptionRule("+", "HS",     new Dictionary<string,string>{ {"en_US","Panel: Soiled"} }),
        new StructureDescriptionRule("+", "HC",     new Dictionary<string,string>{ {"en_US","Panel: Clean"} }),
        new StructureDescriptionRule("+", "HP",     new Dictionary<string,string>{ {"en_US","Panel: Primary"} }),
        new StructureDescriptionRule("+", "HSM{n}", new Dictionary<string,string>{ {"en_US","Panel: Soiled - MLA{n}"} }),
        new StructureDescriptionRule("+", "MLA{n}", new Dictionary<string,string>{ {"en_US","Motor Lift Aid {n}"} }),
        new StructureDescriptionRule("+", "BD{n}",  new Dictionary<string,string>{ {"en_US","Bag Distribution {n}"} }),
        new StructureDescriptionRule("+", "ONS{n}", new Dictionary<string,string>{ {"en_US","Ongoing Storage {n}"} }),
        new StructureDescriptionRule("+", "OFS{n}", new Dictionary<string,string>{ {"en_US","Offgoing Storage {n}"} }),
        new StructureDescriptionRule("+", "D{n}",   new Dictionary<string,string>{ {"en_US","Discharger {n}"} }),
        new StructureDescriptionRule("+", "BL{n}",  new Dictionary<string,string>{ {"en_US","Bag Leveler {n}"} }),
        new StructureDescriptionRule("+", "HMI{n}", new Dictionary<string,string>{ {"en_US","Human Machine Interface {n}"} }),
        new StructureDescriptionRule("+", "JPD{n}", new Dictionary<string,string>{ {"en_US","Junction Box Power Distribution {n}"} }),
        new StructureDescriptionRule("+", "CB{n}",  new Dictionary<string,string>{ {"en_US","Control Box Belt {n}"} }),
        new StructureDescriptionRule("+", "JB{n}",  new Dictionary<string,string>{ {"en_US","Junction Box Belt {n}"} }),
    };
    #endregion

    #region Models
    private sealed class StructureDescriptionRule
    {
        public string StructureType  { get; private set; }
        public string Code           { get; private set; }
        public Dictionary<string, string> Translations { get; private set; }

        public StructureDescriptionRule(string structureType, string code, Dictionary<string, string> translations)
        {
            StructureType = structureType;
            Code          = code;
            Translations  = translations ?? new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        }

        public string GetDescription(string preferredLocale)
        {
            string val;
            if (Translations.TryGetValue(preferredLocale, out val) && !string.IsNullOrWhiteSpace(val)) return val;
            foreach (var kv in Translations) if (!string.IsNullOrWhiteSpace(kv.Value)) return kv.Value;
            return string.Empty;
        }

        public Dictionary<string, string> ResolveAllLocales(string numericPart)
        {
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var kv in Translations)
                result[kv.Key] = (kv.Value ?? string.Empty).Replace("{n}", numericPart ?? string.Empty);
            return result;
        }
    }

    private sealed class ValidationItem
    {
        public string StructureType       { get; private set; }
        public string Identifier          { get; private set; }
        public string CurrentDescription  { get; private set; }
        public string ExpectedDescription { get; private set; }
        public string Status              { get; private set; }
        public Dictionary<string, string> AllTranslations { get; private set; }
        public object LocationObject      { get; private set; }

        public ValidationItem(string structureType, string identifier, string currentDescription,
            string expectedDescription, string status, Dictionary<string, string> allTranslations, object locationObject = null)
        {
            StructureType       = structureType;
            Identifier          = identifier;
            CurrentDescription  = currentDescription;
            ExpectedDescription = expectedDescription;
            Status              = status;
            AllTranslations     = allTranslations ?? new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            LocationObject      = locationObject;
        }
    }

    private sealed class LocatedObject
    {
        public object LocationObject { get; private set; }
        public string StructureType { get; private set; }

        public LocatedObject(object locationObject, string structureType)
        {
            LocationObject = locationObject;
            StructureType = string.IsNullOrWhiteSpace(structureType) ? string.Empty : structureType;
        }
    }

    private sealed class ApplyRunResult
    {
        public int Selected       { get; set; }
        public int Attempted      { get; set; }
        public int Updated        { get; set; }
        public int AlreadyCorrect { get; set; }
        public int Skipped        { get; set; }
        public int Errors         { get; set; }
        public Dictionary<string, string> StatusByCode  { get; private set; }
        public Dictionary<string, string> CurrentByCode { get; private set; }
        public ApplyRunResult()
        {
            StatusByCode  = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            CurrentByCode = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        }
    }
    #endregion

    #region Registration
    [DeclareRegister]
    public void Register()
    {
        try
        {
            SetupRibbonInterface();
            MessageBox.Show(
                "Manage Structure Descriptions script loaded successfully.\n\n" +
                "Use Tools > Scripts to validate or apply structure descriptions.",
                "Script Loaded", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show("Error during registration: " + ex.Message,
                "Registration Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    [DeclareUnregister]
    public void UnRegister()
    {
        try { RemoveRibbonInterface(); }
        catch { }
    }
    #endregion

    #region Ribbon
    private void SetupRibbonInterface()
    {
        using (var ribbonBar = new RibbonBar(true))
        {
            var tab   = ribbonBar.GetTab(TAB_NAME)     ?? ribbonBar.AddTab(TAB_NAME);
            var group = tab.GetCommandGroup(GROUP_NAME) ?? tab.AddCommandGroup(GROUP_NAME);
            var existing = group.GetCommand(ACTION_VALIDATE);
            if (existing != null) existing.Remove();
            group.AddCommand(COMMAND_VALIDATE, ACTION_VALIDATE, new RibbonIcon(CommandIcon.Application));
        }
    }

    private void RemoveRibbonInterface()
    {
        using (var ribbonBar = new RibbonBar(true))
        {
            var tab = ribbonBar.GetTab(TAB_NAME);
            if (tab == null) return;
            var group = tab.GetCommandGroup(GROUP_NAME);
            if (group == null) return;
            var cmd = group.GetCommand(ACTION_VALIDATE);
            if (cmd != null) cmd.Remove();
        }
    }
    #endregion

    #region Actions
    [DeclareAction(ACTION_VALIDATE)]
    public void ValidateStructureDescriptions()
    {
        object project = GetCurrentProject();
        if (project == null) return;

        EnsureRulesLoaded();

        List<LocatedObject> locations = GetLocationObjects(project);
        Dictionary<string, string> fnMap = null;
        Dictionary<string, string> typeAwareMap = BuildTypedDescriptionMapFromProject(project);

        var itemsByType = new Dictionary<string, List<ValidationItem>>(StringComparer.Ordinal);
        foreach (string st in STRUCTURE_TYPES) itemsByType[st] = new List<ValidationItem>();
        var seenPrefixedIdentifiers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (LocatedObject entry in locations)
        {
            object location = entry.LocationObject;
            string rawName = GetLocationName(location);
            if (string.IsNullOrWhiteSpace(rawName)) continue;

            string fullWithPrefix = GetBestPrefixedIdentifier(location);
            string structureType = entry.StructureType;
            if (string.IsNullOrWhiteSpace(structureType)) continue;
            if (!STRUCTURE_TYPES.Contains(structureType)) continue;

            string code = ExtractCodeForStructureTypeOnly(rawName, fullWithPrefix, structureType);
            if (string.IsNullOrWhiteSpace(code) || string.IsNullOrWhiteSpace(structureType)) continue;

            string prefixedIdentifier = structureType + code;
            if (!seenPrefixedIdentifiers.Add(prefixedIdentifier)) continue;

            string currentDescription = GetEffectiveLocationDescription(location, code, structureType, fnMap, typeAwareMap);

            string expectedDescription;
            Dictionary<string, string> allTranslations;
            bool hasRule = TryResolveExpectedDescription(structureType, code, out expectedDescription, out allTranslations);

            List<ValidationItem> list;
            if (!itemsByType.TryGetValue(structureType, out list)) continue;

            if (string.IsNullOrWhiteSpace(currentDescription))
            {
                if (hasRule)
                    list.Add(new ValidationItem(structureType, prefixedIdentifier, "", expectedDescription, "Missing (rule exists)", allTranslations, location));
                else
                    list.Add(new ValidationItem(structureType, prefixedIdentifier, "", "", "Missing (no rule)", null, location));
            }
            else if (hasRule && !string.Equals(currentDescription, expectedDescription, StringComparison.OrdinalIgnoreCase))
                list.Add(new ValidationItem(structureType, prefixedIdentifier, currentDescription, expectedDescription, "Mismatch", allTranslations, location));
            else if (hasRule)
                list.Add(new ValidationItem(structureType, prefixedIdentifier, currentDescription, expectedDescription, "Match", allTranslations, location));
            else
                list.Add(new ValidationItem(structureType, prefixedIdentifier, currentDescription, "", "No rule", null, location));
        }

        int totalRules = _rulesByType.Values.Sum(l => l.Count);
        ShowValidationDialog(GetProjectName(project), itemsByType, locations.Count, totalRules,
            project, locations, fnMap, typeAwareMap);
    }

    [Start]
    public void Function()
    {
        ValidateStructureDescriptions();
    }
    #endregion

    #region Excel rule loading

    private static void EnsureRulesLoaded()
    {
        if (_rulesByType != null) return;

        string excelPath = FindExcelFile();
        Dictionary<string, string> csvPaths = FindCsvFallbackFiles();
        bool anyCsvExists = csvPaths.Values.Any(p => !string.IsNullOrEmpty(p) && File.Exists(p));

        if (!string.IsNullOrEmpty(excelPath) && File.Exists(excelPath))
        {
            try
            {
                _rulesByType = LoadRulesFromExcel(excelPath);
                if (_rulesByType.Values.Sum(l => l.Count) > 0) return;
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Could not load " + EXCEL_FILENAME + ":\n" + ex.Message +
                    "\n\nTrying CSV fallback before built-in rules.",
                    "Excel Load Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        if (anyCsvExists)
        {
            try
            {
                _rulesByType = LoadRulesFromCsvFallbackFiles(csvPaths);
                if (_rulesByType.Values.Sum(l => l.Count) > 0) return;
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Could not load CSV fallback files (=.csv, +.csv, ++.csv, &.csv):\n" + ex.Message +
                    "\n\nFalling back to built-in rules.",
                    "CSV Load Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        if ((!File.Exists(excelPath ?? string.Empty)) && !anyCsvExists)
        {
            MessageBox.Show(
                EXCEL_FILENAME + " and CSV fallback files not found next to this script.\n" +
                "Falling back to built-in rules.\n\nExpected:\n" +
                (excelPath ?? "(unknown)") + "\n" +
                (csvPaths.ContainsKey("=") ? csvPaths["="] : "(unknown)") + "\n" +
                (csvPaths.ContainsKey("+") ? csvPaths["+"] : "(unknown)") + "\n" +
                (csvPaths.ContainsKey("++") ? csvPaths["++"] : "(unknown)") + "\n" +
                (csvPaths.ContainsKey("&") ? csvPaths["&"] : "(unknown)"),
                "Rules File Not Found", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        // Fallback
        _rulesByType = new Dictionary<string, List<StructureDescriptionRule>>(StringComparer.Ordinal);
        foreach (string st in STRUCTURE_TYPES) _rulesByType[st] = new List<StructureDescriptionRule>();
        _rulesByType["+"].AddRange(FALLBACK_RULES_MOUNTING);
        _localeColumns.Clear();
        _localeColumns.Add(PREFERRED_LOCALE);
    }

    private const string HARDCODED_SCRIPTS_DIR = @"C:\Users\mark.spratt\source\repos\Eplan_2026_AI_MCP_scripts\scripts";

    private static Dictionary<string, string> FindCsvFallbackFiles()
    {
        return new Dictionary<string, string>(StringComparer.Ordinal)
        {
            { "=",  FindFileInKnownPaths(CSV_FILE_EQ) },
            { "+",  FindFileInKnownPaths(CSV_FILE_PLUS) },
            { "++", FindFileInKnownPaths(CSV_FILE_PLUS2) },
            { "&",  FindFileInKnownPaths(CSV_FILE_AMP) }
        };
    }

    private static string FindExcelFile()
    {
        return FindFileInKnownPaths(EXCEL_FILENAME);
    }

    private static string FindFileInKnownPaths(string fileName)
    {
        // 1. Hardcoded scripts folder (primary)
        string hardcoded = Path.Combine(HARDCODED_SCRIPTS_DIR, fileName);
        if (File.Exists(hardcoded)) return hardcoded;

        // 2. Same folder as script (EPLAN PathMap)
        try
        {
            string dir = PathMap.SubstitutePath("$(SCRIPTPATH)");
            if (!string.IsNullOrEmpty(dir))
            {
                string c = Path.Combine(dir, fileName);
                if (File.Exists(c)) return c;
            }
        }
        catch { }

        // 3. EPLAN scripts root
        try
        {
            string dir = PathMap.SubstitutePath("$(MD_SCRIPTS)");
            if (!string.IsNullOrEmpty(dir))
            {
                string c = Path.Combine(dir, fileName);
                if (File.Exists(c)) return c;
            }
        }
        catch { }

        // 4. Executing assembly folder
        try
        {
            string dir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
            if (!string.IsNullOrEmpty(dir))
            {
                string c = Path.Combine(dir, fileName);
                if (File.Exists(c)) return c;
            }
        }
        catch { }

        // Fallback: return hardcoded path so the error message points to the right place
        return hardcoded;
    }

    /// <summary>
    /// Reads StructureDescriptions.xlsx via Excel COM automation so that TRANSLATE formulas
    /// are evaluated by Excel itself before we read the cell values.
    /// Sheet names must be one of: "+", "++", "=", "&"
    /// Row 1 = header: Column A is a label (ignored), Column B+ are locale codes (en_US, de_DE, …)
    /// Row 2+ = data:  Column A = ID pattern (e.g. BD{n}), Column B+ = computed descriptions
    /// </summary>
    private static Dictionary<string, List<StructureDescriptionRule>> LoadRulesFromExcel(string path)
    {
        var result = new Dictionary<string, List<StructureDescriptionRule>>(StringComparer.Ordinal);
        foreach (string st in STRUCTURE_TYPES) result[st] = new List<StructureDescriptionRule>();
        _localeColumns.Clear();

        // ── Open Excel invisibly via COM automation ────────────────────────────
        object excel = null;
        object workbook = null;
        try
        {
            // EPLAN only runs on Windows; COM automation is always available
            MethodInfo getTypeFromProgId = typeof(Type).GetMethod("GetTypeFromProgID", new[] { typeof(string) });
            Type excelType = getTypeFromProgId != null ? (Type)getTypeFromProgId.Invoke(null, new object[] { "Excel.Application" }) : null;
            if (excelType == null) throw new InvalidOperationException(
                "Excel is not installed or not registered as a COM server on this machine.");

            excel = Activator.CreateInstance(excelType);
            ExcelSet(excel, "Visible",       false);
            ExcelSet(excel, "DisplayAlerts", false);
            ExcelSet(excel, "ScreenUpdating",false);

            // Workbooks.Open(path)
            object workbooks = ExcelGet(excel, "Workbooks");
            workbook = ExcelCall(workbooks, "Open",
                path,            // Filename
                false,           // UpdateLinks
                true,            // ReadOnly
                Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing);

            object sheets = ExcelGet(workbook, "Worksheets");
            int sheetCount = (int)Convert.ChangeType(ExcelGet(sheets, "Count"), typeof(int));

            for (int si = 1; si <= sheetCount; si++)
            {
                object sheet = ExcelCall(sheets, "Item", si);
                string sheetName = (ExcelGet(sheet, "Name") ?? string.Empty).ToString().Trim();
                string mappedType = NormalizeStructureTypeToken(sheetName, si);
                if (string.IsNullOrEmpty(mappedType))
                {
                    ExcelCall(sheet, "_Default"); // no-op, just keep ref alive
                    continue;
                }

                // Find used range dimensions
                object usedRange = ExcelGet(sheet, "UsedRange");
                int rowCount = (int)Convert.ChangeType(ExcelGet(ExcelGet(usedRange, "Rows"), "Count"), typeof(int));
                int colCount = (int)Convert.ChangeType(ExcelGet(ExcelGet(usedRange, "Columns"), "Count"), typeof(int));
                if (rowCount < 2 || colCount < 2) continue;

                // Read header row (row 1): columns B+ are locale codes
                var locales = new List<string>();
                for (int c = 2; c <= colCount; c++)
                {
                    object cell = ExcelCall(ExcelGet(sheet, "Cells"), "Item", 1, c);
                    string locale = (ExcelGet(cell, "Text") ?? ExcelGet(cell, "Value2") ?? string.Empty).ToString().Trim();
                    locales.Add(locale);
                    if (!_localeColumns.Exists(l => string.Equals(l, locale, StringComparison.OrdinalIgnoreCase)))
                        _localeColumns.Add(locale);
                }

                List<StructureDescriptionRule> ruleList = result[mappedType];

                // Read data rows (row 2+): column A = pattern, B+ = computed descriptions
                for (int r = 2; r <= rowCount; r++)
                {
                    object codeCell = ExcelCall(ExcelGet(sheet, "Cells"), "Item", r, 1);
                    string code = (ExcelGet(codeCell, "Text") ?? ExcelGet(codeCell, "Value2") ?? string.Empty).ToString().Trim();
                    if (string.IsNullOrWhiteSpace(code)) continue;

                    var translations = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    for (int c = 0; c < locales.Count; c++)
                    {
                        string locale = locales[c];
                        if (string.IsNullOrWhiteSpace(locale)) continue;
                        object valCell = ExcelCall(ExcelGet(sheet, "Cells"), "Item", r, c + 2);
                        // Use Text so we get the displayed/computed value (TRANSLATE formula result)
                        string text = (ExcelGet(valCell, "Text") ?? ExcelGet(valCell, "Value2") ?? string.Empty).ToString().Trim();
                        translations[locale] = text;
                    }
                    ruleList.Add(new StructureDescriptionRule(mappedType, code, translations));
                }
            }
        }
        finally
        {
            if (workbook != null)
                try { ExcelCall(workbook, "Close", false); } catch { }
            if (excel != null)
                try { ExcelCall(excel, "Quit"); } catch { }
        }

        if (_localeColumns.Count == 0) _localeColumns.Add(PREFERRED_LOCALE);
        return result;
    }

    private static Dictionary<string, List<StructureDescriptionRule>> LoadRulesFromCsvFallbackFiles(Dictionary<string, string> csvPaths)
    {
        var result = new Dictionary<string, List<StructureDescriptionRule>>(StringComparer.Ordinal);
        foreach (string st in STRUCTURE_TYPES) result[st] = new List<StructureDescriptionRule>();
        _localeColumns.Clear();

        foreach (string structureType in STRUCTURE_TYPES)
        {
            string path;
            if (csvPaths == null || !csvPaths.TryGetValue(structureType, out path)) continue;
            if (string.IsNullOrEmpty(path) || !File.Exists(path)) continue;
            AppendRulesFromCsv(path, structureType, result);
        }

        if (_localeColumns.Count == 0) _localeColumns.Add(PREFERRED_LOCALE);
        return result;
    }

    private static void AppendRulesFromCsv(string path, string structureType,
        Dictionary<string, List<StructureDescriptionRule>> result)
    {
        if (result == null || string.IsNullOrWhiteSpace(path) || string.IsNullOrWhiteSpace(structureType)) return;

        string[] lines = File.ReadAllLines(path, Encoding.UTF8);
        if (lines == null || lines.Length < 2)
            return;

        List<string> header = ParseCsvLine(lines[0]);
        var locales = new List<string>();
        for (int c = 1; c < header.Count; c++)
        {
            string locale = (header[c] ?? string.Empty).Trim();
            locales.Add(locale);
            if (!string.IsNullOrWhiteSpace(locale) &&
                !_localeColumns.Exists(l => string.Equals(l, locale, StringComparison.OrdinalIgnoreCase)))
                _localeColumns.Add(locale);
        }

        List<StructureDescriptionRule> ruleList = result[structureType];
        for (int i = 1; i < lines.Length; i++)
        {
            if (string.IsNullOrWhiteSpace(lines[i])) continue;
            List<string> cols = ParseCsvLine(lines[i]);
            if (cols.Count == 0) continue;

            string code = (cols[0] ?? string.Empty).Trim();
            if (string.IsNullOrWhiteSpace(code)) continue;

            var translations = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            for (int c = 0; c < locales.Count; c++)
            {
                string locale = locales[c];
                if (string.IsNullOrWhiteSpace(locale)) continue;
                string text = cols.Count > c + 1 ? (cols[c + 1] ?? string.Empty).Trim() : string.Empty;
                translations[locale] = text;
            }

            ruleList.Add(new StructureDescriptionRule(structureType, code, translations));
        }
    }

    private static List<string> ParseCsvLine(string line)
    {
        var result = new List<string>();
        if (line == null) return result;

        var cell = new StringBuilder();
        bool inQuotes = false;

        for (int i = 0; i < line.Length; i++)
        {
            char ch = line[i];
            if (ch == '"')
            {
                if (inQuotes && i + 1 < line.Length && line[i + 1] == '"')
                {
                    cell.Append('"');
                    i++;
                }
                else
                {
                    inQuotes = !inQuotes;
                }
                continue;
            }

            if (ch == ',' && !inQuotes)
            {
                result.Add(cell.ToString());
                cell.Length = 0;
                continue;
            }

            cell.Append(ch);
        }

        result.Add(cell.ToString());

        if (result.Count > 0)
            result[0] = (result[0] ?? string.Empty).TrimStart('\uFEFF');

        return result;
    }

    private static string NormalizeStructureTypeToken(string token, int sheetIndex)
    {
        string t = (token ?? string.Empty).Trim();
        if (string.IsNullOrEmpty(t)) return null;

        if (t == "++" || t == "+" || t == "=" || t == "&") return t;

        // Normalize to alphanumeric key so names like "High Level", "high_level", "high-level"
        // all resolve to the same canonical type.
        string u = new string(t.ToUpperInvariant().Where(char.IsLetterOrDigit).ToArray());

        // Canonical workbook sheet names (and tolerated aliases/typos).
        if (u == "HIGHLEVEL" || u == "HIGHLVL" || u == "HIGHFUNCTION" || u == "FUNCTIONALASSIGNMENT") return "=";
        if (u == "INSTALLATIONLOCATION" || u == "INSTALLLOCATION" || u == "INSTALLATIONSITE" || u == "PLACEOFINSTALLATION") return "++";
        if (u == "MOUNTINGLOCATION" || u == "LOCATION" || u == "MOUNTLOCATION") return "+";
        if (u == "DOCTYPE" || u == "DOCUMENTTYPE" || u == "DOCUMENT") return "&";

        // Legacy label fallback parsing.
        string ul = t.ToUpperInvariant();
        if (ul.Contains("(++)") || ul.StartsWith("++") || ul.Contains("INSTALL")) return "++";
        if (ul.Contains("(+)")  || ul.StartsWith("+")  || ul.Contains("MOUNT")) return "+";
        if (ul.Contains("(=)")  || ul.StartsWith("=")  || ul.Contains("HIGH LEVEL") || ul.Contains("PLANT")) return "=";
        if (ul.Contains("(&)")  || ul.StartsWith("&")  || ul.Contains("DOCUMENT") || ul.Contains("DOC")) return "&";

        // If first sheet is unlabeled/non-standard, treat it as '=' because that's the project-first section.
        if (sheetIndex == 1) return "=";

        return null;
    }

    // ── Excel COM reflection helpers ──────────────────────────────────────────

    private static object ExcelGet(object obj, string name)
    {
        if (obj == null) return null;
        try { return obj.GetType().InvokeMember(name, BindingFlags.GetProperty, null, obj, null); }
        catch { return null; }
    }

    private static void ExcelSet(object obj, string name, object value)
    {
        if (obj == null) return;
        try { obj.GetType().InvokeMember(name, BindingFlags.SetProperty, null, obj, new[] { value }); }
        catch { }
    }

    private static object ExcelCall(object obj, string name, params object[] args)
    {
        if (obj == null) return null;
        try { return obj.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, obj, args); }
        catch { return null; }
    }


    #endregion

    #region Rule resolution

    private static string ExtractStructureTypeAndCode(string rawName, string fullNameWithPrefix, string defaultStructureType, out string structureType)
    {
        structureType = string.Empty;

        if (!string.IsNullOrWhiteSpace(defaultStructureType))
        {
            structureType = defaultStructureType;
            return ExtractCodeForStructureTypeOnly(rawName, fullNameWithPrefix, defaultStructureType);
        }

        string st;
        string code;
        if (TryParsePrefixedIdentifier(fullNameWithPrefix, out st, out code))
        {
            structureType = st;
            return code;
        }

        if (TryParsePrefixedIdentifier(rawName, out st, out code))
        {
            structureType = st;
            return code;
        }

        return string.Empty;
    }

    private static bool TryParseIdentifierByRawNameMatch(string fullText, string rawName, string preferredStructureType, out string structureType, out string code)
    {
        structureType = string.Empty;
        code = string.Empty;

        string raw = NormalizeCode(rawName);
        if (string.IsNullOrWhiteSpace(fullText) || string.IsNullOrWhiteSpace(raw)) return false;

        string[] order = { "++", "=", "&", "+" };
        var matches = new List<KeyValuePair<string, string>>();
        foreach (string st in order)
        {
            string c;
            if (!TryExtractCodeForStructureType(fullText, st, out c)) continue;
            if (!string.Equals(NormalizeCode(c), raw, StringComparison.OrdinalIgnoreCase)) continue;
            matches.Add(new KeyValuePair<string, string>(st, c));
        }

        if (matches.Count == 0) return false;

        if (!string.IsNullOrWhiteSpace(preferredStructureType))
        {
            foreach (var m in matches)
            {
                if (!string.Equals(m.Key, preferredStructureType, StringComparison.Ordinal)) continue;
                structureType = m.Key;
                code = m.Value;
                return true;
            }
        }

        structureType = matches[0].Key;
        code = matches[0].Value;
        return true;
    }

    private static bool TryExtractCodeForStructureType(string text, string structureType, out string code)
    {
        code = string.Empty;
        if (string.IsNullOrWhiteSpace(text) || string.IsNullOrWhiteSpace(structureType)) return false;

        string s = text.Trim();
        int idx = FindStructureMarkerIndex(s, structureType);
        if (idx < 0) return false;

        int start = idx + structureType.Length;
        if (start >= s.Length) return false;

        code = TrimCodeToken(s.Substring(start));
        return !string.IsNullOrWhiteSpace(code);
    }

    private static int FindStructureMarkerIndex(string text, string structureType)
    {
        if (string.IsNullOrWhiteSpace(text) || string.IsNullOrWhiteSpace(structureType)) return -1;

        // "++" is unambiguous.
        if (structureType == "++")
            return text.IndexOf("++", StringComparison.Ordinal);

        // "=" and "&" are unambiguous markers.
        if (structureType == "=" || structureType == "&")
            return text.IndexOf(structureType, StringComparison.Ordinal);

        // For "+", match only a single plus, not part of "++".
        if (structureType == "+")
        {
            for (int i = 0; i < text.Length; i++)
            {
                if (text[i] != '+') continue;
                bool prevPlus = i > 0 && text[i - 1] == '+';
                bool nextPlus = i + 1 < text.Length && text[i + 1] == '+';
                if (!prevPlus && !nextPlus) return i;
            }
        }

        return -1;
    }

    private static bool TryParsePrefixedIdentifier(string text, out string structureType, out string code)
    {
        structureType = "+";
        code = string.Empty;
        if (string.IsNullOrWhiteSpace(text)) return false;

        string s = text.Trim();
        if (s.StartsWith("++"))
        {
            structureType = "++";
            code = TrimCodeToken(s.Substring(2));
            return !string.IsNullOrWhiteSpace(code);
        }
        if (s.StartsWith("+"))
        {
            structureType = "+";
            code = TrimCodeToken(s.Substring(1));
            return !string.IsNullOrWhiteSpace(code);
        }
        if (s.StartsWith("="))
        {
            structureType = "=";
            code = TrimCodeToken(s.Substring(1));
            return !string.IsNullOrWhiteSpace(code);
        }
        if (s.StartsWith("&"))
        {
            structureType = "&";
            code = TrimCodeToken(s.Substring(1));
            return !string.IsNullOrWhiteSpace(code);
        }
        return false;
    }

    private static string TrimCodeToken(string value)
    {
        if (string.IsNullOrWhiteSpace(value)) return string.Empty;
        string s = value.Trim();
        int cut = s.Length;
        foreach (char ch in new[] { '+', '=', '&', '-' })
        {
            int idx = s.IndexOf(ch);
            if (idx >= 0 && idx < cut) cut = idx;
        }
        return s.Substring(0, cut).Trim();
    }

    private static bool TryResolveExpectedDescription(string structureType, string locationCode,
        out string expectedDescription, out Dictionary<string, string> allTranslations)
    {
        expectedDescription = string.Empty;
        allTranslations = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        string code = locationCode == null ? string.Empty : locationCode.Trim();
        if (string.IsNullOrWhiteSpace(code)) return false;

        List<StructureDescriptionRule> rules;
        if (_rulesByType == null || !_rulesByType.TryGetValue(structureType, out rules) || rules == null) return false;

        foreach (StructureDescriptionRule rule in rules)
        {
            string pattern = (rule.Code ?? string.Empty).Trim();
            if (string.IsNullOrWhiteSpace(pattern)) continue;

            int phIdx = pattern.IndexOf("{n}", StringComparison.OrdinalIgnoreCase);

            if (phIdx < 0)
            {
                if (!string.Equals(code, pattern, StringComparison.OrdinalIgnoreCase)) continue;
                allTranslations = rule.ResolveAllLocales(string.Empty);
                expectedDescription = rule.GetDescription(PREFERRED_LOCALE);
                return true;
            }

            string prefix = pattern.Substring(0, phIdx);
            string suffix = pattern.Substring(phIdx + 3);
            if (!code.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) continue;
            if (!code.EndsWith(suffix, StringComparison.OrdinalIgnoreCase)) continue;

            int numLen = code.Length - prefix.Length - suffix.Length;
            if (numLen <= 0) continue;
            string numericPart = code.Substring(prefix.Length, numLen);
            if (!numericPart.All(char.IsDigit)) continue;

            allTranslations = rule.ResolveAllLocales(numericPart);
            expectedDescription = rule.GetDescription(PREFERRED_LOCALE).Replace("{n}", numericPart);
            return true;
        }
        return false;
    }

    private static List<string> InferPatternsFromCodes(List<string> codes)
    {
        // Infer common patterns from a list of codes (for pattern generation).
        // E.g.: HSM1, HSM5 -> HSM{n}; VC1A, VC2A, VC3A -> VC{n}A
        var patterns = new List<string>();
        if (codes == null || codes.Count == 0) return patterns;

        var codeSet = new HashSet<string>(codes, StringComparer.OrdinalIgnoreCase);
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (string code in codeSet)
        {
            if (used.Contains(code)) continue;

            // Try to find a group with common prefix/suffix
            string bestPattern = null;
            var groupedCodes = new List<string> { code };

            foreach (string other in codeSet)
            {
                if (other == code || used.Contains(other)) continue;

                // Check if they could match a common pattern
                // E.g., HSM1 and HSM5 would both match HSM{n}
                string inferred = TryInferCommonPattern(code, other);
                if (inferred != null)
                {
                    groupedCodes.Add(other);
                    bestPattern = inferred;
                }
            }

            if (bestPattern != null)
            {
                patterns.Add(bestPattern);
                foreach (string c in groupedCodes) used.Add(c);
            }
            else
            {
                // Single code, treat as specific (no pattern)
                patterns.Add(code);
                used.Add(code);
            }
        }

        return patterns;
    }

    private static string TryInferCommonPattern(string code1, string code2)
    {
        // Try to find a common pattern between two codes.
        // E.g.: HSM1 + HSM5 -> HSM{n}, VC1A + VC2A -> VC{n}A
        if (code1 == code2) return null;

        int len1 = code1.Length;
        int len2 = code2.Length;

        // Find common prefix
        int prefixLen = 0;
        while (prefixLen < len1 && prefixLen < len2 && code1[prefixLen] == code2[prefixLen])
            prefixLen++;

        // Find common suffix
        int suffixLen = 0;
        while (suffixLen < len1 - prefixLen && suffixLen < len2 - prefixLen &&
               code1[len1 - 1 - suffixLen] == code2[len2 - 1 - suffixLen])
            suffixLen++;

        // Extract the varying parts
        string part1 = code1.Substring(prefixLen, len1 - prefixLen - suffixLen);
        string part2 = code2.Substring(prefixLen, len2 - prefixLen - suffixLen);

        // Check if both are numeric
        if (part1.All(char.IsDigit) && part2.All(char.IsDigit))
        {
            string prefix = code1.Substring(0, prefixLen);
            string suffix = code1.Substring(len1 - suffixLen);
            return prefix + "{n}" + suffix;
        }

        return null;
    }

    private static void AddPatternsToExcel(string excelPath, string sheetName, List<string> patterns)
    {
        if (patterns == null || patterns.Count == 0) return;
        try
        {
            object excel = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
            object workbooks = ExcelGet(excel, "Workbooks");
            object workbook = ExcelCall(workbooks, "Open", excelPath);
            object worksheets = ExcelGet(excel, "Worksheets");
            object worksheet = null;

            foreach (object sheet in (System.Collections.IEnumerable)worksheets)
            {
                string name = SafeText(ExcelGet(sheet, "Name"));
                if (name == sheetName) { worksheet = sheet; break; }
            }

            if (worksheet == null)
            {
                ExcelCall(workbooks, "Close", false);
                ExcelCall(excel, "Quit");
                return;
            }

            // Find last used row
            object usedRange = ExcelGet(worksheet, "UsedRange");
            int rows = (int)ExcelGet(usedRange, "Rows.Count");
            int nextRow = rows + 2;

            // Add patterns
            foreach (string pattern in patterns)
            {
                if (string.IsNullOrWhiteSpace(pattern)) continue;

                object cellA = ExcelCall(worksheet, "Cells", nextRow, 1);
                ExcelSet(cellA, "Value", pattern);

                object cellB = ExcelCall(worksheet, "Cells", nextRow, 2);
                ExcelSet(cellB, "Value", "[Add description]");

                nextRow++;
            }

            ExcelCall(workbook, "Save");
            ExcelCall(workbooks, "Close", false);
            ExcelCall(excel, "Quit");
        }
        catch (Exception ex)
        {
            MessageBox.Show("Error adding patterns to Excel: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private static string NormalizeCode(string code)
    {
        if (string.IsNullOrWhiteSpace(code)) return string.Empty;
        string s = code.Trim();
        if (s.StartsWith("++")) s = s.Substring(2);
        else if (s.StartsWith("+")) s = s.Substring(1);
        else if (s.StartsWith("=")) s = s.Substring(1);
        else if (s.StartsWith("&")) s = s.Substring(1);
        return s.Trim();
    }
    #endregion

    #region Location helpers
    private static string SafeText(object value) { return value == null ? string.Empty : value.ToString().Trim(); }

    private static string GetProjectName(object project) { return SafeText(GetPropertyValue(project, "ProjectName")); }

    private static string GetProjectPath(object project)
    {
        return SafeText(GetPropertyValue(project, "ProjectPath"));
    }

    private static string GetExcelPathFromProject(object project)
    {
        // Try to find StructureDescriptions.xlsx in the same directory as the project
        if (project == null) return null;
        try
        {
            string projectPath = GetProjectPath(project);
            if (!string.IsNullOrWhiteSpace(projectPath))
            {
                string projectDir = Path.GetDirectoryName(projectPath);
                string excelPath = Path.Combine(projectDir, "StructureDescriptions.xlsx");
                if (File.Exists(excelPath)) return excelPath;

                // Try common locations
                string scriptsPath = Path.Combine(projectDir, "..", "..", "scripts", "StructureDescriptions.xlsx");
                if (File.Exists(scriptsPath)) return Path.GetFullPath(scriptsPath);
            }
        }
        catch { }

        // Last resort: search for it in typical EPLAN paths
        string[] searchPaths = new[]
        {
            @"C:\Users\mark.spratt\source\repos\Eplan_2026_AI_MCP_scripts\scripts\StructureDescriptions.xlsx",
            @"C:\temp\StructureDescriptions.xlsx"
        };

        foreach (string path in searchPaths)
        {
            if (File.Exists(path)) return path;
        }

        return null;
    }

    private static List<LocatedObject> GetLocationObjects(object project)
    {
        var empty = new List<LocatedObject>();
        if (project == null) return empty;
        Type projectType = project.GetType();
        Type hierarchyType = projectType.GetNestedType("Hierarchy", BindingFlags.Public);
        if (hierarchyType == null) return empty;
        MethodInfo method = FindMethod(projectType, "GetLocationObjects", new[] { hierarchyType });
        if (method == null) return empty;

        // Collect from all available hierarchy buckets (Location / Installation / Function / etc.)
        // so all structure identifier sections can be validated when exposed by the API.
        var orderedKeys = new List<string>();
        var byKey = new Dictionary<string, LocatedObject>(StringComparer.OrdinalIgnoreCase);

        string[] hierarchyNames;
        try { hierarchyNames = Enum.GetNames(hierarchyType); }
        catch { hierarchyNames = new[] { "Location" }; }

        System.Diagnostics.Debug.WriteLine("[DIAG] GetLocationObjects: Enum.GetNames returned: " + string.Join(", ", hierarchyNames));

        foreach (string hierarchyName in hierarchyNames)
        {
            object hierarchyValue;
            try { hierarchyValue = Enum.Parse(hierarchyType, hierarchyName, true); }
            catch { continue; }

            object res;
            try { res = method.Invoke(project, new[] { hierarchyValue }); }
            catch { continue; }

            Array arr = res as Array;
            int count = (arr != null) ? arr.Length : 0;
            System.Diagnostics.Debug.WriteLine("[DIAG] Hierarchy '" + hierarchyName + "' returned " + count + " objects");

            if (arr == null || arr.Length == 0) continue;

            int addedCount = 0;
            foreach (object item in arr)
            {
                if (item == null) continue;
                string key = GetLocationObjectKey(item);
                string st = MapHierarchyToStructureType(hierarchyName);
                if (string.IsNullOrWhiteSpace(st)) continue;

                LocatedObject existing;
                if (byKey.TryGetValue(key, out existing))
                {
                    if (string.IsNullOrWhiteSpace(existing.StructureType))
                    {
                        byKey[key] = new LocatedObject(existing.LocationObject, st);
                        System.Diagnostics.Debug.WriteLine("[DIAG]   Reassigned: " + key + " from " + existing.StructureType + " to " + st);
                    }
                }
                else
                {
                    byKey[key] = new LocatedObject(item, st);
                    orderedKeys.Add(key);
                    addedCount++;
                    System.Diagnostics.Debug.WriteLine("[DIAG]   Added: " + key + " as type " + st);
                }
            }
            System.Diagnostics.Debug.WriteLine("[DIAG] '" + hierarchyName + "': added " + addedCount + " new objects");
        }

        System.Diagnostics.Debug.WriteLine("[DIAG] GetLocationObjects: Total " + byKey.Count + " objects collected");
        var byTypeSummary = new Dictionary<string, int>();
        foreach (var kvp in byKey)
        {
            string typ = kvp.Value.StructureType ?? "+";
            if (!byTypeSummary.ContainsKey(typ)) byTypeSummary[typ] = 0;
            byTypeSummary[typ]++;
        }
        System.Diagnostics.Debug.WriteLine("[DIAG] Summary by type: " + string.Join(", ", byTypeSummary.Select(kvp => kvp.Key + "=" + kvp.Value)));


        return orderedKeys
            .Where(k => byKey.ContainsKey(k))
            .Select(k => byKey[k])
            .ToList();
    }

    private static string GetLocationObjectKey(object item)
    {
        if (item == null) return string.Empty;
        return RuntimeHelpers.GetHashCode(item).ToString();
    }

    private static string MapHierarchyToStructureType(string hierarchyName)
    {
        // CRITICAL: These are the ACTUAL enum names from Project.Hierarchy in EPLAN 2026
        // Maps to our 4 tabs: "=", "++", "+", "&"
        string h = (hierarchyName ?? string.Empty).Trim();
        if (string.IsNullOrWhiteSpace(h)) return "+";

        // Direct enum name matching (EPLAN 2026 Project.Hierarchy enum values)
        // Functional (0) - Functional assignment - map to "=" (high level)
        if (h.Equals("Functional", StringComparison.OrdinalIgnoreCase)) return "=";
        
        // Plant (1) - Higher-level function - map to "="
        if (h.Equals("Plant", StringComparison.OrdinalIgnoreCase)) return "=";
        
        // Place (2) - Installation site - map to "++"
        if (h.Equals("Place", StringComparison.OrdinalIgnoreCase)) return "++";
        
        // Location (3) - Mounting location - map to "+"
        if (h.Equals("Location", StringComparison.OrdinalIgnoreCase)) return "+";
        
        // Installation (4) - Higher level function number - map to "++"
        if (h.Equals("Installation", StringComparison.OrdinalIgnoreCase)) return "++";
        
        // Document (5) - Document type - map to "&"
        if (h.Equals("Document", StringComparison.OrdinalIgnoreCase)) return "&";
        
        // UserDef (6) - User-defined is intentionally excluded from the 4-tab workflow
        if (h.Equals("UserDef", StringComparison.OrdinalIgnoreCase)) return string.Empty;
        
        // Product (7) - Product is intentionally excluded from the 4-tab workflow
        if (h.Equals("Product", StringComparison.OrdinalIgnoreCase)) return string.Empty;

        // No fallback to avoid accidental misclassification.
        return string.Empty;
    }

    private static string ExtractCodeForStructureTypeOnly(string rawName, string fullNameWithPrefix, string structureType)
    {
        if (string.IsNullOrWhiteSpace(structureType)) return string.Empty;

        string code;
        if (TryExtractCodeForStructureType(fullNameWithPrefix, structureType, out code))
            return code;

        if (TryExtractCodeForStructureType(rawName, structureType, out code))
            return code;

        return NormalizeCode(rawName);
    }

    private static string GetBestPrefixedIdentifier(object location)
    {
        if (location == null) return string.Empty;

        // Prefer properties that already include explicit structure prefixes (=, ++, +, &).
        string[] props =
        {
            "LOCATION_FULLNAME_WITHPREFIX",
            "DESIGNATION_FULLLOCATION_WITHPREFIX",
            "DESIGNATION_FULLLOCATION",
            "DESIGNATION_FULLPLANT_WITHPREFIX",
            "DESIGNATION_FULLPLANT",
            "DESIGNATION_FULLFUNCTION_WITHPREFIX",
            "DESIGNATION_FULLFUNCTION",
            "DESIGNATION_FULLFUNCTIONALASSIGNMENT_WITHPREFIX",
            "DESIGNATION_FULLFUNCTIONALASSIGNMENT",
            "DESIGNATION_FULLPLACEOFINSTALLATION_WITHPREFIX",
            "DESIGNATION_FULLPLACEOFINSTALLATION",
            "DESIGNATION_FULLINSTALLATION_WITHPREFIX",
            "DESIGNATION_FULLINSTALLATION",
            "DESIGNATION_FULLINSTALLATIONLOCATION_WITHPREFIX",
            "DESIGNATION_FULLINSTALLATIONLOCATION",
            "DESIGNATION_FULLDOCTYPE_WITHPREFIX",
            "DESIGNATION_FULLDOCTYPE",
            "DESIGNATION_FULLDOCUMENTTYPE_WITHPREFIX",
            "DESIGNATION_FULLDOCUMENTTYPE",
            "DESIGNATION_DOCTYPE_WITHPREFIX",
            "DESIGNATION_DOCTYPE"
        };

        foreach (string p in props)
        {
            string v = GetLocationProperty(location, p);
            string parsedType;
            string parsedCode;
            if (TryParsePrefixedIdentifier(v, out parsedType, out parsedCode)) return v;
        }

        // Fall back to first non-empty full designation if no explicit prefix could be parsed.
        foreach (string p in props)
        {
            string v = GetLocationProperty(location, p);
            if (!string.IsNullOrWhiteSpace(v)) return v;
        }

        return string.Empty;
    }

    private static string GetLocationName(object location) { return SafeText(GetPropertyValue(location, "Name")); }

    private static string GetLocationProperty(object location, string propertyName)
    {
        // Some location metadata is exposed directly on the location object, not only via Properties.
            string direct = ConvertPropertyValueToText(GetPropertyValue(location, propertyName));
        if (!string.IsNullOrWhiteSpace(direct)) return direct;

        object properties = GetPropertyValue(location, "Properties");
        if (!PropertyExistsByIdentName(properties, propertyName)) return string.Empty;
            return ConvertPropertyValueToText(GetPropertyValue(properties, propertyName));
    }

    private static string ConvertPropertyValueToText(object value)
    {
        if (value == null) return string.Empty;

        string direct = SafeText(value);
        if (!string.IsNullOrWhiteSpace(direct))
        {
            // Keep direct localized values (e.g. en_US@Text;) untouched for caller decoding.
            if (direct.Contains("@") || direct.Length > 1) return direct;
        }

        // Try common PropertyValue.Value wrapper.
        object inner = GetPropertyValue(value, "Value");
        if (inner != null && !ReferenceEquals(inner, value))
        {
            string innerText = ConvertPropertyValueToText(inner);
            if (!string.IsNullOrWhiteSpace(innerText)) return innerText;
        }

        // Try MultiLangString conversion path used by EPLAN property wrappers.
        MethodInfo toMls = FindMethod(value.GetType(), "ToMultiLangString", Type.EmptyTypes);
        if (toMls != null)
        {
            try
            {
                object mls = toMls.Invoke(value, new object[0]);
                if (mls != null)
                {
                    string mlsText = SafeText(mls);
                    if (!string.IsNullOrWhiteSpace(mlsText)) return mlsText;

                    MethodInfo getAsString = FindMethod(mls.GetType(), "GetAsString", Type.EmptyTypes);
                    if (getAsString != null)
                    {
                        object s = getAsString.Invoke(mls, new object[0]);
                        string ss = SafeText(s);
                        if (!string.IsNullOrWhiteSpace(ss)) return ss;
                    }
                }
            }
            catch { }
        }

        return direct;
    }

    private static string InferStructureTypeForLocation(object location, string rawName, string fallback)
    {
        string raw = NormalizeCode(rawName);
        if (location == null || string.IsNullOrWhiteSpace(raw))
            return string.IsNullOrWhiteSpace(fallback) ? "+" : fallback;

        string type;
        string code;

        // Try type-specific full designation fields first, so ++ and + with same code remain distinct.
        if (TryExtractByProperties(location,
            new[] { "DESIGNATION_FULLPLACEOFINSTALLATION_WITHPREFIX", "DESIGNATION_FULLPLACEOFINSTALLATION", "DESIGNATION_FULLINSTALLATIONLOCATION_WITHPREFIX", "DESIGNATION_FULLINSTALLATIONLOCATION" },
            "++", raw, out type, out code)) return type;

        if (TryExtractByProperties(location,
            new[] { "DESIGNATION_FULLLOCATION_WITHPREFIX", "DESIGNATION_FULLLOCATION", "LOCATION_FULLNAME_WITHPREFIX" },
            "+", raw, out type, out code)) return type;

        if (TryExtractByProperties(location,
            new[] { "DESIGNATION_FULLFUNCTIONALASSIGNMENT_WITHPREFIX", "DESIGNATION_FULLFUNCTIONALASSIGNMENT", "DESIGNATION_FULLPLANT_WITHPREFIX", "DESIGNATION_FULLPLANT" },
            "=", raw, out type, out code)) return type;

        if (TryExtractByProperties(location,
            new[] { "DESIGNATION_FULLDOCTYPE_WITHPREFIX", "DESIGNATION_FULLDOCTYPE", "DESIGNATION_FULLDOCUMENTTYPE_WITHPREFIX", "DESIGNATION_FULLDOCUMENTTYPE", "DESIGNATION_DOCTYPE_WITHPREFIX", "DESIGNATION_DOCTYPE" },
            "&", raw, out type, out code)) return type;

        // Last chance: parse any full identifier and tie-break using fallback.
        string full = GetBestPrefixedIdentifier(location);
        if (TryParseIdentifierByRawNameMatch(full, rawName, fallback, out type, out code)) return type;

        return string.IsNullOrWhiteSpace(fallback) ? "+" : fallback;
    }

    private static bool TryExtractByProperties(object location, string[] properties, string structureType, string normalizedRaw, out string type, out string code)
    {
        type = string.Empty;
        code = string.Empty;
        if (location == null || properties == null || string.IsNullOrWhiteSpace(structureType) || string.IsNullOrWhiteSpace(normalizedRaw)) return false;

        foreach (string propertyName in properties)
        {
            string text = GetLocationProperty(location, propertyName);
            string c;
            if (!TryExtractCodeForStructureType(text, structureType, out c)) continue;
            if (!string.Equals(NormalizeCode(c), normalizedRaw, StringComparison.OrdinalIgnoreCase)) continue;
            type = structureType;
            code = c;
            return true;
        }

        return false;
    }

    private static List<string> GetAvailableDescriptionProperties(object location)
    {
        var available = new List<string>();
        if (location == null) return available;
        try
        {
            object properties = GetPropertyValue(location, "Properties");
            if (properties == null) return available;

            // Try known property name patterns
            string[] candidates = new[]
            {
                "LOCATION_DESCRIPTION", "LOCATION_DESCRIPTION_2", "LOCATION_DESCRIPTION_3",
                "FUNCTIONAL_ASSIGNMENT_DESCRIPTION", "FUNCTIONAL_DESCRIPTION", "FUNCTION_DESCRIPTION",
                "INSTALLATION_LOCATION_DESCRIPTION", "INSTALLATION_LOCATION_DESCRIPTION_2", "INSTALLATION_DESCRIPTION",
                "DOCUMENT_TYPE_DESCRIPTION", "DOCUMENT_DESCRIPTION", "TYPE_DESCRIPTION",
                "DESIGNATION", "NAME", "DESCRIPTION"
            };

            foreach (string candidate in candidates)
            {
                if (PropertyExistsByIdentName(properties, candidate))
                {
                    string value = SafeText(GetPropertyValue(properties, candidate));
                    if (!string.IsNullOrWhiteSpace(value))
                        available.Add(candidate + " = " + value);
                }
            }
        }
        catch { }
        return available;
    }

    private static string GetEffectiveLocationDescription(object location, string code, string structureType, Dictionary<string, string> fnMap, Dictionary<string, string> typeAwareMap)
    {
        // Try structure-type-specific property names first.
        string[] candidates = GetDescriptionPropertyNames(structureType);
        foreach (string prop in candidates)
        {
            string value = GetLocationProperty(location, prop);
            if (!string.IsNullOrWhiteSpace(value)) return DecodeLocalizedValue(value, PREFERRED_LOCALE);
        }

        // Strict typed fallback from project objects (page/function properties): key is structureType + normalized code.
        if (typeAwareMap != null && !string.IsNullOrWhiteSpace(code) && !string.IsNullOrWhiteSpace(structureType))
        {
            string typed;
            string key = structureType + NormalizeCode(code);
            if (typeAwareMap.TryGetValue(key, out typed) && !string.IsNullOrWhiteSpace(typed))
                return typed;
        }

        // No cross-hierarchy fallback to avoid pulling descriptions from unrelated structure types.
        return string.Empty;
    }

    private static Dictionary<string, string> BuildTypedDescriptionMapFromProject(object project)
    {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (project == null) return map;

        object pagesObj = GetPropertyValue(project, "Pages");
        Array pages = pagesObj as Array;
        if (pages == null || pages.Length == 0) return map;

        foreach (object page in pages)
        {
            object pageProps = GetPropertyValue(page, "Properties");
            if (pageProps != null)
            {
                // Document (&)
                TryMapTypedDesignationDescription(map, pageProps, "&", "DESIGNATION_DOCTYPE", "DESIGNATION_DOCTYPE_DESCR");
                TryMapTypedDesignationDescription(map, pageProps, "&", "DESIGNATION_FULLDOCTYPE", "DESIGNATION_FULLDOCTYPE_DESCR");

                // High level (=)
                TryMapTypedDesignationDescription(map, pageProps, "=", "DESIGNATION_PLANT", "DESIGNATION_PLANT_DESCR");
                TryMapTypedDesignationDescription(map, pageProps, "=", "DESIGNATION_FUNCTIONALASSIGNMENT", "DESIGNATION_FUNCTIONALASSIGNMENT_DESCR");

                // Installation (++ )
                TryMapTypedDesignationDescription(map, pageProps, "++", "DESIGNATION_PLACEOFINSTALLATION", "DESIGNATION_PLACEOFINSTALLATION_DESCR");

                // Mounting (+)
                TryMapTypedDesignationDescription(map, pageProps, "+", "DESIGNATION_LOCATION", "DESIGNATION_LOCATION_DESCR");
            }

            object funcsObj = GetPropertyValue(page, "Functions");
            Array functions = funcsObj as Array;
            if (functions == null || functions.Length == 0) continue;

            foreach (object func in functions)
            {
                object props = GetPropertyValue(func, "Properties");
                if (props == null) continue;

                // Mounting (+)
                TryMapTypedDesignationDescription(map, props, "+", "DESIGNATION_LOCATION", "DESIGNATION_LOCATION_DESCR");
                for (int i = 1; i <= 9; i++)
                    TryMapTypedDesignationDescription(map, props, "+", "DESIGNATION_SUBLOCATION" + i, "DESIGNATION_SUBLOCATION" + i + "_DESCR");

                // Installation (++ )
                TryMapTypedDesignationDescription(map, props, "++", "DESIGNATION_PLACEOFINSTALLATION", "DESIGNATION_PLACEOFINSTALLATION_DESCR");
                for (int i = 1; i <= 9; i++)
                    TryMapTypedDesignationDescription(map, props, "++", "DESIGNATION_SUBPLACEOFINSTALLATION" + i, "DESIGNATION_SUBPLACEOFINSTALLATION" + i + "_DESCR");

                // High level (=)
                TryMapTypedDesignationDescription(map, props, "=", "DESIGNATION_PLANT", "DESIGNATION_PLANT_DESCR");
                TryMapTypedDesignationDescription(map, props, "=", "DESIGNATION_FUNCTIONALASSIGNMENT", "DESIGNATION_FUNCTIONALASSIGNMENT_DESCR");

                // Document (&)
                TryMapTypedDesignationDescription(map, props, "&", "DESIGNATION_DOCTYPE", "DESIGNATION_DOCTYPE_DESCR");
            }
        }

        return map;
    }

    private static void TryMapTypedDesignationDescription(Dictionary<string, string> map, object properties, string structureType, string codeField, string descrField)
    {
        if (map == null || properties == null || string.IsNullOrWhiteSpace(structureType)) return;

        string code = NormalizeCode(SafeText(GetPropertyValue(properties, codeField)));
        if (string.IsNullOrWhiteSpace(code)) return;

        string desc = DecodeLocalizedValue(SafeText(GetPropertyValue(properties, descrField)), PREFERRED_LOCALE);
        if (string.IsNullOrWhiteSpace(desc)) return;

        string key = structureType + code;
        string existing;
        if (!map.TryGetValue(key, out existing) || desc.Length > existing.Length)
            map[key] = desc;
    }

    private static string[] GetDescriptionPropertyNames(string structureType)
    {
        // Return property name candidates based on structure type.
        // Most common first so the fastest match wins.
        if (structureType == "++")
            {
                // Place/Installation hierarchy description properties (DESIGNATION_PLACEOFINSTALLATION_DESCR)
                return new[]
                {
                    "DESIGNATION_PLACEOFINSTALLATION_DESCR",           // Main installation site description
                    "DESIGNATION_FULLPLACEOFINSTALLATION_DESCR",       // Full installation site description
                    "DESIGNATION_SUBPLACEOFINSTALLATION1_DESCR",
                    "DESIGNATION_SUBPLACEOFINSTALLATION2_DESCR",
                    "DESIGNATION_SUBPLACEOFINSTALLATION3_DESCR",
                    "DESIGNATION_SUBPLACEOFINSTALLATION4_DESCR",
                    "DESIGNATION_SUBPLACEOFINSTALLATION5_DESCR",
                    "DESIGNATION_SUBPLACEOFINSTALLATION6_DESCR",
                    "DESIGNATION_SUBPLACEOFINSTALLATION7_DESCR",
                    "DESIGNATION_SUBPLACEOFINSTALLATION8_DESCR"
                };
            }
        else if (structureType == "=")
            {
                // Plant/Functional hierarchy description properties (DESIGNATION_PLANT_DESCR)
                return new[]
                {
                    "DESIGNATION_PLANT_DESCR",                         // Main plant/function designation description
                    "DESIGNATION_FULLPLANT_DESCR",                     // Full plant description
                    "DESIGNATION_FUNCTIONALASSIGNMENT_DESCR",          // Functional assignment description
                    "DESIGNATION_FULLFUNCTIONALASSIGNMENT_DESCR",      // Full functional assignment description
                    "LOCATION_DESCRIPTION",                            // Some projects store structure text here
                    "LOCATION_DESCRIPTION_2"
                };
            }
        else if (structureType == "&")
            {
                // Document/DOCTYPE hierarchy description properties
                return new[]
                {
                    "DESIGNATION_DOCTYPE_DESCR",                       // Document type description
                    "DESIGNATION_FULLDOCTYPE_DESCR",                   // Full document type description
                    "DESIGNATION_DOCUMENTTYPE_DESCR",
                    "DESIGNATION_FULLDOCUMENTTYPE_DESCR",
                    "LOCATION_DESCRIPTION",                            // Some projects store document text here
                    "LOCATION_DESCRIPTION_2"
                };
            }
        else
            {
                // Location (+) hierarchy description properties (LOCATION_DESCRIPTION)
                // This is the DEFAULT and most common - uses LOCATION_DESCRIPTION on LocationPropertyList
                return new[]
                {
                    "LOCATION_DESCRIPTION",                            // Primary structure description
                    "LOCATION_DESCRIPTION_2",                          // Structure description 2
                    "LOCATION_DESCRIPTION_3",                          // Structure description 3
                    "LOCATION_DESCRIPTION_SUPPLEMENTARYFIELD",         // Supplementary field
                    "DESIGNATION_LOCATION_DESCR",                      // Designation description (fallback)
                    "DESIGNATION_FULLLOCATION_DESCR",
                    "DESIGNATION_SUBLOCATION1_DESCR",
                    "DESIGNATION_SUBLOCATION2_DESCR",
                    "DESIGNATION_SUBLOCATION3_DESCR"
                };
            }
    }

    private static string[] GetWritableDescriptionPropertyNames(string structureType)
    {
        // Ordered by preferred then fallback write targets.
            // CRITICAL: Each hierarchy type has different writable properties on LocationPropertyList
            // Do NOT mix them up - Place/Installation must use DESIGNATION_PLACEOFINSTALLATION_DESCR, etc.
        
        if (structureType == "++")
                return new[] { "DESIGNATION_PLACEOFINSTALLATION_DESCR", "DESIGNATION_FULLPLACEOFINSTALLATION_DESCR", "DESIGNATION_SUBPLACEOFINSTALLATION1_DESCR" };
        if (structureType == "=")
            return new[] { "DESIGNATION_PLANT_DESCR", "DESIGNATION_FULLPLANT_DESCR", "DESIGNATION_FUNCTIONALASSIGNMENT_DESCR", "DESIGNATION_FULLFUNCTIONALASSIGNMENT_DESCR", "LOCATION_DESCRIPTION", "LOCATION_DESCRIPTION_2" };
        if (structureType == "&")
            return new[] { "DESIGNATION_DOCTYPE_DESCR", "DESIGNATION_FULLDOCTYPE_DESCR", "DESIGNATION_DOCUMENTTYPE_DESCR", "DESIGNATION_FULLDOCUMENTTYPE_DESCR", "LOCATION_DESCRIPTION", "LOCATION_DESCRIPTION_2" };
            return new[] { "LOCATION_DESCRIPTION", "LOCATION_DESCRIPTION_2", "LOCATION_DESCRIPTION_3", "DESIGNATION_LOCATION_DESCR", "DESIGNATION_FULLLOCATION_DESCR" };
    }

    private static Dictionary<string, string> BuildFunctionDescriptionMap(object project)
    {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (project == null) return map;
        object pagesObj = GetPropertyValue(project, "Pages");
        Array pages = pagesObj as Array;
        if (pages == null || pages.Length == 0) return map;
        foreach (object page in pages)
        {
            object pageProps = GetPropertyValue(page, "Properties");
            if (pageProps != null)
            {
                // Page-level mappings help for document type and high-level records not present in function props.
                TryMapDesignationDescription(map, pageProps, "DESIGNATION_DOCTYPE", "DESIGNATION_DOCTYPE_DESCR");
                TryMapDesignationDescription(map, pageProps, "DESIGNATION_PLANT", "DESIGNATION_PLANT_DESCR");
                TryMapDesignationDescription(map, pageProps, "DESIGNATION_FUNCTIONALASSIGNMENT", "DESIGNATION_FUNCTIONALASSIGNMENT_DESCR");
                TryMapDesignationDescription(map, pageProps, "DESIGNATION_PLACEOFINSTALLATION", "DESIGNATION_PLACEOFINSTALLATION_DESCR");
                TryMapDesignationDescription(map, pageProps, "DESIGNATION_LOCATION", "DESIGNATION_LOCATION_DESCR");
            }

            object funcsObj = GetPropertyValue(page, "Functions");
            Array functions = funcsObj as Array;
            if (functions == null || functions.Length == 0) continue;
            foreach (object func in functions)
            {
                object props = GetPropertyValue(func, "Properties");
                if (props == null) continue;

                // Location (+)
                TryMapDesignationDescription(map, props, "DESIGNATION_LOCATION", "DESIGNATION_LOCATION_DESCR");
                for (int i = 1; i <= 9; i++)
                    TryMapDesignationDescription(map, props, "DESIGNATION_SUBLOCATION" + i, "DESIGNATION_SUBLOCATION" + i + "_DESCR");

                // Installation location (++)
                TryMapDesignationDescription(map, props, "DESIGNATION_PLACEOFINSTALLATION", "DESIGNATION_PLACEOFINSTALLATION_DESCR");
                for (int i = 1; i <= 9; i++)
                    TryMapDesignationDescription(map, props, "DESIGNATION_SUBPLACEOFINSTALLATION" + i, "DESIGNATION_SUBPLACEOFINSTALLATION" + i + "_DESCR");

                // Function (=)
                TryMapDesignationDescription(map, props, "DESIGNATION_PLANT", "DESIGNATION_PLANT_DESCR");
                TryMapDesignationDescription(map, props, "DESIGNATION_FUNCTIONALASSIGNMENT", "DESIGNATION_FUNCTIONALASSIGNMENT_DESCR");

                // Document type (&)
                TryMapDesignationDescription(map, props, "DESIGNATION_DOCTYPE", "DESIGNATION_DOCTYPE_DESCR");
            }
        }
        return map;
    }

    private static void TryMapDesignationDescription(Dictionary<string, string> map, object properties, string codeField, string descrField)
    {
        if (map == null || properties == null) return;
        string code = NormalizeCode(SafeText(GetPropertyValue(properties, codeField)));
        if (string.IsNullOrWhiteSpace(code)) return;
        string desc = DecodeLocalizedValue(SafeText(GetPropertyValue(properties, descrField)), PREFERRED_LOCALE);
        if (string.IsNullOrWhiteSpace(desc)) return;
        string existing;
        if (!map.TryGetValue(code, out existing) || desc.Length > existing.Length) map[code] = desc;
    }

    private static string GetDescriptionFromCrossReferencedObjects(object location)
    {
        object crossReferenced = GetPropertyValue(location, "CrossReferencedObjectsAll");
        Array objects = crossReferenced as Array;
        if (objects == null || objects.Length == 0) return string.Empty;
        string[] candidates = { "DESIGNATION_LOCATION_DESCR", "DESIGNATION_FULLLOCATION_DESCR",
            "DESIGNATION_PLACEOFINSTALLATION_DESCR", "DESIGNATION_FULLPLACEOFINSTALLATION_DESCR",
            "DESIGNATION_FUNCTIONALASSIGNMENT_DESCR", "DESIGNATION_FULLFUNCTIONALASSIGNMENT_DESCR",
            "DESIGNATION_PLANT_DESCR", "DESIGNATION_FULLPLANT_DESCR",
            "DESIGNATION_DOCTYPE_DESCR", "DESIGNATION_FULLDOCTYPE_DESCR",
            "DESIGNATION_SUBLOCATION1_DESCR","DESIGNATION_SUBLOCATION2_DESCR","DESIGNATION_SUBLOCATION3_DESCR",
            "DESIGNATION_SUBPLACEOFINSTALLATION1_DESCR","DESIGNATION_SUBPLACEOFINSTALLATION2_DESCR","DESIGNATION_SUBPLACEOFINSTALLATION3_DESCR",
            "DESIGNATION_SUBLOCATION4_DESCR","DESIGNATION_SUBLOCATION5_DESCR","DESIGNATION_SUBLOCATION6_DESCR",
            "DESIGNATION_SUBLOCATION7_DESCR","DESIGNATION_SUBLOCATION8_DESCR","DESIGNATION_SUBLOCATION9_DESCR",
            "DESIGNATION_SUBPLACEOFINSTALLATION4_DESCR","DESIGNATION_SUBPLACEOFINSTALLATION5_DESCR","DESIGNATION_SUBPLACEOFINSTALLATION6_DESCR",
            "DESIGNATION_SUBPLACEOFINSTALLATION7_DESCR","DESIGNATION_SUBPLACEOFINSTALLATION8_DESCR","DESIGNATION_SUBPLACEOFINSTALLATION9_DESCR" };
        foreach (object obj in objects)
        {
            object properties = GetPropertyValue(obj, "Properties");
            if (properties == null) continue;
            foreach (string prop in candidates)
            {
                string value = DecodeLocalizedValue(SafeText(GetPropertyValue(properties, prop)), PREFERRED_LOCALE);
                if (!string.IsNullOrWhiteSpace(value)) return value;
            }
        }
        return string.Empty;
    }

    private static Dictionary<string, string> BuildTypeAwareLocationDescriptionMap(List<LocatedObject> locations)
    {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (locations == null || locations.Count == 0) return map;

        foreach (LocatedObject located in locations)
        {
            object location = located.LocationObject;
            if (location == null) continue;

            string rawName = GetLocationName(location);
            if (string.IsNullOrWhiteSpace(rawName)) continue;

            string fullWithPrefix = GetBestPrefixedIdentifier(location);
            string structureType;
            string code = ExtractStructureTypeAndCode(rawName, fullWithPrefix, located.StructureType, out structureType);
            if (string.IsNullOrWhiteSpace(code)) continue;

            string desc = string.Empty;
            foreach (string prop in GetDescriptionPropertyNames(structureType))
            {
                string v = GetLocationProperty(location, prop);
                if (string.IsNullOrWhiteSpace(v)) continue;
                desc = DecodeLocalizedValue(v, PREFERRED_LOCALE);
                if (!string.IsNullOrWhiteSpace(desc)) break;
            }

            if (string.IsNullOrWhiteSpace(desc))
                desc = GetDescriptionFromCrossReferencedObjects(location);

            if (string.IsNullOrWhiteSpace(desc)) continue;

            string key = structureType + code;
            string existing;
            if (!map.TryGetValue(key, out existing) || desc.Length > existing.Length)
                map[key] = desc;
        }

        return map;
    }
    #endregion

    #region Apply logic

    private static ApplyRunResult ApplyStructureDescriptions(object project, List<LocatedObject> locations,
        Dictionary<string, string> fnMap,
        Dictionary<string, string> typeAwareMap,
        Dictionary<string, KeyValuePair<string, Dictionary<string, string>>> selectedByCode)
    {
        var result = new ApplyRunResult();
        if (project == null || locations == null || selectedByCode == null || selectedByCode.Count == 0) return result;

        var locationByCode = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        foreach (LocatedObject located in locations)
        {
            object loc = located.LocationObject;
            if (loc == null) continue;
            if (string.IsNullOrWhiteSpace(located.StructureType)) continue;
            if (!STRUCTURE_TYPES.Contains(located.StructureType)) continue;
            string rawName = GetLocationName(loc);
            string fullWithPrefix = GetBestPrefixedIdentifier(loc);
            string resolvedType = located.StructureType;
            string c = ExtractCodeForStructureTypeOnly(rawName, fullWithPrefix, resolvedType);
            if (string.IsNullOrWhiteSpace(c)) continue;
            string key = resolvedType + c;
            if (!locationByCode.ContainsKey(key)) locationByCode[key] = loc;
        }

        object lockingStep = null;
        try
        {
            Type lsType = FindTypeInLoadedAssemblies("Eplan.EplApi.DataModel.LockingStep");
            if (lsType != null) lockingStep = Activator.CreateInstance(lsType);
        }
        catch { }

        try
        {
            foreach (var entry in selectedByCode)
            {
                string prefixedCode = entry.Key;
                string structureType;
                string code;
                if (!TryParsePrefixedIdentifier(prefixedCode, out structureType, out code))
                {
                    result.Errors++;
                    result.StatusByCode[prefixedCode] = "Error: invalid identifier";
                    continue;
                }
                string expected = entry.Value.Key;
                Dictionary<string, string> allTranslations = entry.Value.Value;
                result.Selected++;

                object location;
                string locationKey = structureType + code;
                if (!locationByCode.TryGetValue(locationKey, out location))
                {
                    result.Errors++;
                    result.StatusByCode[prefixedCode] = "Error: location not found";
                    continue;
                }

                if (string.IsNullOrWhiteSpace(expected))
                {
                    result.Skipped++;
                    result.StatusByCode[prefixedCode] = "Skipped: no expected description";
                    continue;
                }

                result.Attempted++;
                try
                {
                    string current = GetEffectiveLocationDescription(location, code, structureType, fnMap, typeAwareMap);
                    result.CurrentByCode[prefixedCode] = current;

                    if (string.Equals(current, expected, StringComparison.OrdinalIgnoreCase))
                    {
                        result.AlreadyCorrect++;
                        result.StatusByCode[prefixedCode] = "Already correct";
                        continue;
                    }

                    string lockError;
                    if (!TryLockObject(location, out lockError))
                    {
                        result.Errors++;
                        result.StatusByCode[prefixedCode] = "Error: " + lockError;
                        continue;
                    }

                    bool changed = false;
                    string lastLocError = null;
                    if (allTranslations != null && allTranslations.Count > 0)
                    {
                        foreach (var locKv in allTranslations)
                        {
                            string locErr = SetLocationDescription(location, locKv.Value, locKv.Key, structureType);
                            if (locErr != null) lastLocError = locErr;
                            if (locErr == null) changed = true;
                        }
                    }
                    else
                    {
                        string locErr = SetLocationDescription(location, expected, PREFERRED_LOCALE, structureType);
                        if (locErr != null) lastLocError = locErr;
                        if (locErr == null) changed = true;
                    }

                    if (APPLY_UPDATE_FUNCTION_DESCRIPTIONS)
                    {
                        if (UpdateFunctionDescriptionsForCode(project, code, expected, PREFERRED_LOCALE)) changed = true;
                    }

                    if (changed)
                    {
                        result.Updated++;
                        result.StatusByCode[prefixedCode] = "Updated";
                        result.CurrentByCode[prefixedCode] = expected;
                    }
                    else
                    {
                        result.Errors++;
                        if (!string.IsNullOrWhiteSpace(lastLocError))
                            result.StatusByCode[prefixedCode] = "Error: " + lastLocError;
                        else
                            result.StatusByCode[prefixedCode] = "Error: no writable field changed";
                    }

                    // Keep UI responsive during large apply batches.
                    try { Application.DoEvents(); } catch { }
                }
                catch (Exception ex) { result.Errors++; result.StatusByCode[prefixedCode] = "Error: " + ex.Message; }
            }
        }
        finally
        {
            IDisposable disp = lockingStep as IDisposable;
            if (disp != null) try { disp.Dispose(); } catch { }
        }
        return result;
    }

    private static string SetLocationDescription(object locationObj, string text, string locale, string structureType)
    {
        if (locationObj == null) return "locationObj is null";
        try
        {
            object properties = GetPropertyValue(locationObj, "Properties");
            if (properties == null) return "Location.Properties is null";

            string[] propertyNames = GetWritableDescriptionPropertyNames(structureType);
            PropertyInfo clrProp = null;
            string propertyName = null;
            foreach (string candidate in propertyNames)
            {
                PropertyInfo pi = FindProperty(properties.GetType(), candidate, requireWritable: false);
                if (pi == null) continue;
                propertyName = candidate;
                clrProp = pi;
                break;
            }
            if (clrProp == null) return "No writable description CLR property for structure type " + structureType;

            object propValue = null;
            try { propValue = clrProp.GetValue(properties, null); }
            catch (Exception ex) { return "Read LOCATION_DESCRIPTION: " + ex.Message; }

            string mlsValue = locale + "@" + text + ";";

            if (propValue != null)
            {
                MethodInfo toMls = FindMethod(propValue.GetType(), "ToMultiLangString", Type.EmptyTypes);
                if (toMls != null)
                {
                    object mls = null;
                    try { mls = toMls.Invoke(propValue, new object[0]); } catch { }
                    if (mls != null && TrySetMlsLanguageString(mls, locale, text))
                    {
                        MethodInfo setMls = FindMethod(propValue.GetType(), "Set", new[] { mls.GetType() });
                        if (setMls != null)
                            try { setMls.Invoke(propValue, new object[] { mls }); return null; }
                            catch { }
                    }
                }
            }

            if (propValue != null)
            {
                MethodInfo setPVStr = FindMethod(propValue.GetType(), "Set", new[] { typeof(string) });
                if (setPVStr != null)
                    try { setPVStr.Invoke(propValue, new object[] { mlsValue }); return null; }
                    catch (Exception ex)
                    {
                        Exception inner = ex is TargetInvocationException && ex.InnerException != null ? ex.InnerException : ex;
                        return "PropertyValue.Set(String): " + inner.Message;
                    }
            }

            object fallbackMls = null;
            if (propValue != null)
            {
                MethodInfo toMls2 = FindMethod(propValue.GetType(), "ToMultiLangString", Type.EmptyTypes);
                if (toMls2 != null) try { fallbackMls = toMls2.Invoke(propValue, new object[0]); } catch { }
            }
            if (fallbackMls == null) fallbackMls = CreateFreshMls();
            if (fallbackMls == null) return "Could not obtain MultiLangString";

            MethodInfo setAsStr = FindMethod(fallbackMls.GetType(), "SetAsString", new[] { typeof(string) });
            if (setAsStr == null) return "No SetAsString on " + fallbackMls.GetType().Name;
            try { setAsStr.Invoke(fallbackMls, new object[] { mlsValue }); } catch (Exception ex) { return "SetAsString: " + ex.Message; }

            if (propValue != null)
            {
                MethodInfo setMls2 = FindMethod(propValue.GetType(), "Set", new[] { fallbackMls.GetType() });
                if (setMls2 != null) try { setMls2.Invoke(propValue, new object[] { fallbackMls }); } catch (Exception ex) { return "PropertyValue.Set(MLS): " + ex.Message; }
            }
            return null;
        }
        catch (Exception ex) { return "Unexpected: " + ex.Message; }
    }

    private static bool TrySetMlsLanguageString(object mls, string locale, string text)
    {
        if (mls == null) return false;
        try
        {
            Type langType = FindTypeInLoadedAssemblies("Eplan.EplApi.Base.ISOCode+Language");
            if (langType != null)
            {
                object language = null;
                ConstructorInfo ctor = langType.GetConstructor(new[] { typeof(string) });
                if (ctor != null) try { language = ctor.Invoke(new object[] { locale }); } catch { }
                if (language == null)
                {
                    MethodInfo parse = langType.GetMethod("Parse", BindingFlags.Public | BindingFlags.Static, null, new[] { typeof(string) }, null);
                    if (parse != null) try { language = parse.Invoke(null, new object[] { locale }); } catch { }
                }
                if (language != null)
                {
                    MethodInfo addStr = FindMethod(mls.GetType(), "AddString", new[] { langType, typeof(string) });
                    if (addStr != null) try { addStr.Invoke(mls, new object[] { language, text ?? string.Empty }); return true; } catch { }
                }
            }
        }
        catch { }

        MethodInfo setAsStr = FindMethod(mls.GetType(), "SetAsString", new[] { typeof(string) });
        if (setAsStr != null)
            try { setAsStr.Invoke(mls, new object[] { (locale ?? "en_US") + "@" + (text ?? string.Empty) + ";" }); return true; }
            catch { }
        return false;
    }

    private static bool SetDescriptionProperty(object properties, string propertyName, string text, string locale)
    {
        if (properties == null || string.IsNullOrEmpty(propertyName)) return false;
        if (!PropertyExistsByIdentName(properties, propertyName)) return false;
        PropertyInfo prop = FindProperty(properties.GetType(), propertyName, requireWritable: true);
        if (prop == null || !prop.CanWrite) return false;
        try
        {
            object propValue = prop.GetValue(properties, null);
            if (propValue != null)
            {
                object mls = null;
                PropertyInfo valProp = FindProperty(propValue.GetType(), "Value", requireWritable: false);
                if (valProp != null) mls = valProp.GetValue(propValue, null);
                if (mls == null) mls = propValue;
                if (TrySetMlsLocale(mls, locale, text)) { try { prop.SetValue(properties, propValue, null); } catch { } return true; }

                string currentRaw = propValue.ToString();
                string newRaw = BuildLocalizedValue(currentRaw, text, locale);
                if (!string.Equals(currentRaw, newRaw, StringComparison.Ordinal))
                {
                    ConstructorInfo ctor2 = propValue.GetType().GetConstructor(new[] { typeof(string) });
                    if (ctor2 != null) { prop.SetValue(properties, ctor2.Invoke(new object[] { newRaw }), null); return true; }
                }
            }
            return false;
        }
        catch { return false; }
    }

    private static bool TrySetMlsLocale(object mls, string locale, string text)
    {
        if (mls == null) return false;
        foreach (PropertyInfo indexer in mls.GetType().GetProperties(BindingFlags.Instance | BindingFlags.Public))
        {
            ParameterInfo[] idx = indexer.GetIndexParameters();
            if (idx.Length != 1 || idx[0].ParameterType != typeof(string) || !indexer.CanWrite) continue;
            try { indexer.SetValue(mls, text, new object[] { locale }); return true; } catch { }
        }
        MethodInfo setTextMethod = FindMethod(mls.GetType(), "SetText", new[] { typeof(string), typeof(string) });
        if (setTextMethod != null) try { setTextMethod.Invoke(mls, new object[] { locale, text }); return true; } catch { }
        MethodInfo addTrans = FindMethod(mls.GetType(), "AddTranslation", new[] { typeof(string), typeof(string) });
        if (addTrans != null) try { addTrans.Invoke(mls, new object[] { locale, text }); return true; } catch { }
        return false;
    }

    private static bool UpdateFunctionDescriptionsForCode(object project, string code, string expected, string locale)
    {
        bool changed = false;
        if (project == null || string.IsNullOrWhiteSpace(code)) return false;
        object pagesObj = GetPropertyValue(project, "Pages");
        Array pages = pagesObj as Array;
        if (pages == null || pages.Length == 0) return false;

        string[] codeFields  = { "DESIGNATION_LOCATION","DESIGNATION_SUBLOCATION1","DESIGNATION_SUBLOCATION2","DESIGNATION_SUBLOCATION3","DESIGNATION_SUBLOCATION4","DESIGNATION_SUBLOCATION5","DESIGNATION_SUBLOCATION6","DESIGNATION_SUBLOCATION7","DESIGNATION_SUBLOCATION8","DESIGNATION_SUBLOCATION9" };
        string[] descrFields = { "DESIGNATION_LOCATION_DESCR","DESIGNATION_SUBLOCATION1_DESCR","DESIGNATION_SUBLOCATION2_DESCR","DESIGNATION_SUBLOCATION3_DESCR","DESIGNATION_SUBLOCATION4_DESCR","DESIGNATION_SUBLOCATION5_DESCR","DESIGNATION_SUBLOCATION6_DESCR","DESIGNATION_SUBLOCATION7_DESCR","DESIGNATION_SUBLOCATION8_DESCR","DESIGNATION_SUBLOCATION9_DESCR" };

        foreach (object page in pages)
        {
            object funcsObj = GetPropertyValue(page, "Functions");
            Array functions = funcsObj as Array;
            if (functions == null || functions.Length == 0) continue;
            foreach (object func in functions)
            {
                object props = GetPropertyValue(func, "Properties");
                if (props == null) continue;
                for (int i = 0; i < codeFields.Length; i++)
                {
                    string funcCode = NormalizeCode(SafeText(GetPropertyValue(props, codeFields[i])));
                    if (!string.Equals(funcCode, code, StringComparison.OrdinalIgnoreCase)) continue;
                    string lockErr;
                    if (!TryLockObject(func, out lockErr)) continue;
                    if (SetDescriptionProperty(props, descrFields[i], expected, locale)) changed = true;
                }
            }
        }
        return changed;
    }
    #endregion

    #region Localized string helpers
    private static string DecodeLocalizedValue(string rawValue, string preferredLocale)
    {
        if (string.IsNullOrWhiteSpace(rawValue)) return string.Empty;
        if (!rawValue.Contains("@") || !rawValue.Contains(";")) return rawValue.Trim();
        string[] entries = rawValue.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries);
        string unknownFallback = string.Empty, localeFallback = string.Empty;
        foreach (string entry in entries)
        {
            int at = entry.IndexOf('@');
            if (at <= 0) continue;
            string locale = entry.Substring(0, at).Trim();
            string text   = entry.Substring(at + 1).Trim();
            if (string.IsNullOrWhiteSpace(text)) continue;
            if (string.Equals(locale, preferredLocale, StringComparison.OrdinalIgnoreCase)) return text;
            if (string.Equals(locale, UNKNOWN_LOCALE, StringComparison.OrdinalIgnoreCase) && string.IsNullOrWhiteSpace(unknownFallback)) unknownFallback = text;
            if (string.IsNullOrWhiteSpace(localeFallback)) localeFallback = text;
        }
        return !string.IsNullOrWhiteSpace(unknownFallback) ? unknownFallback : localeFallback;
    }

    private static string BuildLocalizedValue(string currentRaw, string desiredText, string preferredLocale)
    {
        string text = desiredText == null ? string.Empty : desiredText.Trim();
        if (string.IsNullOrWhiteSpace(currentRaw) || !currentRaw.Contains("@") || !currentRaw.Contains(";"))
            return preferredLocale + "@" + text + ";";
        var entries = new List<KeyValuePair<string, string>>();
        foreach (string part in currentRaw.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries))
        {
            int at = part.IndexOf('@');
            if (at <= 0) continue;
            entries.Add(new KeyValuePair<string, string>(part.Substring(0, at).Trim(), part.Substring(at + 1).Trim()));
        }
        bool replaced = false;
        int unknownIdx = -1;
        for (int i = 0; i < entries.Count; i++)
        {
            if (string.Equals(entries[i].Key, preferredLocale, StringComparison.OrdinalIgnoreCase)) { entries[i] = new KeyValuePair<string, string>(entries[i].Key, text); replaced = true; break; }
            if (unknownIdx < 0 && string.Equals(entries[i].Key, UNKNOWN_LOCALE, StringComparison.OrdinalIgnoreCase)) unknownIdx = i;
        }
        if (!replaced)
        {
            if (unknownIdx >= 0) entries[unknownIdx] = new KeyValuePair<string, string>(entries[unknownIdx].Key, text);
            else entries.Insert(0, new KeyValuePair<string, string>(preferredLocale, text));
        }
        var sb = new StringBuilder();
        foreach (var kvp in entries) { if (string.IsNullOrWhiteSpace(kvp.Key)) continue; sb.Append(kvp.Key).Append('@').Append(kvp.Value ?? string.Empty).Append(';'); }
        return sb.ToString();
    }
    #endregion

    #region Project lookup
    private static object GetCurrentProject()
    {
        object project = null;
        var errors = new List<string>();

        object lockingStep = null;
        try { Type lst = FindTypeInLoadedAssemblies("Eplan.EplApi.DataModel.LockingStep"); if (lst != null) lockingStep = Activator.CreateInstance(lst); }
        catch (Exception ex) { errors.Add("LockingStep: " + ex.Message); }

        try
        {
            Type sst = Type.GetType("Eplan.EplApi.HEServices.SelectionSet, Eplan.EplApi.HEServicesu");
            if (sst != null)
            {
                object ss = Activator.CreateInstance(sst);
                MethodInfo gcp = FindMethod(sst, "GetCurrentProject", new[] { typeof(bool) });
                if (gcp != null) project = gcp.Invoke(ss, new object[] { false });
                if (project == null) { gcp = FindMethod(sst, "GetCurrentProject", Type.EmptyTypes); if (gcp != null) project = gcp.Invoke(ss, new object[0]); }
            }
        }
        catch (Exception ex) { errors.Add("SelectionSet: " + ex.Message); }

        if (project == null)
        {
            try
            {
                Type pmt = Type.GetType("Eplan.EplApi.DataModel.ProjectManager, Eplan.EplApi.DataModelu");
                if (pmt != null)
                {
                    object pm = Activator.CreateInstance(pmt);
                    PropertyInfo cpp = FindProperty(pmt, "CurrentProject", requireWritable: false);
                    if (cpp != null) project = cpp.GetValue(pm, null);
                    if (project == null) { PropertyInfo opp = FindProperty(pmt, "OpenProjects", requireWritable: false); Array open = opp != null ? opp.GetValue(pm, null) as Array : null; if (open != null && open.Length > 0) project = open.GetValue(0); }
                }
            }
            catch (Exception ex) { errors.Add("ProjectManager: " + ex.Message); }
        }

        IDisposable disp = lockingStep as IDisposable;
        if (disp != null) try { disp.Dispose(); } catch { }

        if (project == null)
            ShowCopyableMessageDialog("Error", "No project is currently open.", string.Join("\n\n", errors.ToArray()));
        return project;
    }
    #endregion

    #region Dialog

    private static bool IsActionableStatus(string status)
    {
        return string.Equals(status, "Mismatch", StringComparison.OrdinalIgnoreCase)
            || string.Equals(status, "Missing (rule exists)", StringComparison.OrdinalIgnoreCase);
    }

    private static void ShowValidationDialog(string projectName,
        Dictionary<string, List<ValidationItem>> itemsByType,
        int totalLocations, int ruleCount,
        object project, List<LocatedObject> locations, Dictionary<string, string> fnMap, Dictionary<string, string> typeAwareMap)
    {
        using (Form form = new Form())
        {
            form.Text            = "Structure Description Validation - " + projectName;
            form.Width           = 1320;
            form.Height          = 800;
            form.StartPosition   = FormStartPosition.CenterScreen;
            form.FormBorderStyle = FormBorderStyle.Sizable;
            form.MinimumSize     = new Size(1000, 640);
            form.MaximizeBox     = true;
            form.MinimizeBox     = true;
            form.TopMost         = true;
            form.BackColor       = Color.White;

            // ── Header ───────────────────────────────────────────────────────────
            Panel header = new Panel { Dock = DockStyle.Top, Height = 92, BackColor = Color.FromArgb(29, 53, 87) };
            form.Controls.Add(header);

            header.Controls.Add(new Label { Left = 16, Top = 10, Width = 1200, Height = 30,
                Font = new Font("Segoe UI", 13f, FontStyle.Bold), ForeColor = Color.White,
                Text = "Structure Description Validation" });

            header.Controls.Add(new Label { Left = 16, Top = 42, Width = 1200, Height = 20,
                Font = new Font("Segoe UI", 9f), ForeColor = Color.FromArgb(220, 230, 245),
                Text = "Project: " + projectName });

            Label summaryLabel = new Label { Left = 16, Top = 66, Width = 1200, Height = 20,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold), ForeColor = Color.White,
                Text = BuildSummaryText(totalLocations, ruleCount, itemsByType) };
            header.Controls.Add(summaryLabel);

            CheckBox mismatchOnlyChk = new CheckBox
            {
                Left = 1000,
                Top = 66,
                Width = 280,
                Height = 20,
                Text = "Show mismatches only",
                ForeColor = Color.White,
                BackColor = Color.FromArgb(29, 53, 87),
                FlatStyle = FlatStyle.Flat
            };
            header.Controls.Add(mismatchOnlyChk);

            // ── Footer ───────────────────────────────────────────────────────────
            Panel footer = new Panel { Dock = DockStyle.Bottom, Height = 68, BackColor = Color.WhiteSmoke };
            footer.Controls.Add(new Panel { Dock = DockStyle.Top, Height = 1, BackColor = Color.Gainsboro });
            form.Controls.Add(footer);

            footer.Controls.Add(new Label { Left = 16, Top = 24, Width = 420, Height = 20,
                Font = new Font("Segoe UI", 9f), ForeColor = Color.DimGray,
                Text = "Edit 'Expected Description' in the table, tick rows to apply." });

            Button reloadBtn = MakeButton("Reload Rules",       440, Color.White,               Color.FromArgb(45, 55, 72));
            Button selAllBtn = MakeButton("Select Actionable",  580, Color.White,               Color.FromArgb(45, 55, 72));
            Button clearBtn  = MakeButton("Clear Checks",       720, Color.White,               Color.FromArgb(45, 55, 72));
            Button genPattBtn= MakeButton("Gen. Patterns",      860, Color.FromArgb(156,39,176),Color.White);
            Button copyBtn   = MakeButton("Copy Issues",        1000,Color.FromArgb(69,123,157),Color.White);
            Button applyBtn  = MakeButton("Apply Checked",     1140,Color.FromArgb(46,125,50), Color.White);
            Button closeBtn  = MakeButton("Close",             1240,Color.FromArgb(52,58,64),  Color.White);
            closeBtn.DialogResult = DialogResult.OK;

            footer.Controls.Add(reloadBtn);
            footer.Controls.Add(selAllBtn);
            footer.Controls.Add(clearBtn);
            footer.Controls.Add(genPattBtn);
            footer.Controls.Add(copyBtn);
            footer.Controls.Add(applyBtn);
            footer.Controls.Add(closeBtn);

            // ── Tab Control ──────────────────────────────────────────────────────
            TabControl tabControl = new TabControl { Dock = DockStyle.Fill, Font = new Font("Segoe UI", 9f) };
            form.Controls.Add(tabControl);

            // Docking order: WinForms docks in reverse Controls index order (highest first).
            // Header (Top) must be at the highest index so it's docked first and claims its 92px
            // before the Fill TabControl receives whatever remains. TabControl at index 0 also
            // means it's painted last (front Z-order), which is correct since header/footer
            // occupy non-overlapping areas above/below it.
            form.Controls.SetChildIndex(tabControl, 0);
            form.Controls.SetChildIndex(footer, 1);
            form.Controls.SetChildIndex(header, 2);

            var grids = new Dictionary<string, DataGridView>(StringComparer.Ordinal);
            var pagesByType = new Dictionary<string, TabPage>(StringComparer.Ordinal);

            for (int ti = 0; ti < STRUCTURE_TYPES.Length; ti++)
            {
                string st    = STRUCTURE_TYPES[ti];
                string label = STRUCTURE_TYPE_LABELS[ti];

                List<ValidationItem> items;
                if (!itemsByType.TryGetValue(st, out items) || items == null) items = new List<ValidationItem>();

                TabPage page = new TabPage(label + "  (" + items.Count + ")") { BackColor = Color.White };
                tabControl.TabPages.Add(page);
                pagesByType[st] = page;

                DataGridView grid = BuildGrid();
                page.Controls.Add(grid);
                grids[st] = grid;
            }

            Action refreshVisibleRows = () =>
            {
                foreach (string st in STRUCTURE_TYPES)
                {
                    DataGridView grid;
                    if (!grids.TryGetValue(st, out grid)) continue;

                    List<ValidationItem> items;
                    if (!itemsByType.TryGetValue(st, out items) || items == null) items = new List<ValidationItem>();

                    bool mismatchOnly = mismatchOnlyChk.Checked;
                    PopulateGrid(grid, items, mismatchOnly);

                    int shown = grid.Rows.Count;
                    int total = items.Count;
                    int idx = Array.IndexOf(STRUCTURE_TYPES, st);
                    string label = idx >= 0 ? STRUCTURE_TYPE_LABELS[idx] : st;
                    TabPage page;
                    if (pagesByType.TryGetValue(st, out page))
                        page.Text = mismatchOnly
                            ? (label + "  (" + shown + "/" + total + ")")
                            : (label + "  (" + total + ")");
                }
            };

            refreshVisibleRows();
            mismatchOnlyChk.CheckedChanged += (s, e) => refreshVisibleRows();

            // ── Button wiring ────────────────────────────────────────────────────
            Func<DataGridView> activeGrid = () =>
            {
                if (tabControl.SelectedTab == null) return null;
                foreach (Control c in tabControl.SelectedTab.Controls) { DataGridView g = c as DataGridView; if (g != null) return g; }
                return null;
            };

            reloadBtn.Click += (s, e) =>
            {
                _rulesByType = null;
                EnsureRulesLoaded();
                MessageBox.Show("Rules reloaded from Excel (" + (_rulesByType != null ? _rulesByType.Values.Sum(l => l.Count).ToString() : "0") + " rules).",
                    "Reload Rules", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };

            selAllBtn.Click += (s, e) =>
            {
                DataGridView g = activeGrid(); if (g == null) return;
                foreach (DataGridViewRow row in g.Rows) row.Cells["Apply"].Value = IsActionableStatus(SafeText(row.Cells["Status"].Value));
            };

            clearBtn.Click += (s, e) =>
            {
                DataGridView g = activeGrid(); if (g == null) return;
                foreach (DataGridViewRow row in g.Rows) row.Cells["Apply"].Value = false;
            };

            genPattBtn.Click += (s, e) =>
            {
                DataGridView g = activeGrid();
                if (g == null) return;

                // Collect all "No rule" codes from the current tab
                var noRuleCodes = new List<string>();
                foreach (DataGridViewRow row in g.Rows)
                {
                    string status = SafeText(row.Cells["Status"].Value);
                    if (status == "No rule")
                    {
                        string identifier = SafeText(row.Cells["Identifier"].Value);
                        string code = NormalizeCode(identifier);
                        if (!string.IsNullOrWhiteSpace(code)) noRuleCodes.Add(code);
                    }
                }

                if (noRuleCodes.Count == 0)
                {
                    MessageBox.Show("No 'No rule' items found in this tab.", "Gen. Patterns", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                // Generate patterns
                List<string> patterns = InferPatternsFromCodes(noRuleCodes);
                if (patterns.Count == 0)
                {
                    MessageBox.Show("Could not infer patterns from codes.", "Gen. Patterns", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // Show suggested patterns
                var sb = new StringBuilder();
                sb.AppendLine("Suggested patterns to add to '" + tabControl.SelectedTab.Text + "':");
                sb.AppendLine();
                foreach (string p in patterns) sb.AppendLine("  " + p);
                sb.AppendLine();
                sb.AppendLine("Click OK to add these patterns to the Excel workbook.");

                DialogResult dr = MessageBox.Show(sb.ToString(), "Generated Patterns", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (dr != DialogResult.OK) return;

                // Determine the sheet name from the current tab
                string sheetName = null;
                int tabIdx = tabControl.SelectedIndex;
                if (tabIdx >= 0 && tabIdx < STRUCTURE_TYPES.Length)
                {
                    sheetName = STRUCTURE_TYPES[tabIdx];
                }

                if (string.IsNullOrWhiteSpace(sheetName)) { MessageBox.Show("Could not determine sheet name.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }

                // Find the Excel file
                string excelPath = GetExcelPathFromProject(project);
                if (string.IsNullOrWhiteSpace(excelPath)) { MessageBox.Show("Could not locate StructureDescriptions.xlsx.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }

                // Add patterns to Excel
                AddPatternsToExcel(excelPath, sheetName, patterns);
                MessageBox.Show("Patterns added to Excel. Click 'Reload Rules' to refresh.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };

            copyBtn.Click += (s, e) =>
            {
                DataGridView g = activeGrid();
                if (g == null || g.Rows.Count == 0) { MessageBox.Show("No issues to copy.", "Copy", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
                var sb = new StringBuilder();
                sb.AppendLine("Identifier\tCurrent Description\tExpected Description\tStatus");
                foreach (DataGridViewRow row in g.Rows)
                    sb.Append(SafeText(row.Cells["Identifier"].Value)).Append('\t')
                      .Append(SafeText(row.Cells["CurrentDescription"].Value)).Append('\t')
                      .Append(SafeText(row.Cells["ExpectedDescription"].Value)).Append('\t')
                      .Append(SafeText(row.Cells["Status"].Value)).AppendLine();
                Clipboard.SetText(sb.ToString());
                MessageBox.Show("Issues copied to clipboard.", "Copy", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };

            applyBtn.Click += (s, e) =>
            {
                // Collect checked rows from ALL tabs
                var selectedByCode = new Dictionary<string, KeyValuePair<string, Dictionary<string, string>>>(StringComparer.OrdinalIgnoreCase);

                // Ensure any in-progress cell edits are committed before reading values.
                try { form.Validate(); } catch { }
                foreach (var gkv in grids)
                {
                    DataGridView g = gkv.Value;
                    try { g.CommitEdit(DataGridViewDataErrorContexts.Commit); } catch { }
                    if (g.IsCurrentCellInEditMode) g.EndEdit();
                    foreach (DataGridViewRow row in g.Rows)
                    {
                        bool isChecked = row.Cells["Apply"].Value is bool && (bool)row.Cells["Apply"].Value;
                        string expected = SafeText(row.Cells["ExpectedDescription"].Value);
                        string current = SafeText(row.Cells["CurrentDescription"].Value);

                        // Manual override UX: if user entered an expected description, treat row as selected
                        // even when Apply checkbox wasn't ticked.
                        if (!isChecked && !string.IsNullOrWhiteSpace(expected) &&
                            !string.Equals(expected, current, StringComparison.OrdinalIgnoreCase))
                            isChecked = true;

                        if (!isChecked) continue;

                        string identifier = SafeText(row.Cells["Identifier"].Value);
                        if (string.IsNullOrWhiteSpace(identifier)) continue;
                        ValidationItem item = row.Tag as ValidationItem;
                        Dictionary<string, string> translations = item != null ? item.AllTranslations : null;
                        if (translations == null || translations.Count == 0)
                        {
                            translations = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                            if (!string.IsNullOrWhiteSpace(expected)) translations[PREFERRED_LOCALE] = expected;
                        }
                        selectedByCode[identifier] = new KeyValuePair<string, Dictionary<string, string>>(expected, translations);
                    }
                }

                if (selectedByCode.Count == 0)
                {
                    MessageBox.Show("No checked rows. Tick the checkbox for rows you want to apply.", "Apply", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                ApplyRunResult run = ApplyStructureDescriptions(project, locations, fnMap, typeAwareMap, selectedByCode);

                foreach (var gkv in grids)
                {
                    DataGridView g = gkv.Value;
                    foreach (DataGridViewRow row in g.Rows)
                    {
                        string identifier = SafeText(row.Cells["Identifier"].Value);
                        if (!selectedByCode.ContainsKey(identifier)) continue;
                        string newCurrent; if (run.CurrentByCode.TryGetValue(identifier, out newCurrent)) row.Cells["CurrentDescription"].Value = newCurrent;
                        string newStatus;  if (run.StatusByCode.TryGetValue(identifier, out newStatus))
                        {
                            row.Cells["Status"].Value = newStatus;
                            StyleRowByStatus(row, newStatus);
                            if (string.Equals(newStatus, "Updated", StringComparison.OrdinalIgnoreCase) || string.Equals(newStatus, "Already correct", StringComparison.OrdinalIgnoreCase))
                                row.Cells["Apply"].Value = false;
                        }
                    }
                }

                summaryLabel.Text = BuildSummaryText(totalLocations, ruleCount, itemsByType)
                    + "  | Applied: " + run.Selected + " sel / " + run.Updated + " updated / " + run.Errors + " err";
            };

            form.AcceptButton = closeBtn;
            form.ShowDialog();
        }
    }

    private static Button MakeButton(string text, int left, Color back, Color fore)
    {
        var btn = new Button
        {
            Text = text, Left = left, Top = 17, Width = 130, Height = 34,
            FlatStyle = FlatStyle.Flat, BackColor = back, ForeColor = fore
        };
        btn.FlatAppearance.BorderColor = Color.Silver;
        btn.FlatAppearance.BorderSize = back == Color.White ? 1 : 0;
        return btn;
    }

    private static DataGridView BuildGrid()
    {
        var grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.CellSelect,
            MultiSelect = false,
            BorderStyle = BorderStyle.FixedSingle,
            Font = new Font("Segoe UI", 9f),
            BackgroundColor = Color.White,
            GridColor = Color.Gainsboro,
            EnableHeadersVisualStyles = false,
            ColumnHeadersHeight = 32,
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
        };
        grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(243, 246, 250);
        grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(30, 41, 59);
        grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);

        grid.Columns.Add(new DataGridViewCheckBoxColumn { Name = "Apply",               HeaderText = "Apply",                           Width = 56 });
        grid.Columns.Add(new DataGridViewTextBoxColumn  { Name = "Identifier",           HeaderText = "Identifier",                      Width = 220, ReadOnly = true });
        grid.Columns.Add(new DataGridViewTextBoxColumn  { Name = "CurrentDescription",   HeaderText = "Current Description",             Width = 280, ReadOnly = true });
        grid.Columns.Add(new DataGridViewTextBoxColumn  { Name = "ExpectedDescription",  HeaderText = "Expected Description (Editable)", Width = 320, ReadOnly = false });
        grid.Columns.Add(new DataGridViewTextBoxColumn  { Name = "Status",               HeaderText = "Status",                          Width = 180, ReadOnly = true });

        return grid;
    }

    private static void PopulateGrid(DataGridView grid, List<ValidationItem> items, bool mismatchOnly)
    {
        grid.Rows.Clear();
        IEnumerable<ValidationItem> source = items;
        if (mismatchOnly)
            source = source.Where(i => string.Equals(i.Status, "Mismatch", StringComparison.OrdinalIgnoreCase));

        foreach (ValidationItem issue in source)
        {
            bool actionable = IsActionableStatus(issue.Status);
            int rowIdx = grid.Rows.Add(actionable, issue.Identifier, issue.CurrentDescription, issue.ExpectedDescription, issue.Status);
            DataGridViewRow row = grid.Rows[rowIdx];
            row.Tag = issue;
            StyleRowByStatus(row, issue.Status);
        }
    }

    private static void StyleRowByStatus(DataGridViewRow row, string status)
    {
        string s = SafeText(status);
        if (s.StartsWith("Error", StringComparison.OrdinalIgnoreCase))
            row.DefaultCellStyle.ForeColor = Color.DarkRed;
        else if (string.Equals(s, "Updated", StringComparison.OrdinalIgnoreCase) || string.Equals(s, "Already correct", StringComparison.OrdinalIgnoreCase))
            row.DefaultCellStyle.ForeColor = Color.DarkGreen;
        else if (string.Equals(s, "Match", StringComparison.OrdinalIgnoreCase))
            row.DefaultCellStyle.ForeColor = Color.DimGray;
        else
            row.DefaultCellStyle.ForeColor = Color.FromArgb(45, 55, 72);
    }

    private static string BuildSummaryText(int totalLocations, int ruleCount, Dictionary<string, List<ValidationItem>> itemsByType)
    {
        int total = itemsByType.Values.Sum(l => l.Count);
        return string.Format("Locations: {0}  |  Rules: {1}  |  Total Items: {2}", totalLocations, ruleCount, total);
    }
    #endregion

    #region Reflection helpers
    private static object GetPropertyValue(object instance, string propertyName)
    {
        if (instance == null || string.IsNullOrEmpty(propertyName)) return null;
        PropertyInfo prop = FindProperty(instance.GetType(), propertyName, requireWritable: false);
        if (prop == null) return null;
        try { return prop.GetValue(instance, null); } catch { return null; }
    }

    private static bool PropertyExistsByIdentName(object propertiesInstance, string identName)
    {
        if (propertiesInstance == null || string.IsNullOrEmpty(identName)) return false;
        try
        {
            MethodInfo existsMethod = FindMethod(propertiesInstance.GetType(), "Exists", new[] { typeof(string) });
            if (existsMethod == null) return true;
            object res = existsMethod.Invoke(propertiesInstance, new object[] { identName });
            return res is bool && (bool)res;
        }
        catch { return true; }
    }

    private static PropertyInfo FindProperty(Type type, string propertyName, bool requireWritable)
    {
        if (type == null || string.IsNullOrEmpty(propertyName)) return null;
        foreach (PropertyInfo prop in type.GetProperties(BindingFlags.Instance | BindingFlags.Public))
        {
            if (!string.Equals(prop.Name, propertyName, StringComparison.Ordinal)) continue;
            if (prop.GetIndexParameters().Length > 0) continue;
            if (requireWritable && !prop.CanWrite) continue;
            return prop;
        }
        return null;
    }

    private static MethodInfo FindMethod(Type type, string methodName, Type[] parameterTypes)
    {
        if (type == null || string.IsNullOrEmpty(methodName)) return null;
        if (parameterTypes == null) parameterTypes = Type.EmptyTypes;
        foreach (MethodInfo method in type.GetMethods(BindingFlags.Instance | BindingFlags.Public))
        {
            if (!string.Equals(method.Name, methodName, StringComparison.Ordinal)) continue;
            ParameterInfo[] parameters = method.GetParameters();
            if (parameters.Length != parameterTypes.Length) continue;
            bool match = true;
            for (int i = 0; i < parameters.Length; i++)
            {
                Type exp = parameterTypes[i];
                Type act = parameters[i].ParameterType;
                if (exp == act) continue;
                if (exp != null && act.IsEnum && exp.IsEnum && string.Equals(exp.FullName, act.FullName, StringComparison.Ordinal)) continue;
                match = false; break;
            }
            if (match) return method;
        }
        return null;
    }

    private static object CreateFreshMls()
    {
        Type t = FindTypeInLoadedAssemblies("Eplan.EplApi.Base.MultiLangString");
        if (t == null) return null;
        try { return Activator.CreateInstance(t); } catch { return null; }
    }

    private static Type FindTypeInLoadedAssemblies(string fullTypeName)
    {
        foreach (Assembly asm in AppDomain.CurrentDomain.GetAssemblies())
        {
            try { Type t = asm.GetType(fullTypeName); if (t != null) return t; } catch { }
        }
        return null;
    }

    private static bool TryLockObject(object obj, out string error)
    {
        error = string.Empty;
        if (obj == null) { error = "object is null"; return false; }
        try
        {
            MethodInfo lockMethod = FindMethod(obj.GetType(), "LockObject", Type.EmptyTypes);
            if (lockMethod == null) return true;
            lockMethod.Invoke(obj, new object[0]);
            return true;
        }
        catch (Exception ex)
        {
            Exception inner = ex is TargetInvocationException && ex.InnerException != null ? ex.InnerException : ex;
            error = "lock failed: " + inner.Message;
            return false;
        }
    }
    #endregion

    #region Copyable message dialog
    private static void ShowCopyableMessageDialog(string title, string summary, string details)
    {
        using (Form form = new Form())
        {
            form.Text = title; form.Width = 980; form.Height = 560;
            form.StartPosition = FormStartPosition.CenterScreen; form.FormBorderStyle = FormBorderStyle.Sizable;
            form.MinimumSize = new Size(780, 460); form.MaximizeBox = true; form.MinimizeBox = true;
            form.TopMost = true; form.BackColor = Color.White;

            Panel hdr = new Panel { Dock = DockStyle.Top, Height = 84, BackColor = Color.FromArgb(29, 53, 87) };
            hdr.Controls.Add(new Label { Left = 16, Top = 12, Width = 920, Height = 26, Font = new Font("Segoe UI", 12f, FontStyle.Bold), ForeColor = Color.White, Text = summary ?? string.Empty });
            hdr.Controls.Add(new Label { Left = 16, Top = 44, Width = 920, Height = 20, Font = new Font("Segoe UI", 9f), ForeColor = Color.FromArgb(220, 230, 245), Text = "Details can be copied to share with your team." });
            form.Controls.Add(hdr);

            Panel ftr = new Panel { Dock = DockStyle.Bottom, Height = 60, BackColor = Color.WhiteSmoke };
            ftr.Controls.Add(new Panel { Dock = DockStyle.Top, Height = 1, BackColor = Color.Gainsboro });
            form.Controls.Add(ftr);

            TextBox detailsBox = new TextBox
            {
                Left = 16, Top = 96, Width = 932, Height = 356,
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                Multiline = true, ScrollBars = ScrollBars.Both, ReadOnly = true, WordWrap = false,
                Font = new Font("Consolas", 9f), BorderStyle = BorderStyle.FixedSingle,
                Text = details ?? string.Empty
            };
            form.Controls.Add(detailsBox);

            Button copyBtn2 = new Button { Text = "Copy", Left = 736, Top = 14, Width = 96, Height = 32, Anchor = AnchorStyles.Right | AnchorStyles.Bottom, FlatStyle = FlatStyle.Flat, BackColor = Color.FromArgb(69, 123, 157), ForeColor = Color.White };
            copyBtn2.FlatAppearance.BorderSize = 0;
            copyBtn2.Click += (s, e) => Clipboard.SetText((summary ?? string.Empty) + "\n\n" + (details ?? string.Empty));
            ftr.Controls.Add(copyBtn2);


            form.ShowDialog();
        }
    }
    #endregion
}
}
