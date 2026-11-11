namespace ManageStructureDescriptionsScript
{
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using Eplan.EplApi.Gui;
using Eplan.EplApi.Scripting;

// Created by Mark Spratt

/* How to use this script:
 * 1. Copy this script into your EPLAN Scripts directory (e.g. C:\EPLAN\Scripts\)
 * 2. Open EPLAN and go to File -> Extras -> Interfaces -> Script: Load
 * 3. Select the script "ManageStructureDescriptions_Extension.cs" in the file dialog and open
 * 4. Use the buttons in Tools > Scripts:
 *    - Validate Structure Descriptions
 */

/// <summary>
/// Validates and applies mounting-location structure descriptions from a common editable list.
/// Targets location hierarchy identifiers like +HSM5, +MLA1, etc.
/// </summary>
public class ManageStructureDescriptions_Extension
{
    #region Constants
    private const string TAB_NAME = "Tools";
    private const string GROUP_NAME = "Scripts";

    private const string ACTION_VALIDATE = "ValidateStructureDescriptions";

    private const string COMMAND_VALIDATE = "Validate Structure Descriptions";
    private const string PREFERRED_LOCALE = "en_US";
    private const string UNKNOWN_LOCALE = "??_??";

    // Reporting behavior:
    // false = show only actionable rows (missing where rule exists, mismatches)
    // true  = include all missing/no-rule rows as well
    private static readonly bool INCLUDE_NO_RULE_MISSING_IN_REPORT = false;
    private static readonly bool INCLUDE_MATCH_ROWS_IN_REPORT = true;

    // ---------------------------------------------------------------------
    // TEAM-MAINTAINED LIST
    // Add or edit common mounting-location names and descriptions here.
    // Keys can be written as "HSM5" or "+HSM5".
    // Use {n} as a numeric placeholder for trailing numbers, e.g.:
    //   "BD{n}" -> "Bag Distribution {n}" matches BD1, BD2, BD10...
    // ---------------------------------------------------------------------
    private static readonly StructureDescriptionRule[] RULES =
    {

        //Panels
        new StructureDescriptionRule("HS", "Panel: Soiled"),
        new StructureDescriptionRule("HC", "Panel: Clean"),
        new StructureDescriptionRule("HP", "Panel: Primary"),
        new StructureDescriptionRule("HSM{n}", "Panel: Soiled - MLA{n}"),

        //Circuits
        new StructureDescriptionRule("MLA{n}", "Motor Lift Aid {n}"),
        new StructureDescriptionRule("BD{n}", "Bag Distribution {n}"),
        new StructureDescriptionRule("ONS{n}", "Ongoing Storage {n}"),
        new StructureDescriptionRule("OFS{n}", "Offgoing Storage {n}"),
        new StructureDescriptionRule("D{n}", "Discharger {n}"),
        new StructureDescriptionRule("BL{n}", "Bag Leveler {n}"),

        //Product Specific
        new StructureDescriptionRule("HMI{n}", "Human Machine Interface {n}"),
        new StructureDescriptionRule("JPD{n}", "Junction Box Power Distribution {n}"),
        new StructureDescriptionRule("CB{n}", "Control Box Belt {n}"),
        new StructureDescriptionRule("JB{n}", "Junction Box Belt {n}"),
        
        // Add additional standards below:
        // new StructureDescriptionRule("WMS1", "Warehouse Management Section 1"),
        // new StructureDescriptionRule("DTX1", "Dryer Transfer Zone 1"),
    };
    #endregion

    #region Models
    private sealed class StructureDescriptionRule
    {
        public string Code { get; private set; }
        public string Description { get; private set; }

        public StructureDescriptionRule(string code, string description)
        {
            Code = code;
            Description = description;
        }
    }

    private sealed class ValidationItem
    {
        public string LocationName { get; private set; }
        public string Identifier { get; private set; }
        public string CurrentDescription { get; private set; }
        public string ExpectedDescription { get; private set; }
        public string Status { get; private set; }

        public ValidationItem(string locationName, string identifier, string currentDescription, string expectedDescription, string status)
        {
            LocationName = locationName;
            Identifier = identifier;
            CurrentDescription = currentDescription;
            ExpectedDescription = expectedDescription;
            Status = status;
        }
    }

    private sealed class ApplyRunResult
    {
        public int Selected { get; set; }
        public int Attempted { get; set; }
        public int Updated { get; set; }
        public int AlreadyCorrect { get; set; }
        public int Skipped { get; set; }
        public int Errors { get; set; }
        public Dictionary<string, string> StatusByCode { get; private set; }
        public Dictionary<string, string> CurrentByCode { get; private set; }

        public ApplyRunResult()
        {
            StatusByCode = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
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
                "Script Loaded",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Error during registration: " + ex.Message,
                "Registration Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    [DeclareUnregister]
    public void UnRegister()
    {
        try
        {
            RemoveRibbonInterface();
        }
        catch
        {
            // Silent during unregistration
        }
    }
    #endregion

    #region Ribbon
    private void SetupRibbonInterface()
    {
        using (var ribbonBar = new RibbonBar(true))
        {
            var tab = ribbonBar.GetTab(TAB_NAME) ?? ribbonBar.AddTab(TAB_NAME);
            var group = tab.GetCommandGroup(GROUP_NAME) ?? tab.AddCommandGroup(GROUP_NAME);

            var existingValidate = group.GetCommand(ACTION_VALIDATE);
            if (existingValidate != null) existingValidate.Remove();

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

            var existingValidate = group.GetCommand(ACTION_VALIDATE);
            if (existingValidate != null) existingValidate.Remove();
        }
    }
    #endregion

    #region Actions
    [DeclareAction(ACTION_VALIDATE)]
    public void ValidateStructureDescriptions()
    {
        object project = GetCurrentProject();
        if (project == null) return;

        Array locations = GetLocationObjects(project);
        Dictionary<string, string> functionDescriptionMap = BuildFunctionDescriptionMap(project);

        var items = new List<ValidationItem>();
        foreach (object location in locations)
        {
            string code = NormalizeCode(GetLocationName(location));
            if (string.IsNullOrWhiteSpace(code))
            {
                // Skip invalid/empty location entries returned by some project APIs.
                continue;
            }

            string fullNameWithPrefix = GetLocationProperty(location, "LOCATION_FULLNAME_WITHPREFIX");
            if (string.IsNullOrWhiteSpace(fullNameWithPrefix))
            {
                // Fallback so identifier column is always usable.
                fullNameWithPrefix = "+" + code;
            }

            string currentDescription = GetEffectiveLocationDescription(location, code, functionDescriptionMap);

            string expectedDescription;
            bool hasRule = TryResolveExpectedDescription(code, out expectedDescription);

            if (string.IsNullOrWhiteSpace(currentDescription))
            {
                if (hasRule)
                {
                    items.Add(new ValidationItem(code, fullNameWithPrefix, "", expectedDescription, "Missing (rule exists)"));
                }
                else
                {
                    if (INCLUDE_NO_RULE_MISSING_IN_REPORT)
                    {
                        items.Add(new ValidationItem(code, fullNameWithPrefix, "", "", "Missing (no rule)"));
                    }
                }
            }
            else if (hasRule && !string.Equals(currentDescription, expectedDescription, StringComparison.OrdinalIgnoreCase))
            {
                items.Add(new ValidationItem(code, fullNameWithPrefix, currentDescription, expectedDescription, "Mismatch"));
            }
            else if (hasRule && INCLUDE_MATCH_ROWS_IN_REPORT)
            {
                items.Add(new ValidationItem(code, fullNameWithPrefix, currentDescription, expectedDescription, "Match"));
            }
        }

        ShowValidationDialog(GetProjectName(project), items, totalLocations: locations.Length, ruleCount: RULES.Length, project: project, locations: locations, functionDescriptionMap: functionDescriptionMap);
    }

    [Start]
    public void Function()
    {
        ValidateStructureDescriptions();
    }
    #endregion

    #region Helpers
    private static string SafeText(object value)
    {
        return value == null ? string.Empty : value.ToString().Trim();
    }

    private static string GetProjectName(object project)
    {
        return SafeText(GetPropertyValue(project, "ProjectName"));
    }

    private static Array GetLocationObjects(object project)
    {
        if (project == null) return Array.CreateInstance(typeof(object), 0);

        Type projectType = project.GetType();
        Type hierarchyType = projectType.GetNestedType("Hierarchy", BindingFlags.Public);
        if (hierarchyType == null) return Array.CreateInstance(typeof(object), 0);

        object hierarchyValue;
        try
        {
            hierarchyValue = Enum.Parse(hierarchyType, "Location", true);
        }
        catch
        {
            return Array.CreateInstance(typeof(object), 0);
        }

        MethodInfo method = FindMethod(projectType, "GetLocationObjects", new[] { hierarchyType });
        if (method == null) return Array.CreateInstance(typeof(object), 0);

        object result = method.Invoke(project, new[] { hierarchyValue });
        Array locations = result as Array;
        return locations ?? Array.CreateInstance(typeof(object), 0);
    }

    private static string GetLocationName(object location)
    {
        return SafeText(GetPropertyValue(location, "Name"));
    }

    private static string GetLocationProperty(object location, string propertyName)
    {
        object properties = GetPropertyValue(location, "Properties");

        // Some EPLAN builds throw when reading empty location description directly.
        // Guard with Exists("IDENT_NAME") first and treat missing/empty as blank text.
        if (!PropertyExistsByIdentName(properties, propertyName))
        {
            return string.Empty;
        }

        return SafeText(GetPropertyValue(properties, propertyName));
    }

    private static string GetEffectiveLocationDescription(object location, string code, Dictionary<string, string> functionDescriptionMap)
    {
        // Some projects store structure text in alternate description fields.
        // Show first non-empty to reflect what users actually see in EPLAN.
        string[] candidates =
        {
            "LOCATION_DESCRIPTION",
            "LOCATION_DESCRIPTION_2",
            "LOCATION_DESCRIPTION_3",
            "LOCATION_DESCRIPTION_SUPPLEMENTARYFIELD"
        };

        foreach (string propertyName in candidates)
        {
            string value = GetLocationProperty(location, propertyName);
            if (!string.IsNullOrWhiteSpace(value))
            {
                return DecodeLocalizedValue(value, PREFERRED_LOCALE);
            }
        }

        // Next fallback: function designation descriptions (often what users see in tree).
        if (functionDescriptionMap != null && !string.IsNullOrWhiteSpace(code))
        {
            string mapped;
            if (functionDescriptionMap.TryGetValue(code, out mapped) && !string.IsNullOrWhiteSpace(mapped))
            {
                return mapped;
            }
        }

        // Fallback for projects where the visible structure text is stored on
        // cross-referenced objects (typically functions) instead of Location.
        string crossRefDescription = GetDescriptionFromCrossReferencedObjects(location);
        if (!string.IsNullOrWhiteSpace(crossRefDescription))
        {
            return crossRefDescription;
        }

        return string.Empty;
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
            object funcsObj = GetPropertyValue(page, "Functions");
            Array functions = funcsObj as Array;
            if (functions == null || functions.Length == 0) continue;

            foreach (object func in functions)
            {
                object props = GetPropertyValue(func, "Properties");
                if (props == null) continue;

                TryMapDesignationDescription(map, props, "DESIGNATION_LOCATION", "DESIGNATION_LOCATION_DESCR");
                TryMapDesignationDescription(map, props, "DESIGNATION_SUBLOCATION1", "DESIGNATION_SUBLOCATION1_DESCR");
                TryMapDesignationDescription(map, props, "DESIGNATION_SUBLOCATION2", "DESIGNATION_SUBLOCATION2_DESCR");
                TryMapDesignationDescription(map, props, "DESIGNATION_SUBLOCATION3", "DESIGNATION_SUBLOCATION3_DESCR");
                TryMapDesignationDescription(map, props, "DESIGNATION_SUBLOCATION4", "DESIGNATION_SUBLOCATION4_DESCR");
                TryMapDesignationDescription(map, props, "DESIGNATION_SUBLOCATION5", "DESIGNATION_SUBLOCATION5_DESCR");
                TryMapDesignationDescription(map, props, "DESIGNATION_SUBLOCATION6", "DESIGNATION_SUBLOCATION6_DESCR");
                TryMapDesignationDescription(map, props, "DESIGNATION_SUBLOCATION7", "DESIGNATION_SUBLOCATION7_DESCR");
                TryMapDesignationDescription(map, props, "DESIGNATION_SUBLOCATION8", "DESIGNATION_SUBLOCATION8_DESCR");
                TryMapDesignationDescription(map, props, "DESIGNATION_SUBLOCATION9", "DESIGNATION_SUBLOCATION9_DESCR");
            }
        }

        return map;
    }

    private static void TryMapDesignationDescription(Dictionary<string, string> map, object properties, string codePropertyName, string descriptionPropertyName)
    {
        if (map == null || properties == null) return;

        string code = NormalizeCode(SafeText(GetPropertyValue(properties, codePropertyName)));
        if (string.IsNullOrWhiteSpace(code)) return;

        string description = DecodeLocalizedValue(SafeText(GetPropertyValue(properties, descriptionPropertyName)), PREFERRED_LOCALE);
        if (string.IsNullOrWhiteSpace(description)) return;

        string existing;
        if (!map.TryGetValue(code, out existing))
        {
            map[code] = description;
            return;
        }

        // Prefer longer non-empty text if multiple candidates exist.
        if (description.Length > existing.Length)
        {
            map[code] = description;
        }
    }

    private static string GetDescriptionFromCrossReferencedObjects(object location)
    {
        object crossReferenced = GetPropertyValue(location, "CrossReferencedObjectsAll");
        Array objects = crossReferenced as Array;
        if (objects == null || objects.Length == 0) return string.Empty;

        string[] candidates =
        {
            "DESIGNATION_LOCATION_DESCR",
            "DESIGNATION_FULLLOCATION_DESCR",
            "DESIGNATION_SUBLOCATION1_DESCR",
            "DESIGNATION_SUBLOCATION2_DESCR",
            "DESIGNATION_SUBLOCATION3_DESCR",
            "DESIGNATION_SUBLOCATION4_DESCR",
            "DESIGNATION_SUBLOCATION5_DESCR",
            "DESIGNATION_SUBLOCATION6_DESCR",
            "DESIGNATION_SUBLOCATION7_DESCR",
            "DESIGNATION_SUBLOCATION8_DESCR",
            "DESIGNATION_SUBLOCATION9_DESCR"
        };

        foreach (object obj in objects)
        {
            object properties = GetPropertyValue(obj, "Properties");
            if (properties == null) continue;

            foreach (string propertyName in candidates)
            {
                string value = DecodeLocalizedValue(SafeText(GetPropertyValue(properties, propertyName)), PREFERRED_LOCALE);
                if (!string.IsNullOrWhiteSpace(value))
                {
                    return value;
                }
            }
        }

        return string.Empty;
    }

    private static bool SetLocationDescriptionProperty(object location, string propertyName, string expected, string locale)
    {
        object properties = GetPropertyValue(location, "Properties");
        return SetDescriptionProperty(properties, propertyName, expected, locale);
    }

    /// <summary>
    /// Writes <paramref name="text"/> into the <paramref name="locale"/> slot of LOCATION_DESCRIPTION.
    /// Mirrors the read path: finds the named CLR property "LOCATION_DESCRIPTION" on Properties,
    /// reads its PropertyValue, extracts the inner MultiLangString, mutates it via SetText
    /// (reference semantics — no write-back required for reference types), then optionally
    /// reassigns if the CLR property is writable.
    /// Returns null on success, or a diagnostic string explaining the failure point.
    /// </summary>
    private static string SetLocationDescription(object locationObj, string text, string locale)
    {
        if (locationObj == null) return "locationObj is null";
        try
        {
            object properties = GetPropertyValue(locationObj, "Properties");
            if (properties == null) return "Location.Properties is null";

            // Use the same named-CLR-property path as the read side.
            PropertyInfo clrProp = FindProperty(properties.GetType(), "LOCATION_DESCRIPTION", requireWritable: false);
            if (clrProp == null)
            {
                // Report all CLR property names on Properties to help diagnose the correct name.
                var allNames = string.Join(", ", properties.GetType()
                    .GetProperties(BindingFlags.Instance | BindingFlags.Public)
                    .Where(p => p.GetIndexParameters().Length == 0)
                    .Select(p => p.Name)
                    .Take(30)
                    .ToArray());
                return "No CLR property 'LOCATION_DESCRIPTION' on " + properties.GetType().Name
                    + ". First 30 props: " + allNames;
            }

            // Read the PropertyValue wrapper.
            object propValue = null;
            try { propValue = clrProp.GetValue(properties, null); }
            catch (Exception ex) { return "Read LOCATION_DESCRIPTION threw: " + ex.Message; }

            // Build the locale-formatted string: "en_US@text;"
            // SetAsString on MultiLangString parses locale markers per EPLAN docs.
            string mlsValue = locale + "@" + text + ";";

            // Preferred path: mutate the inner MultiLangString using AddString (if available).
            // This preserves explicit language intent and aligns with EPLAN MultiLangString API.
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
                        {
                            try
                            {
                                setMls.Invoke(propValue, new object[] { mls });
                                return null; // success
                            }
                            catch (Exception ex)
                            {
                                Exception inner = ex is TargetInvocationException && ex.InnerException != null ? ex.InnerException : ex;
                                return "PropertyValue.Set(MultiLangString) threw: " + inner.GetType().Name + ": " + inner.Message;
                            }
                        }
                    }
                }
            }

            // Primary path: call propValue.Set(String) directly.
            // PropertyValue.Set(String) routes to MLS.SetAsString internally — works even for blank rows
            // because we never need to create or pass a fresh MLS object (which throws in Set(MultiLangString)).
            if (propValue != null)
            {
                MethodInfo setPropValueString = FindMethod(propValue.GetType(), "Set", new[] { typeof(string) });
                if (setPropValueString != null)
                {
                    try
                    {
                        setPropValueString.Invoke(propValue, new object[] { mlsValue });
                        return null; // success
                    }
                    catch (Exception ex)
                    {
                        Exception inner = ex is TargetInvocationException && ex.InnerException != null ? ex.InnerException : ex;
                        return "PropertyValue.Set(String) threw: " + inner.GetType().Name + ": " + inner.Message;
                    }
                }
                else
                {
                    // Set(String) not found — list available Set overloads to guide next step.
                    var setOverloads = string.Join("; ", propValue.GetType()
                        .GetMethods(BindingFlags.Instance | BindingFlags.Public)
                        .Where(m => m.Name == "Set")
                        .Select(m => "Set(" + string.Join(",", m.GetParameters().Select(p => p.ParameterType.Name).ToArray()) + ")")
                        .ToArray());
                    return "No Set(String) on " + propValue.GetType().Name + ". Set overloads: " + (string.IsNullOrEmpty(setOverloads) ? "(none)" : setOverloads);
                }
            }

            // Fallback: get/create MLS and call SetAsString on it, then write back.
            object fallbackMls = null;
            if (propValue != null)
            {
                MethodInfo toMls = FindMethod(propValue.GetType(), "ToMultiLangString", Type.EmptyTypes);
                if (toMls != null)
                    try { fallbackMls = toMls.Invoke(propValue, new object[0]); } catch { }
            }
            if (fallbackMls == null) fallbackMls = CreateFreshMls();
            if (fallbackMls == null) return "Could not obtain MultiLangString and PropertyValue.Set(String) unavailable";

            MethodInfo setAsString = FindMethod(fallbackMls.GetType(), "SetAsString", new[] { typeof(string) });
            if (setAsString == null) return "No SetAsString(String) on " + fallbackMls.GetType().Name;

            try { setAsString.Invoke(fallbackMls, new object[] { mlsValue }); }
            catch (Exception ex) { return "SetAsString threw: " + ex.Message; }

            if (propValue != null)
            {
                MethodInfo setMls = FindMethod(propValue.GetType(), "Set", new[] { fallbackMls.GetType() });
                if (setMls != null)
                    try { setMls.Invoke(propValue, new object[] { fallbackMls }); }
                    catch (Exception ex) { return "PropertyValue.Set(MultiLangString) threw: " + ex.Message; }
            }

            return null; // success
        }
        catch (Exception ex)
        {
            return "Unexpected: " + ex.Message;
        }
    }

    private static bool TrySetMlsLanguageString(object mls, string locale, string text)
    {
        if (mls == null) return false;

        // Attempt AddString(ISOCode.Language, string) first.
        try
        {
            Type languageType = FindTypeInLoadedAssemblies("Eplan.EplApi.Base.ISOCode+Language");
            if (languageType != null)
            {
                object language = null;

                ConstructorInfo ctorString = languageType.GetConstructor(new[] { typeof(string) });
                if (ctorString != null)
                {
                    try { language = ctorString.Invoke(new object[] { locale }); } catch { }
                }

                if (language == null)
                {
                    MethodInfo parse = languageType.GetMethod(
                        "Parse",
                        BindingFlags.Public | BindingFlags.Static,
                        null,
                        new[] { typeof(string) },
                        null);
                    if (parse != null)
                    {
                        try { language = parse.Invoke(null, new object[] { locale }); } catch { }
                    }
                }

                if (language == null)
                {
                    MethodInfo fromString = languageType.GetMethod(
                        "FromString",
                        BindingFlags.Public | BindingFlags.Static,
                        null,
                        new[] { typeof(string) },
                        null);
                    if (fromString != null)
                    {
                        try { language = fromString.Invoke(null, new object[] { locale }); } catch { }
                    }
                }

                if (language != null)
                {
                    MethodInfo addString = FindMethod(mls.GetType(), "AddString", new[] { languageType, typeof(string) });
                    if (addString != null)
                    {
                        try
                        {
                            addString.Invoke(mls, new object[] { language, text ?? string.Empty });
                            return true;
                        }
                        catch { }
                    }
                }
            }
        }
        catch { }

        // Fallback: SetAsString with explicit locale marker.
        MethodInfo setAsString = FindMethod(mls.GetType(), "SetAsString", new[] { typeof(string) });
        if (setAsString != null)
        {
            try
            {
                setAsString.Invoke(mls, new object[] { (locale ?? "en_US") + "@" + (text ?? string.Empty) + ";" });
                return true;
            }
            catch { }
        }

        return false;
    }

    private static object CreateFreshMls()
    {
        // Type.GetType() with assembly-qualified names fails in EPLAN's script host.
        // Search already-loaded AppDomain assemblies instead.
        Type t = FindTypeInLoadedAssemblies("Eplan.EplApi.Base.MultiLangString");
        if (t == null) return null;
        try { return Activator.CreateInstance(t); } catch { return null; }
    }

    private static Type FindTypeInLoadedAssemblies(string fullTypeName)
    {
        foreach (System.Reflection.Assembly asm in AppDomain.CurrentDomain.GetAssemblies())
        {
            try
            {
                Type t = asm.GetType(fullTypeName);
                if (t != null) return t;
            }
            catch { }
        }
        return null;
    }

    /// <summary>
    /// Writes <paramref name="text"/> into the <paramref name="locale"/> slot of the MultiLangString
    /// stored in a named EPLAN Properties field (e.g. LOCATION_DESCRIPTION).
    /// Tries three strategies in order:
    ///   1. Mutate the MultiLangString inside the existing PropertyValue via its string indexer or SetText method.
    ///   2. Construct a new PropertyValue from a rebuilt dictionary string.
    ///   3. Log nothing and return false so the caller can report the failure.
    /// </summary>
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
                // Strategy 1: mutate the inner MultiLangString.
                object mls = null;
                PropertyInfo valProp = FindProperty(propValue.GetType(), "Value", requireWritable: false);
                if (valProp != null)
                    mls = valProp.GetValue(propValue, null);

                // Some EPLAN versions make PropertyValue itself the MultiLangString.
                if (mls == null)
                    mls = propValue;

                if (TrySetMlsLocale(mls, locale, text))
                {
                    // Write the (mutated) PropertyValue back.
                    try { prop.SetValue(properties, propValue, null); } catch { }
                    return true;
                }

                // Strategy 2: rebuild dictionary string and construct a new PropertyValue.
                string currentRaw = propValue.ToString();
                string newRaw = BuildLocalizedValue(currentRaw, text, locale);
                if (!string.Equals(currentRaw, newRaw, StringComparison.Ordinal))
                {
                    ConstructorInfo ctor = propValue.GetType().GetConstructor(new[] { typeof(string) });
                    if (ctor != null)
                    {
                        object newPV = ctor.Invoke(new object[] { newRaw });
                        prop.SetValue(properties, newPV, null);
                        return true;
                    }
                }
            }

            return false;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Tries to set a single locale entry on an EPLAN MultiLangString object via reflection.
    /// Attempts: string indexer, SetText(locale, text), AddTranslation(locale, text).
    /// </summary>
    private static bool TrySetMlsLocale(object mls, string locale, string text)
    {
        if (mls == null) return false;

        // Try string indexer: mls["en_US"] = text
        foreach (PropertyInfo indexer in mls.GetType().GetProperties(BindingFlags.Instance | BindingFlags.Public))
        {
            ParameterInfo[] idx = indexer.GetIndexParameters();
            if (idx.Length != 1 || idx[0].ParameterType != typeof(string) || !indexer.CanWrite) continue;
            try
            {
                indexer.SetValue(mls, text, new object[] { locale });
                return true;
            }
            catch { }
        }

        // Try SetText(locale, text)
        MethodInfo setTextMethod = FindMethod(mls.GetType(), "SetText", new[] { typeof(string), typeof(string) });
        if (setTextMethod != null)
        {
            try { setTextMethod.Invoke(mls, new object[] { locale, text }); return true; }
            catch { }
        }

        // Try AddTranslation(locale, text)
        MethodInfo addTrans = FindMethod(mls.GetType(), "AddTranslation", new[] { typeof(string), typeof(string) });
        if (addTrans != null)
        {
            try { addTrans.Invoke(mls, new object[] { locale, text }); return true; }
            catch { }
        }

        return false;
    }

    private static ApplyRunResult ApplyStructureDescriptions(object project, Array locations, Dictionary<string, string> functionDescriptionMap, Dictionary<string, string> selectedExpectedByCode)
    {
        var result = new ApplyRunResult();
        if (project == null || locations == null || selectedExpectedByCode == null || selectedExpectedByCode.Count == 0) return result;

        var locationByCode = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        foreach (object location in locations)
        {
            string locationCode = NormalizeCode(GetLocationName(location));
            if (string.IsNullOrWhiteSpace(locationCode)) continue;
            if (!locationByCode.ContainsKey(locationCode))
            {
                locationByCode[locationCode] = location;
            }
        }

        // EPLAN requires a LockingStep scope for structure identifier writes to persist.
        object lockingStep = null;
        try
        {
            Type lsType = FindTypeInLoadedAssemblies("Eplan.EplApi.DataModel.LockingStep");
            if (lsType != null)
                lockingStep = Activator.CreateInstance(lsType);
        }
        catch { }

        try
        {
            foreach (KeyValuePair<string, string> entry in selectedExpectedByCode)
            {
                string code = NormalizeCode(entry.Key);
                if (string.IsNullOrWhiteSpace(code)) continue;

                result.Selected++;

                object location;
                if (!locationByCode.TryGetValue(code, out location))
                {
                    result.Errors++;
                    result.StatusByCode[code] = "Error: location not found";
                    continue;
                }

                string expected = SafeText(entry.Value);
                if (string.IsNullOrWhiteSpace(expected))
                {
                    if (!TryResolveExpectedDescription(code, out expected))
                    {
                        result.Skipped++;
                        result.StatusByCode[code] = "Skipped: no expected description";
                        continue;
                    }
                }

                result.Attempted++;

                try
                {
                    string current = GetEffectiveLocationDescription(location, code, functionDescriptionMap);
                    result.CurrentByCode[code] = current;

                    if (string.Equals(current, expected, StringComparison.OrdinalIgnoreCase))
                    {
                        result.AlreadyCorrect++;
                        result.StatusByCode[code] = "Already correct";
                        continue;
                    }

                    // Explicitly lock target location before writing to avoid LockingException.
                    string lockError;
                    if (!TryLockObject(location, out lockError))
                    {
                        result.Errors++;
                        result.StatusByCode[code] = "Error: " + lockError;
                        continue;
                    }

                    // Use Location.Description directly — this is the only path EPLAN persists
                    // for structure identifier descriptions. Property-bag writes are silently ignored.
                    string locDescError = SetLocationDescription(location, expected, PREFERRED_LOCALE);
                    bool changed = locDescError == null;

                    // Also update function designation descriptions for this code.
                    if (UpdateFunctionDescriptionsForCode(project, code, expected, PREFERRED_LOCALE))
                        changed = true;

                    if (changed)
                    {
                        result.Updated++;
                        result.StatusByCode[code] = "Updated";
                        result.CurrentByCode[code] = expected;
                    }
                    else
                    {
                        result.Errors++;
                        result.StatusByCode[code] = "Error: " + (locDescError ?? "no field changed");
                    }
                }
                catch (Exception ex)
                {
                    result.Errors++;
                    result.StatusByCode[code] = "Error: " + ex.Message;
                }
            }
        }
        finally
        {
            IDisposable disp = lockingStep as IDisposable;
            if (disp != null) try { disp.Dispose(); } catch { }
        }

        return result;
    }

    private static bool UpdateFunctionDescriptionsForCode(object project, string code, string expected, string locale)
    {
        bool changed = false;
        if (project == null || string.IsNullOrWhiteSpace(code)) return false;

        object pagesObj = GetPropertyValue(project, "Pages");
        Array pages = pagesObj as Array;
        if (pages == null || pages.Length == 0) return false;

        string[] codeFields =
        {
            "DESIGNATION_LOCATION",
            "DESIGNATION_SUBLOCATION1",
            "DESIGNATION_SUBLOCATION2",
            "DESIGNATION_SUBLOCATION3",
            "DESIGNATION_SUBLOCATION4",
            "DESIGNATION_SUBLOCATION5",
            "DESIGNATION_SUBLOCATION6",
            "DESIGNATION_SUBLOCATION7",
            "DESIGNATION_SUBLOCATION8",
            "DESIGNATION_SUBLOCATION9"
        };

        string[] descrFields =
        {
            "DESIGNATION_LOCATION_DESCR",
            "DESIGNATION_SUBLOCATION1_DESCR",
            "DESIGNATION_SUBLOCATION2_DESCR",
            "DESIGNATION_SUBLOCATION3_DESCR",
            "DESIGNATION_SUBLOCATION4_DESCR",
            "DESIGNATION_SUBLOCATION5_DESCR",
            "DESIGNATION_SUBLOCATION6_DESCR",
            "DESIGNATION_SUBLOCATION7_DESCR",
            "DESIGNATION_SUBLOCATION8_DESCR",
            "DESIGNATION_SUBLOCATION9_DESCR"
        };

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
                    string functionCode = NormalizeCode(SafeText(GetPropertyValue(props, codeFields[i])));
                    if (!string.Equals(functionCode, code, StringComparison.OrdinalIgnoreCase)) continue;

                    string lockError;
                    if (!TryLockObject(func, out lockError))
                    {
                        continue;
                    }

                    string descField = descrFields[i];
                    if (SetDescriptionProperty(props, descField, expected, locale)) changed = true;
                }
            }
        }

        return changed;
    }

    private static string DecodeLocalizedValue(string rawValue, string preferredLocale)
    {
        if (string.IsNullOrWhiteSpace(rawValue)) return string.Empty;

        if (!rawValue.Contains("@") || !rawValue.Contains(";"))
        {
            return rawValue.Trim();
        }

        string[] entries = rawValue.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries);

        string unknownLocaleFallback = string.Empty;
        string localeFallback = string.Empty;
        foreach (string entry in entries)
        {
            int at = entry.IndexOf('@');
            if (at <= 0) continue;

            string locale = entry.Substring(0, at).Trim();
            string text = entry.Substring(at + 1).Trim();
            if (string.IsNullOrWhiteSpace(text)) continue;

            if (string.Equals(locale, preferredLocale, StringComparison.OrdinalIgnoreCase))
            {
                return text;
            }

            if (string.Equals(locale, UNKNOWN_LOCALE, StringComparison.OrdinalIgnoreCase) && string.IsNullOrWhiteSpace(unknownLocaleFallback))
            {
                unknownLocaleFallback = text;
            }

            if (string.IsNullOrWhiteSpace(localeFallback))
            {
                localeFallback = text;
            }
        }

        if (!string.IsNullOrWhiteSpace(unknownLocaleFallback))
        {
            return unknownLocaleFallback;
        }

        return localeFallback;
    }

    private static string BuildLocalizedValue(string currentRaw, string desiredText, string preferredLocale)
    {
        string text = desiredText == null ? string.Empty : desiredText.Trim();

        if (string.IsNullOrWhiteSpace(currentRaw) || !currentRaw.Contains("@") || !currentRaw.Contains(";"))
        {
            return preferredLocale + "@" + text + ";";
        }

        var entries = new List<KeyValuePair<string, string>>();
        string[] parts = currentRaw.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries);
        foreach (string part in parts)
        {
            int at = part.IndexOf('@');
            if (at <= 0) continue;

            string locale = part.Substring(0, at).Trim();
            string value = part.Substring(at + 1).Trim();
            entries.Add(new KeyValuePair<string, string>(locale, value));
        }

        bool replaced = false;
        int unknownLocaleIndex = -1;
        for (int i = 0; i < entries.Count; i++)
        {
            if (string.Equals(entries[i].Key, preferredLocale, StringComparison.OrdinalIgnoreCase))
            {
                entries[i] = new KeyValuePair<string, string>(entries[i].Key, text);
                replaced = true;
                break;
            }

            if (unknownLocaleIndex < 0 && string.Equals(entries[i].Key, UNKNOWN_LOCALE, StringComparison.OrdinalIgnoreCase))
            {
                unknownLocaleIndex = i;
            }
        }

        if (!replaced)
        {
            if (unknownLocaleIndex >= 0)
            {
                entries[unknownLocaleIndex] = new KeyValuePair<string, string>(entries[unknownLocaleIndex].Key, text);
            }
            else
            {
                entries.Insert(0, new KeyValuePair<string, string>(preferredLocale, text));
            }
        }

        StringBuilder sb = new StringBuilder();
        foreach (var kvp in entries)
        {
            if (string.IsNullOrWhiteSpace(kvp.Key)) continue;
            sb.Append(kvp.Key).Append('@').Append(kvp.Value ?? string.Empty).Append(';');
        }

        return sb.ToString();
    }

    private static object GetPropertyValue(object instance, string propertyName)
    {
        if (instance == null || string.IsNullOrEmpty(propertyName)) return null;

        PropertyInfo prop = FindProperty(instance.GetType(), propertyName, requireWritable: false);
        if (prop == null) return null;

        try
        {
            return prop.GetValue(instance, null);
        }
        catch
        {
            return null;
        }
    }

    private static bool SetPropertyValue(object instance, string propertyName, string value)
    {
        if (instance == null || string.IsNullOrEmpty(propertyName)) return false;

        // Try named writable CLR property first.
        PropertyInfo named = FindProperty(instance.GetType(), propertyName, requireWritable: true);
        if (named != null && named.CanWrite)
        {
            try
            {
                named.SetValue(instance, value, null);
                return true;
            }
            catch { }
        }

        // EPLAN Properties objects expose fields via a string indexer, not named CLR properties.
        // Try every string-keyed indexer that accepts one string parameter.
        foreach (PropertyInfo indexer in instance.GetType().GetProperties(BindingFlags.Instance | BindingFlags.Public))
        {
            ParameterInfo[] idx = indexer.GetIndexParameters();
            if (idx.Length != 1) continue;
            if (idx[0].ParameterType != typeof(string)) continue;
            if (!indexer.CanWrite) continue;

            try
            {
                indexer.SetValue(instance, value, new object[] { propertyName });
                return true;
            }
            catch { }
        }

        return false;
    }

    private static bool PropertyExistsByIdentName(object propertiesInstance, string identName)
    {
        if (propertiesInstance == null || string.IsNullOrEmpty(identName)) return false;

        try
        {
            MethodInfo existsMethod = FindMethod(propertiesInstance.GetType(), "Exists", new[] { typeof(string) });
            if (existsMethod == null) return true; // If unavailable, fall back to direct read path.

            object result = existsMethod.Invoke(propertiesInstance, new object[] { identName });
            return result is bool && (bool)result;
        }
        catch
        {
            // If Exists itself fails on this host/version, do not block reads.
            return true;
        }
    }

    private static string NormalizeCode(string code)
    {
        if (string.IsNullOrWhiteSpace(code)) return string.Empty;

        string normalized = code.Trim();
        if (normalized.StartsWith("+")) normalized = normalized.Substring(1);

        return normalized.Trim();
    }

    private static bool TryResolveExpectedDescription(string locationCode, out string expectedDescription)
    {
        expectedDescription = string.Empty;

        string code = NormalizeCode(locationCode);
        if (string.IsNullOrWhiteSpace(code)) return false;

        foreach (StructureDescriptionRule rule in RULES)
        {
            string pattern = NormalizeCode(rule.Code);
            if (string.IsNullOrWhiteSpace(pattern)) continue;

            string template = (rule.Description ?? string.Empty).Trim();

            int placeholderIndex = pattern.IndexOf("{n}", StringComparison.OrdinalIgnoreCase);

            // Exact rule: HSM5 -> "Panel: Soiled - MLA5"
            if (placeholderIndex < 0)
            {
                if (string.Equals(code, pattern, StringComparison.OrdinalIgnoreCase))
                {
                    expectedDescription = template;
                    return true;
                }

                continue;
            }

            // Placeholder rule: BD{n} -> "Bag Distribution {n}"
            string prefix = pattern.Substring(0, placeholderIndex);
            string suffix = pattern.Substring(placeholderIndex + 3);

            if (!code.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) continue;
            if (!code.EndsWith(suffix, StringComparison.OrdinalIgnoreCase)) continue;

            int numericStart = prefix.Length;
            int numericLength = code.Length - prefix.Length - suffix.Length;
            if (numericLength <= 0) continue;

            string numericPart = code.Substring(numericStart, numericLength);
            if (!numericPart.All(char.IsDigit)) continue;

            expectedDescription = template.Replace("{n}", numericPart);
            return true;
        }

        return false;
    }

    private static object GetCurrentProject()
    {
        object project = null;
        var lookupErrors = new List<string>();

        object lockingStep = null;
        Type lockingStepType = null;

        // Create a LockingStep scope if available for APIs that require one.
        try
        {
            lockingStepType = FindTypeInLoadedAssemblies("Eplan.EplApi.DataModel.LockingStep");
            if (lockingStepType != null)
            {
                lockingStep = Activator.CreateInstance(lockingStepType);
            }
        }
        catch (Exception ex)
        {
            lookupErrors.Add("LockingStep creation failed: " + GetDetailedExceptionMessage(ex));
        }

        // Try SelectionSet via reflection first.
        try
        {
            Type selectionSetType = Type.GetType("Eplan.EplApi.HEServices.SelectionSet, Eplan.EplApi.HEServicesu");
            if (selectionSetType != null)
            {
                object selectionSet = Activator.CreateInstance(selectionSetType);
                MethodInfo getCurrentProject = FindMethod(selectionSetType, "GetCurrentProject", new[] { typeof(bool) });
                object[] args = null;

                if (getCurrentProject != null)
                {
                    args = new object[] { false };
                }
                else
                {
                    getCurrentProject = FindMethod(selectionSetType, "GetCurrentProject", Type.EmptyTypes);
                    args = new object[0];
                }

                if (getCurrentProject != null)
                {
                    project = getCurrentProject.Invoke(selectionSet, args);

                    // Some hosts expose the bool overload but require the selection dialog path.
                    if (project == null && args.Length == 1)
                    {
                        project = getCurrentProject.Invoke(selectionSet, new object[] { true });
                    }
                }
            }
        }
        catch (Exception ex)
        {
            lookupErrors.Add("SelectionSet lookup failed: " + GetDetailedExceptionMessage(ex));
        }

        // Fallback: ask ProjectManager for currently open projects.
        if (project == null)
        {
            try
            {
                Type projectManagerType = Type.GetType("Eplan.EplApi.DataModel.ProjectManager, Eplan.EplApi.DataModelu");
                if (projectManagerType != null)
                {
                    object projectManager = Activator.CreateInstance(projectManagerType);

                    PropertyInfo currentProjectProp = FindProperty(projectManagerType, "CurrentProject", requireWritable: false);
                    if (currentProjectProp != null)
                    {
                        project = currentProjectProp.GetValue(projectManager, null);
                    }

                    if (project == null)
                    {
                        MethodInfo currentProjectDialogMethod = FindMethod(projectManagerType, "GetCurrentProjectWithDialog", Type.EmptyTypes);
                        if (currentProjectDialogMethod != null)
                        {
                            project = currentProjectDialogMethod.Invoke(projectManager, new object[0]);
                        }
                    }

                    PropertyInfo openProjectsProp = FindProperty(projectManagerType, "OpenProjects", requireWritable: false);
                    if (project == null)
                    {
                        Array openProjects = openProjectsProp != null ? openProjectsProp.GetValue(projectManager, null) as Array : null;
                        if (openProjects != null && openProjects.Length > 0)
                        {
                            project = openProjects.GetValue(0);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                lookupErrors.Add("ProjectManager lookup failed: " + GetDetailedExceptionMessage(ex));
            }
        }

        // Add path context to help diagnose lock-related failures.
        if (project == null)
        {
            try
            {
                string projectNameFromPathMap = PathMap.SubstitutePath("$(PROJECTNAME)");
                string projectPathFromPathMap = PathMap.SubstitutePath("$(PROJECTPATH)");
                lookupErrors.Add("PathMap context: PROJECTNAME='" + projectNameFromPathMap + "', PROJECTPATH='" + projectPathFromPathMap + "'.");
            }
            catch (Exception ex)
            {
                lookupErrors.Add("PathMap lookup failed: " + GetDetailedExceptionMessage(ex));
            }
        }

        // Dispose LockingStep if we created one.
        try
        {
            IDisposable disposable = lockingStep as IDisposable;
            if (disposable != null)
            {
                disposable.Dispose();
            }
        }
        catch
        {
            // Ignore cleanup errors
        }

        if (project == null)
        {
            if (lookupErrors.Count > 0)
            {
                ShowCopyableMessageDialog(
                    "Error",
                    "Could not access current project.",
                    string.Join("\n\n", lookupErrors.ToArray()));
            }
            else
            {
                ShowCopyableMessageDialog(
                    "Error",
                    "No project is currently open.",
                    "Project lookup returned no active project.");
            }
        }

        return project;
    }

    private static PropertyInfo FindProperty(Type type, string propertyName, bool requireWritable)
    {
        if (type == null || string.IsNullOrEmpty(propertyName)) return null;

        PropertyInfo[] candidates = type.GetProperties(BindingFlags.Instance | BindingFlags.Public);
        foreach (PropertyInfo prop in candidates)
        {
            if (!string.Equals(prop.Name, propertyName, StringComparison.Ordinal)) continue;

            // Ignore indexer-like properties to avoid ambiguous property matches.
            ParameterInfo[] indexParams = prop.GetIndexParameters();
            if (indexParams != null && indexParams.Length > 0) continue;

            if (requireWritable && !prop.CanWrite) continue;
            return prop;
        }

        return null;
    }

    private static MethodInfo FindMethod(Type type, string methodName, Type[] parameterTypes)
    {
        if (type == null || string.IsNullOrEmpty(methodName)) return null;
        if (parameterTypes == null) parameterTypes = Type.EmptyTypes;

        MethodInfo[] methods = type.GetMethods(BindingFlags.Instance | BindingFlags.Public);
        foreach (MethodInfo method in methods)
        {
            if (!string.Equals(method.Name, methodName, StringComparison.Ordinal)) continue;

            ParameterInfo[] parameters = method.GetParameters();
            if (parameters.Length != parameterTypes.Length) continue;

            bool match = true;
            for (int i = 0; i < parameters.Length; i++)
            {
                Type expected = parameterTypes[i];
                Type actual = parameters[i].ParameterType;

                if (expected == actual) continue;

                // Allow enum parameters from reflected nested enums by name compatibility.
                if (expected != null && actual.IsEnum && expected.IsEnum && string.Equals(expected.FullName, actual.FullName, StringComparison.Ordinal))
                {
                    continue;
                }

                match = false;
                break;
            }

            if (match) return method;
        }

        return null;
    }

    private static string GetDetailedExceptionMessage(Exception ex)
    {
        if (ex == null) return string.Empty;

        Exception root = ex;
        if (ex is TargetInvocationException && ex.InnerException != null)
        {
            root = ex.InnerException;
        }

        string message = root.Message;
        if (!string.IsNullOrEmpty(root.StackTrace))
        {
            message += "\n\n" + root.StackTrace;
        }

        return message;
    }

    private static bool TryLockObject(object obj, out string error)
    {
        error = string.Empty;
        if (obj == null)
        {
            error = "object is null";
            return false;
        }

        try
        {
            MethodInfo lockMethod = FindMethod(obj.GetType(), "LockObject", Type.EmptyTypes);
            if (lockMethod == null)
            {
                // Some reflected wrappers may not expose LockObject directly.
                // In that case rely on active LockingStep scope.
                return true;
            }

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

    private static void ShowCopyableMessageDialog(string title, string summary, string details)
    {
        using (Form form = new Form())
        {
            form.Text = title;
            form.Width = 980;
            form.Height = 560;
            form.StartPosition = FormStartPosition.CenterScreen;
            form.FormBorderStyle = FormBorderStyle.Sizable;
            form.MinimumSize = new Size(780, 460);
            form.MaximizeBox = true;
            form.MinimizeBox = true;
            form.TopMost = true;
            form.BackColor = Color.White;

            Panel header = new Panel
            {
                Dock = DockStyle.Top,
                Height = 84,
                BackColor = Color.FromArgb(29, 53, 87)
            };
            form.Controls.Add(header);

            Label summaryLabel = new Label
            {
                Left = 16,
                Top = 12,
                Width = 920,
                Height = 26,
                Font = new Font("Segoe UI", 12f, FontStyle.Bold),
                ForeColor = Color.White,
                Text = summary ?? string.Empty
            };
            header.Controls.Add(summaryLabel);

            Label subtitleLabel = new Label
            {
                Left = 16,
                Top = 44,
                Width = 920,
                Height = 20,
                Font = new Font("Segoe UI", 9f, FontStyle.Regular),
                ForeColor = Color.FromArgb(220, 230, 245),
                Text = "Details can be copied directly to share with your team."
            };
            header.Controls.Add(subtitleLabel);

            Panel footer = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 60,
                BackColor = Color.WhiteSmoke
            };
            form.Controls.Add(footer);

            Panel footerTopBorder = new Panel
            {
                Dock = DockStyle.Top,
                Height = 1,
                BackColor = Color.Gainsboro
            };
            footer.Controls.Add(footerTopBorder);

            TextBox detailsBox = new TextBox
            {
                Left = 16,
                Top = 96,
                Width = 932,
                Height = 356,
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                Multiline = true,
                ScrollBars = ScrollBars.Both,
                ReadOnly = true,
                WordWrap = false,
                Font = new Font("Consolas", 9f, FontStyle.Regular),
                BorderStyle = BorderStyle.FixedSingle,
                Text = details ?? string.Empty
            };
            form.Controls.Add(detailsBox);

            Button copyButton = new Button
            {
                Text = "Copy",
                Left = 736,
                Top = 14,
                Width = 96,
                Height = 32,
                Anchor = AnchorStyles.Right | AnchorStyles.Bottom,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(69, 123, 157),
                ForeColor = Color.White
            };
            copyButton.FlatAppearance.BorderSize = 0;
            copyButton.Click += (sender, args) =>
            {
                Clipboard.SetText((summary ?? string.Empty) + "\n\n" + (details ?? string.Empty));
            };
            footer.Controls.Add(copyButton);

            Button closeButton = new Button
            {
                Text = "Close",
                Left = 846,
                Top = 14,
                Width = 96,
                Height = 32,
                Anchor = AnchorStyles.Right | AnchorStyles.Bottom,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(52, 58, 64),
                ForeColor = Color.White,
                DialogResult = DialogResult.OK
            };
            closeButton.FlatAppearance.BorderSize = 0;
            footer.Controls.Add(closeButton);

            form.AcceptButton = closeButton;
            form.ShowDialog();
        }
    }

    private static bool IsActionableStatus(string status)
    {
        return string.Equals(status, "Mismatch", StringComparison.OrdinalIgnoreCase)
            || string.Equals(status, "Missing (rule exists)", StringComparison.OrdinalIgnoreCase);
    }

    private static void ShowValidationDialog(string projectName, List<ValidationItem> issues, int totalLocations, int ruleCount, object project, Array locations, Dictionary<string, string> functionDescriptionMap)
    {
        using (Form form = new Form())
        {
            form.Text = "Structure Description Validation - " + projectName;
            form.Width = 1280;
            form.Height = 760;
            form.StartPosition = FormStartPosition.CenterScreen;
            form.FormBorderStyle = FormBorderStyle.Sizable;
            form.MinimumSize = new Size(980, 620);
            form.MaximizeBox = true;
            form.MinimizeBox = true;
            form.TopMost = true;
            form.BackColor = Color.White;

            Panel header = new Panel
            {
                Dock = DockStyle.Top,
                Height = 92,
                BackColor = Color.FromArgb(29, 53, 87)
            };
            form.Controls.Add(header);

            Label titleLabel = new Label
            {
                Left = 16,
                Top = 10,
                Width = 960,
                Height = 30,
                Font = new Font("Segoe UI", 13f, FontStyle.Bold),
                ForeColor = Color.White,
                Text = "Structure Description Validation"
            };
            header.Controls.Add(titleLabel);

            Label projectLabel = new Label
            {
                Left = 16,
                Top = 40,
                Width = 1140,
                Height = 22,
                Font = new Font("Segoe UI", 9f, FontStyle.Regular),
                ForeColor = Color.FromArgb(220, 230, 245),
                Text = "Project: " + projectName
            };
            header.Controls.Add(projectLabel);

            Label summary = new Label
            {
                Left = 16,
                Top = 64,
                Width = 1140,
                Height = 22,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                ForeColor = Color.White,
                Text = "Locations: " + totalLocations + " | Rules: " + ruleCount + " | Issues: " + issues.Count
            };
            header.Controls.Add(summary);

            Panel contentPanel = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 10, 12, 8),
                BackColor = Color.White
            };
            form.Controls.Add(contentPanel);

            Panel footer = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 68,
                BackColor = Color.WhiteSmoke
            };
            form.Controls.Add(footer);

            Panel footerTopBorder = new Panel
            {
                Dock = DockStyle.Top,
                Height = 1,
                BackColor = Color.Gainsboro
            };
            footer.Controls.Add(footerTopBorder);

            DataGridView grid = new DataGridView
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
                Font = new Font("Segoe UI", 9f, FontStyle.Regular),
                BackgroundColor = Color.White,
                GridColor = Color.Gainsboro,
                EnableHeadersVisualStyles = false,
                ColumnHeadersHeight = 32,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None
            };

            grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(243, 246, 250);
            grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(30, 41, 59);
            grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);

            var applyCol = new DataGridViewCheckBoxColumn
            {
                Name = "Apply",
                HeaderText = "Apply",
                Width = 56
            };
            grid.Columns.Add(applyCol);

            var locationCol = new DataGridViewTextBoxColumn
            {
                Name = "LocationName",
                HeaderText = "Location Name",
                Width = 150,
                ReadOnly = true
            };
            grid.Columns.Add(locationCol);

            var identifierCol = new DataGridViewTextBoxColumn
            {
                Name = "Identifier",
                HeaderText = "Identifier",
                Width = 210,
                ReadOnly = true
            };
            grid.Columns.Add(identifierCol);

            var currentCol = new DataGridViewTextBoxColumn
            {
                Name = "CurrentDescription",
                HeaderText = "Current Description",
                Width = 290,
                ReadOnly = true
            };
            grid.Columns.Add(currentCol);

            var expectedCol = new DataGridViewTextBoxColumn
            {
                Name = "ExpectedDescription",
                HeaderText = "Expected Description (Editable)",
                Width = 320,
                ReadOnly = false
            };
            grid.Columns.Add(expectedCol);

            var statusCol = new DataGridViewTextBoxColumn
            {
                Name = "Status",
                HeaderText = "Status",
                Width = 180,
                ReadOnly = true
            };
            grid.Columns.Add(statusCol);

            Action<DataGridViewRow, string> styleRowByStatus = (row, status) =>
            {
                string statusText = SafeText(status);
                row.DefaultCellStyle.ForeColor = Color.FromArgb(45, 55, 72);

                if (statusText.StartsWith("Error", StringComparison.OrdinalIgnoreCase))
                {
                    row.DefaultCellStyle.ForeColor = Color.DarkRed;
                }
                else if (string.Equals(statusText, "Updated", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(statusText, "Already correct", StringComparison.OrdinalIgnoreCase))
                {
                    row.DefaultCellStyle.ForeColor = Color.DarkGreen;
                }
                else if (string.Equals(statusText, "Match", StringComparison.OrdinalIgnoreCase))
                {
                    row.DefaultCellStyle.ForeColor = Color.DimGray;
                }
            };

            foreach (ValidationItem issue in issues.OrderBy(i => i.Identifier))
            {
                bool actionable = IsActionableStatus(issue.Status);
                int rowIndex = grid.Rows.Add(actionable, issue.LocationName, issue.Identifier, issue.CurrentDescription, issue.ExpectedDescription, issue.Status);
                DataGridViewRow row = grid.Rows[rowIndex];
                row.Tag = issue;
                styleRowByStatus(row, issue.Status);
            }

            contentPanel.Controls.Add(grid);

            int actionableCount = issues.Count(i => IsActionableStatus(i.Status));

            Label legendLabel = new Label
            {
                Left = 16,
                Top = 24,
                Width = 560,
                Height = 22,
                Font = new Font("Segoe UI", 9f, FontStyle.Regular),
                ForeColor = Color.DimGray,
                Text = "Edit 'Expected Description' directly in the table, then tick rows to apply."
            };
            footer.Controls.Add(legendLabel);

            Button selectAllButton = new Button
            {
                Text = "Select Actionable",
                Left = 540,
                Top = 18,
                Width = 130,
                Height = 34,
                Anchor = AnchorStyles.Right | AnchorStyles.Bottom,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(45, 55, 72)
            };
            selectAllButton.FlatAppearance.BorderColor = Color.Silver;
            selectAllButton.FlatAppearance.BorderSize = 1;
            selectAllButton.Click += (sender, args) =>
            {
                foreach (DataGridViewRow row in grid.Rows)
                {
                    string status = SafeText(row.Cells["Status"].Value);
                    row.Cells["Apply"].Value = IsActionableStatus(status);
                }
            };
            footer.Controls.Add(selectAllButton);

            Button clearButton = new Button
            {
                Text = "Clear Checks",
                Left = 676,
                Top = 18,
                Width = 110,
                Height = 34,
                Anchor = AnchorStyles.Right | AnchorStyles.Bottom,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(45, 55, 72)
            };
            clearButton.FlatAppearance.BorderColor = Color.Silver;
            clearButton.FlatAppearance.BorderSize = 1;
            clearButton.Click += (sender, args) =>
            {
                foreach (DataGridViewRow row in grid.Rows)
                {
                    row.Cells["Apply"].Value = false;
                }
            };
            footer.Controls.Add(clearButton);

            Button copyButton = new Button
            {
                Text = "Copy Issues",
                Left = 792,
                Top = 18,
                Width = 120,
                Height = 34,
                Anchor = AnchorStyles.Right | AnchorStyles.Bottom,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(69, 123, 157),
                ForeColor = Color.White
            };
            copyButton.FlatAppearance.BorderSize = 0;
            copyButton.Click += (sender, args) =>
            {
                if (grid.Rows.Count == 0)
                {
                    MessageBox.Show("No issues to copy.", "Copy Issues", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                // Read directly from live ListView rows so post-apply statuses are included.
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("Location Name\tIdentifier\tCurrent Description\tExpected Description\tStatus");
                foreach (DataGridViewRow row in grid.Rows)
                {
                    sb.Append(SafeText(row.Cells["LocationName"].Value)).Append('\t')
                      .Append(SafeText(row.Cells["Identifier"].Value)).Append('\t')
                      .Append(SafeText(row.Cells["CurrentDescription"].Value)).Append('\t')
                      .Append(SafeText(row.Cells["ExpectedDescription"].Value)).Append('\t')
                      .Append(SafeText(row.Cells["Status"].Value)).AppendLine();
                }

                Clipboard.SetText(sb.ToString());
                MessageBox.Show("Issues copied to clipboard.", "Copy Issues", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };
            footer.Controls.Add(copyButton);

            Button applyButton = new Button
            {
                Text = "Apply Checked",
                Left = 918,
                Top = 18,
                Width = 130,
                Height = 34,
                Anchor = AnchorStyles.Right | AnchorStyles.Bottom,
                Enabled = grid.Rows.Count > 0,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(46, 125, 50),
                ForeColor = Color.White
            };
            applyButton.FlatAppearance.BorderSize = 0;
            applyButton.Click += (sender, args) =>
            {
                if (grid.IsCurrentCellInEditMode)
                {
                    grid.EndEdit();
                }

                var selectedExpectedByCode = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (DataGridViewRow row in grid.Rows)
                {
                    bool isChecked = row.Cells["Apply"].Value is bool && (bool)row.Cells["Apply"].Value;
                    if (!isChecked) continue;

                    string code = NormalizeCode(SafeText(row.Cells["LocationName"].Value));
                    if (string.IsNullOrWhiteSpace(code)) continue;

                    string expected = SafeText(row.Cells["ExpectedDescription"].Value);
                    selectedExpectedByCode[code] = expected;
                }

                if (selectedExpectedByCode.Count == 0)
                {
                    MessageBox.Show("No checked rows. Tick the checkbox for rows you want to apply.", "Apply", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                ApplyRunResult run = ApplyStructureDescriptions(project, locations, functionDescriptionMap, selectedExpectedByCode);

                foreach (DataGridViewRow row in grid.Rows)
                {
                    string code = NormalizeCode(SafeText(row.Cells["LocationName"].Value));
                    if (!selectedExpectedByCode.ContainsKey(code)) continue;

                    string newCurrent;
                    if (run.CurrentByCode.TryGetValue(code, out newCurrent))
                    {
                        row.Cells["CurrentDescription"].Value = newCurrent;
                    }

                    string newStatus;
                    if (run.StatusByCode.TryGetValue(code, out newStatus))
                    {
                        row.Cells["Status"].Value = newStatus;
                        styleRowByStatus(row, newStatus);

                        if (string.Equals(newStatus, "Updated", StringComparison.OrdinalIgnoreCase)
                            || string.Equals(newStatus, "Already correct", StringComparison.OrdinalIgnoreCase))
                        {
                            row.Cells["Apply"].Value = false;
                        }
                    }
                }

                summary.Text = "Locations: " + totalLocations
                    + " | Rules: " + ruleCount
                    + " | Issues: " + issues.Count
                    + " | Apply Selected: " + run.Selected
                    + " | Attempted: " + run.Attempted
                    + " | Updated: " + run.Updated
                    + " | Already: " + run.AlreadyCorrect
                    + " | Skipped: " + run.Skipped
                    + " | Errors: " + run.Errors;
            };
            footer.Controls.Add(applyButton);

            Button closeButton = new Button
            {
                Text = "Close",
                Left = 1054,
                Top = 18,
                Width = 110,
                Height = 34,
                Anchor = AnchorStyles.Right | AnchorStyles.Bottom,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(52, 58, 64),
                ForeColor = Color.White,
                DialogResult = DialogResult.OK
            };
            closeButton.FlatAppearance.BorderSize = 0;
            footer.Controls.Add(closeButton);

            form.AcceptButton = closeButton;
            form.ShowDialog();
        }
    }
    #endregion
}
}
