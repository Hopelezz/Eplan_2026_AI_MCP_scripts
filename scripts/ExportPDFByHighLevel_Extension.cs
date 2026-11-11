using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Text.RegularExpressions;
using Eplan.EplApi.Gui;

/// <summary>
/// Exports one PDF per high-level function group (=...) from the active project.
/// Each PDF contains only the pages that belong to that specific high-level group.
/// </summary>
public class ExportPDFByHighLevel_Extension
{
    private const string TAB_NAME_EN = "Tools";
    private const string TAB_NAME_DE = "Extras";
    private const string GROUP_NAME = "Scripts";
    private const string ACTION_EXPORT_PDF_BY_HIGHLEVEL = "ExportPDFByHighLevel";
    private const string COMMAND_EXPORT_PDF_BY_HIGHLEVEL = "Export PDF by HighLevel";
    private const string DEFAULT_PDF_SCHEME = "EPLAN_default_value";

    [DeclareRegister]
    public void Register()
    {
        try
        {
            System.Threading.Thread.Sleep(100);
            SetupRibbonInterface();

            MessageBox.Show(
                "Export PDF by HighLevel script has been loaded successfully!\n\n" +
                "Find the 'Export PDF by HighLevel' button in Tools > Scripts.",
                "Script Loaded",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information
            );
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                string.Format("Error during registration: {0}", ex.Message),
                "Registration Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
        }
    }

    [DeclareUnregister]
    public void UnRegister()
    {
        try
        {
            RemoveRibbonInterface();
            System.Threading.Thread.Sleep(50);
        }
        catch
        {
            // Avoid blocking EPLAN shutdown/unload on ribbon cleanup errors.
        }
    }

    [DeclareAction(ACTION_EXPORT_PDF_BY_HIGHLEVEL)]
    public void ExportPDFByHighLevel()
    {
        string projectName = PathMap.SubstitutePath("$(PROJECTNAME)");
        string projectPath = PathMap.SubstitutePath("$(PROJECTPATH)");
        string docPath = PathMap.SubstitutePath("$(DOC)");

        if (string.IsNullOrWhiteSpace(projectName) || string.IsNullOrWhiteSpace(projectPath))
        {
            MessageBox.Show(
                "No project is currently open.",
                "Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
            return;
        }

        if (string.IsNullOrWhiteSpace(docPath) || !Directory.Exists(docPath))
        {
            MessageBox.Show(
                "The project's DOC folder could not be resolved.",
                "Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
            return;
        }

        string projectLookupDetails;
        object project = GetCurrentProjectObject(projectPath, out projectLookupDetails);
        if (project == null)
        {
            MessageBox.Show(
                "Could not access the currently open project.\n\n" +
                "Details:\n" + projectLookupDetails,
                "Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
            return;
        }

        int excludedPagesWithoutHighLevel;
        Dictionary<string, List<string>> pagesByHighLevel = CollectPagesByHighLevel(project, out excludedPagesWithoutHighLevel);
        if (pagesByHighLevel.Count == 0)
        {
            MessageBox.Show(
                "No pages with a high-level function group were found in this project.",
                "No High-Level Groups Found",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information
            );
            return;
        }

        int exportedCount = 0;
        int skippedCount = 0;
        int failedCount = 0;

        try
        {
            using (Progress progress = new Progress("Export PDF by HighLevel"))
            {
                progress.SetAllowCancel(false);
                progress.ShowImmediately();

                int groupIndex = 0;
                foreach (KeyValuePair<string, List<string>> kvp in pagesByHighLevel)
                {
                    groupIndex++;
                    string highLevel = kvp.Key;
                    List<string> pageNames = kvp.Value;

                    progress.BeginPart(100, string.Format("Exporting {0}/{1}: {2}", groupIndex, pagesByHighLevel.Count, highLevel));

                    string sanitizedBaseName = SanitizeFileName(highLevel);
                    if (string.IsNullOrWhiteSpace(sanitizedBaseName))
                    {
                        failedCount++;
                        progress.EndPart(false);
                        continue;
                    }

                    string fullPdfPath = Path.Combine(docPath, sanitizedBaseName + ".pdf");
                    if (!PrepareExportFile(fullPdfPath))
                    {
                        skippedCount++;
                        progress.EndPart(true);
                        continue;
                    }

                    bool success = ExportPagesToPdf(docPath, sanitizedBaseName, pageNames);
                    if (success)
                        exportedCount++;
                    else
                        failedCount++;

                    progress.EndPart(success);
                }
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                string.Format("Error during grouped PDF export: {0}", ex.Message),
                "Export Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
            return;
        }

        MessageBox.Show(
            "High-level PDF export complete.\n\n" +
            "Groups found: " + pagesByHighLevel.Count + "\n" +
            "Exported: " + exportedCount + "\n" +
            "Skipped: " + skippedCount + "\n" +
            "Failed: " + failedCount + "\n" +
            "Pages without high-level group: " + excludedPagesWithoutHighLevel + "\n\n" +
            "Output folder: " + docPath,
            "Export Complete",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information
        );
    }

    [Start]
    public void Function()
    {
        ExportPDFByHighLevel();
    }

    private Dictionary<string, List<string>> CollectPagesByHighLevel(object project, out int excludedPagesWithoutHighLevel)
    {
        var result = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
        excludedPagesWithoutHighLevel = 0;

        object pagesObj = GetPropertyValue(project, "Pages");
        Array pages = pagesObj as Array;
        if (pages == null)
            return result;

        foreach (object page in pages)
        {
            if (page == null)
                continue;

            string pageName = GetText(GetPropertyValue(page, "Name"));
            if (string.IsNullOrWhiteSpace(pageName))
                continue;

            string highLevel = ExtractHighLevelFromPageName(pageName);
            if (string.IsNullOrWhiteSpace(highLevel))
            {
                excludedPagesWithoutHighLevel++;
                continue;
            }

            List<string> groupedPages;
            if (!result.TryGetValue(highLevel, out groupedPages))
            {
                groupedPages = new List<string>();
                result.Add(highLevel, groupedPages);
            }

            groupedPages.Add(pageName.Trim());
        }

        return result;
    }

    private object GetCurrentProjectObject(string projectPath, out string details)
    {
        List<string> steps = new List<string>();
        object project = null;
        try
        {
            Type selectionSetType = Type.GetType("Eplan.EplApi.HEServices.SelectionSet, Eplan.EplApi.HEServicesu");
            steps.Add("SelectionSet (qualified): " + (selectionSetType != null ? "found" : "not found"));
            if (selectionSetType == null)
                selectionSetType = FindType("Eplan.EplApi.HEServices.SelectionSet");
            steps.Add("SelectionSet (FindType): " + (selectionSetType != null ? "found" : "not found"));

            if (selectionSetType != null)
            {
                object selectionSet = Activator.CreateInstance(selectionSetType);
                MethodInfo method = FindMethod(selectionSetType, "GetCurrentProject", new Type[] { typeof(bool) });
                steps.Add("GetCurrentProject(bool): " + (method != null ? "found" : "not found"));
                if (method != null)
                {
                    try
                    {
                        project = method.Invoke(selectionSet, new object[] { false });
                        steps.Add("GetCurrentProject(false): " + (project != null ? "project" : "null"));
                    }
                    catch (Exception ex)
                    {
                        steps.Add("GetCurrentProject(false) exception: " + GetExceptionText(ex));
                    }

                    if (project == null)
                    {
                        try
                        {
                            project = method.Invoke(selectionSet, new object[] { true });
                            steps.Add("GetCurrentProject(true): " + (project != null ? "project" : "null"));
                        }
                        catch (Exception ex)
                        {
                            steps.Add("GetCurrentProject(true) exception: " + GetExceptionText(ex));
                        }
                    }
                }

                if (project == null)
                {
                    method = FindMethod(selectionSetType, "GetCurrentProject", Type.EmptyTypes);
                    steps.Add("GetCurrentProject(): " + (method != null ? "found" : "not found"));
                    if (method != null)
                    {
                        try
                        {
                            project = method.Invoke(selectionSet, new object[0]);
                            steps.Add("GetCurrentProject() result: " + (project != null ? "project" : "null"));
                        }
                        catch (Exception ex)
                        {
                            steps.Add("GetCurrentProject() exception: " + GetExceptionText(ex));
                        }
                    }
                }

                if (project == null)
                {
                    PropertyInfo currentProjectProperty = FindProperty(selectionSetType, "CurrentProject", false);
                    steps.Add("SelectionSet.CurrentProject: " + (currentProjectProperty != null ? "found" : "not found"));
                    if (currentProjectProperty != null)
                    {
                        try
                        {
                            project = currentProjectProperty.GetValue(selectionSet, null);
                            steps.Add("SelectionSet.CurrentProject result: " + (project != null ? "project" : "null"));
                        }
                        catch (Exception ex)
                        {
                            steps.Add("SelectionSet.CurrentProject exception: " + GetExceptionText(ex));
                        }
                    }
                }
            }

            if (project != null)
            {
                details = "Project resolved from SelectionSet.";
                return project;
            }

            Type projectManagerType = Type.GetType("Eplan.EplApi.DataModel.ProjectManager, Eplan.EplApi.DataModelu");
            steps.Add("ProjectManager (qualified): " + (projectManagerType != null ? "found" : "not found"));
            if (projectManagerType == null)
                projectManagerType = FindType("Eplan.EplApi.DataModel.ProjectManager");
            steps.Add("ProjectManager (FindType): " + (projectManagerType != null ? "found" : "not found"));

            if (projectManagerType != null)
            {
                object projectManager = Activator.CreateInstance(projectManagerType);

                PropertyInfo currentProjectProperty = FindProperty(projectManagerType, "CurrentProject", false);
                steps.Add("ProjectManager.CurrentProject: " + (currentProjectProperty != null ? "found" : "not found"));
                if (currentProjectProperty != null)
                {
                    try
                    {
                        project = currentProjectProperty.GetValue(projectManager, null);
                        steps.Add("ProjectManager.CurrentProject result: " + (project != null ? "project" : "null"));
                    }
                    catch (Exception ex)
                    {
                        steps.Add("ProjectManager.CurrentProject exception: " + GetExceptionText(ex));
                    }
                }

                if (project == null)
                {
                    PropertyInfo openProjectsProperty = FindProperty(projectManagerType, "OpenProjects", false);
                    steps.Add("ProjectManager.OpenProjects: " + (openProjectsProperty != null ? "found" : "not found"));
                    Array openProjects = null;
                    if (openProjectsProperty != null)
                    {
                        try
                        {
                            openProjects = openProjectsProperty.GetValue(projectManager, null) as Array;
                        }
                        catch (Exception ex)
                        {
                            steps.Add("ProjectManager.OpenProjects exception: " + GetExceptionText(ex));
                        }
                    }
                    steps.Add("OpenProjects count: " + (openProjects != null ? openProjects.Length.ToString() : "null"));
                    if (openProjects != null && openProjects.Length > 0)
                        project = openProjects.GetValue(0);
                }

                if (project == null && !string.IsNullOrWhiteSpace(projectPath))
                {
                    MethodInfo openProjectMethod = FindMethod(projectManagerType, "OpenProject", new Type[] { typeof(string) });
                    steps.Add("ProjectManager.OpenProject(string): " + (openProjectMethod != null ? "found" : "not found"));
                    if (openProjectMethod != null)
                    {
                        try
                        {
                            project = openProjectMethod.Invoke(projectManager, new object[] { projectPath });
                            steps.Add("OpenProject(projectPath) result: " + (project != null ? "project" : "null"));
                        }
                        catch (Exception ex)
                        {
                            steps.Add("OpenProject(projectPath) exception: " + ex.Message);
                        }
                    }
                }
            }

            steps.Add("PROJECTNAME: " + (PathMap.SubstitutePath("$(PROJECTNAME)") ?? string.Empty));
            steps.Add("PROJECTPATH: " + (PathMap.SubstitutePath("$(PROJECTPATH)") ?? string.Empty));

            details = string.Join("\n", steps.ToArray());
            return project;
        }
        catch (Exception ex)
        {
            steps.Add("GetCurrentProjectObject exception: " + ex.Message);
            details = string.Join("\n", steps.ToArray());
            return null;
        }
    }

    private PropertyInfo FindProperty(Type type, string propertyName, bool requireWritable)
    {
        if (type == null || string.IsNullOrWhiteSpace(propertyName))
            return null;

        foreach (PropertyInfo property in type.GetProperties(BindingFlags.Instance | BindingFlags.Public))
        {
            if (!string.Equals(property.Name, propertyName, StringComparison.Ordinal))
                continue;
            if (property.GetIndexParameters().Length > 0)
                continue;
            if (requireWritable && !property.CanWrite)
                continue;

            return property;
        }

        return null;
    }

    private string GetExceptionText(Exception ex)
    {
        if (ex == null)
            return string.Empty;

        Exception current = ex;
        while (current.InnerException != null)
            current = current.InnerException;

        return current.GetType().Name + ": " + current.Message;
    }

    private MethodInfo FindMethod(Type type, string methodName, Type[] parameterTypes)
    {
        if (type == null || string.IsNullOrWhiteSpace(methodName))
            return null;

        if (parameterTypes == null)
            parameterTypes = Type.EmptyTypes;

        foreach (MethodInfo method in type.GetMethods(BindingFlags.Instance | BindingFlags.Public))
        {
            if (!string.Equals(method.Name, methodName, StringComparison.Ordinal))
                continue;

            ParameterInfo[] parameters = method.GetParameters();
            if (parameters.Length != parameterTypes.Length)
                continue;

            bool isMatch = true;
            for (int i = 0; i < parameters.Length; i++)
            {
                if (parameters[i].ParameterType != parameterTypes[i])
                {
                    isMatch = false;
                    break;
                }
            }

            if (isMatch)
                return method;
        }

        return null;
    }

    private Type FindType(string fullTypeName)
    {
        if (string.IsNullOrWhiteSpace(fullTypeName))
            return null;

        try
        {
            Type direct = Type.GetType(fullTypeName, false, true);
            if (direct != null)
                return direct;

            string[] knownAssemblies = new string[]
            {
                "Eplan.EplApi.HEServicesu",
                "Eplan.EplApi.DataModelu",
                "Eplan.EplApi.Baseu",
                "Eplan.EplApi.AFu"
            };

            foreach (string assemblyName in knownAssemblies)
            {
                try
                {
                    Assembly asm = Assembly.Load(assemblyName);
                    if (asm == null)
                        continue;

                    Type loadedType = asm.GetType(fullTypeName, false, true);
                    if (loadedType != null)
                        return loadedType;
                }
                catch
                {
                    // Continue with other lookup methods.
                }
            }

            foreach (Assembly assembly in AppDomain.CurrentDomain.GetAssemblies())
            {
                Type resolved = assembly.GetType(fullTypeName, false, true);
                if (resolved != null)
                    return resolved;
            }
        }
        catch
        {
            return null;
        }

        return null;
    }

    private object GetPropertyValue(object target, string propertyName)
    {
        if (target == null || string.IsNullOrWhiteSpace(propertyName))
            return null;

        try
        {
            PropertyInfo property = target.GetType().GetProperty(propertyName);
            if (property == null)
                return null;

            return property.GetValue(target, null);
        }
        catch
        {
            return null;
        }
    }

    private string GetText(object value)
    {
        if (value == null)
            return string.Empty;

        try
        {
            return value.ToString().Trim();
        }
        catch
        {
            return string.Empty;
        }
    }

    private string ExtractHighLevelFromPageName(string pageName)
    {
        if (string.IsNullOrWhiteSpace(pageName))
            return string.Empty;

        // Matches high-level group at start, e.g. "=EA3007.1" from "=EA3007.1+MLA1&EFS/1".
        Match match = Regex.Match(pageName.Trim(), @"^(=[^+&/]+)");
        if (!match.Success)
            return string.Empty;

        return match.Groups[1].Value.Trim();
    }

    private bool ExportPagesToPdf(string docPath, string fileBaseName, List<string> pageNames)
    {
        if (pageNames == null || pageNames.Count == 0)
            return false;

        string fullFilePath = Path.Combine(docPath, fileBaseName + ".pdf");

        try
        {
            CommandLineInterpreter cli = new CommandLineInterpreter();
            ActionCallingContext context = new ActionCallingContext();

            context.AddParameter("TYPE", "PDFPAGESSCHEME");
            context.AddParameter("EXPORTFILE", Path.Combine(docPath, fileBaseName));
            context.AddParameter("EXPORTSCHEME", DEFAULT_PDF_SCHEME);

            for (int i = 0; i < pageNames.Count; i++)
            {
                string parameterName = "PAGENAME" + (i + 1).ToString();
                context.AddParameter(parameterName, pageNames[i]);
            }

            cli.Execute("export", context);

            return File.Exists(fullFilePath);
        }
        catch
        {
            return false;
        }
    }

    private bool PrepareExportFile(string filePath)
    {
        if (!File.Exists(filePath))
            return true;

        DialogResult result = MessageBox.Show(
            "The PDF file already exists:\n" + filePath + "\n\nDo you want to overwrite it?",
            "File Already Exists",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question
        );

        if (result == DialogResult.No)
            return false;

        try
        {
            File.Delete(filePath);
            System.Threading.Thread.Sleep(100);

            if (File.Exists(filePath))
            {
                MessageBox.Show(
                    "File deletion failed - file still exists. Export for this high-level was skipped.",
                    "Delete Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                return false;
            }

            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Could not delete existing file: " + ex.Message + "\n\n" +
                "Please close the file in any PDF viewer and try again.",
                "Delete Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
            return false;
        }
    }

    private string SanitizeFileName(string value)
    {
        if (string.IsNullOrWhiteSpace(value))
            return string.Empty;

        string trimmed = value.Trim();
        string sanitized = Regex.Replace(trimmed, "[\\\\/:*?\"<>|]", "_");

        return sanitized.Trim();
    }

    private void SetupRibbonInterface()
    {
        using (RibbonBar ribbonBar = new RibbonBar(true))
        {
            RibbonTab ribbonTab = ribbonBar.GetTab(TAB_NAME_EN) ?? ribbonBar.AddTab(TAB_NAME_EN);
            RibbonCommandGroup commandGroup = ribbonTab.GetCommandGroup(GROUP_NAME) ?? ribbonTab.AddCommandGroup(GROUP_NAME);

            RibbonCommand existing = commandGroup.GetCommand(ACTION_EXPORT_PDF_BY_HIGHLEVEL);
            if (existing != null)
                existing.Remove();

            commandGroup.AddCommand(
                COMMAND_EXPORT_PDF_BY_HIGHLEVEL,
                ACTION_EXPORT_PDF_BY_HIGHLEVEL,
                new RibbonIcon(CommandIcon.Application)
            );
        }
    }

    private void RemoveRibbonInterface()
    {
        using (RibbonBar ribbonBar = new RibbonBar(true))
        {
            RibbonTab ribbonTab = ribbonBar.GetTab(TAB_NAME_EN);
            if (ribbonTab == null)
                ribbonTab = ribbonBar.GetTab(TAB_NAME_DE);
            if (ribbonTab == null)
                return;

            RibbonCommandGroup commandGroup = ribbonTab.GetCommandGroup(GROUP_NAME);
            if (commandGroup == null)
                return;

            RibbonCommand existing = commandGroup.GetCommand(ACTION_EXPORT_PDF_BY_HIGHLEVEL);
            if (existing != null)
                existing.Remove();
        }
    }
}
