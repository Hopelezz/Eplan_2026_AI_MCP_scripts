using System;
using System.Collections.Generic;
using System.Drawing;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Base;
using Eplan.EplApi.DataModel;
using Eplan.EplApi.DataModel.EObjects;
using Eplan.EplApi.Gui;
using Eplan.EplApi.Scripting;

// Created by Mark Spratt

/* How to use this script:
 * 1. Copy this script into your EPLAN Scripts directory (e.g. C:\EPLAN\Scripts\)
 * 2. Open EPLAN and go to File -> Extras -> Interfaces -> Script: Load
 * 3. Select the script "ValidateProject_Extension.cs" in the file dialog and open
 * 4. Use the "Validate Project" button in Tools > Scripts
 */

/// <summary>
/// Validates that schematic content and project properties meet design standards.
/// </summary>
public class ValidateProject_Extension
{
    #region Constants
    private const string TAB_NAME    = "Tools";
    private const string GROUP_NAME  = "Scripts";
    private const string ACTION_VALIDATE  = "ValidateProject";
    private const string COMMAND_VALIDATE = "Validate Project";

    // Project property IDs — verify these against your EPLAN project properties dialog.
    private const string JOB_NUMBER_PROPERTY_ID = "10013";
    private const string CUSTOMER_PROPERTY_ID   = "10014"; // adjust if different in your EPLAN version

    // ── Project name convention ────────────────────────────────────────────
    // Format:  [F|P]####  [PlantOrMachineCode]  [Contract Name & Location]  [Type]  [Rev]
    //   F#### = Futurail project, P#### = product/machine project
    //   PlantCode (F-projects): S (Soiled), C (Clean), P (Primary), Cintas
    //   MachineCode (P-projects): DTX, WMS, Shuttle, LTron, Ryco, JWE
    //   Type: blank = standard | MOD | EXT | CU | HU
    //   Rev: last space-delimited token (also stored in property 10013)
    private static readonly Regex JOB_PREFIX_PATTERN =
        new Regex(@"^[FP]\d{4}(\s|$)", RegexOptions.IgnoreCase);

    private static readonly HashSet<string> PLANT_CODES =
        new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "S", "C", "P", "Cintas" };

    private static readonly HashSet<string> MACHINE_CODES =
        new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "DTX", "WMS", "Shuttle", "LTron", "Ryco", "JWE" };

    private static readonly HashSet<string> PROJECT_TYPES =
        new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "MOD", "EXT", "CU", "HU" };
    #endregion

    #region ValidationResult
    private class ValidationResult
    {
        public string Name    { get; private set; }
        public bool   Passed  { get; private set; }
        public string Detail  { get; private set; }

        public ValidationResult(string name, bool passed, string detail = "")
        {
            Name   = name;
            Passed = passed;
            Detail = detail;
        }
    }
    #endregion

    #region Registration
    [DeclareRegister]
    public void Register()
    {
        try
        {
            System.Threading.Thread.Sleep(100);
            SetupRibbonInterface();

            MessageBox.Show(
                "Validate Project script has been loaded successfully!\n\n" +
                "Checks performed:\n" +
                "• Project name follows [F|P]#### naming convention\n" +
                "• Job number / revision is set\n" +
                "• Customer name is filled\n" +
                "• All pages have descriptions\n" +
                "• All pages have a document type set\n" +
                "• No devices are missing function text\n\n" +
                "Find the 'Validate Project' button in Tools > Scripts.",
                "Script Loaded",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                $"Error during registration: {ex.Message}\n\nStack trace:\n{ex.StackTrace}",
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
            System.Threading.Thread.Sleep(50);

            MessageBox.Show(
                "Validate Project script removed successfully!\n\n" +
                "The 'Validate Project' button has been removed from Tools > Scripts.",
                "Script Unloaded",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }
        catch
        {
            // Silent during unregistration to avoid interfering with EPLAN shutdown
        }
    }
    #endregion

    #region Ribbon Interface Setup
    private void SetupRibbonInterface()
    {
        try
        {
            using (var ribbonBar = new RibbonBar(true))
            {
                var ribbonTab          = ribbonBar.GetTab(TAB_NAME)          ?? ribbonBar.AddTab(TAB_NAME);
                var ribbonCommandGroup = ribbonTab.GetCommandGroup(GROUP_NAME) ?? ribbonTab.AddCommandGroup(GROUP_NAME);

                var existing = ribbonCommandGroup.GetCommand(ACTION_VALIDATE);
                if (existing != null) existing.Remove();

                ribbonCommandGroup.AddCommand(COMMAND_VALIDATE, ACTION_VALIDATE, new RibbonIcon(CommandIcon.Application));
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                $"Ribbon setup error: {ex.Message}\n\nStack trace: {ex.StackTrace}",
                "Ribbon Setup Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void RemoveRibbonInterface()
    {
        try
        {
            using (var ribbonBar = new RibbonBar(true))
            {
                var ribbonTab = ribbonBar.GetTab(TAB_NAME);
                if (ribbonTab == null) return;

                var ribbonCommandGroup = ribbonTab.GetCommandGroup(GROUP_NAME);
                if (ribbonCommandGroup == null) return;

                var existing = ribbonCommandGroup.GetCommand(ACTION_VALIDATE);
                if (existing != null) existing.Remove();
            }
        }
        catch
        {
            // Silent during unregistration
        }
    }
    #endregion

    #region Main Action
    [DeclareAction(ACTION_VALIDATE)]
    public void ValidateProject()
    {
        // ── Pre-flight ─────────────────────────────────────────────────────
        string projectName = PathMap.SubstitutePath("$(PROJECTNAME)");
        if (string.IsNullOrEmpty(projectName))
        {
            MessageBox.Show(
                "No project is currently open.",
                "Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return;
        }

        // ── Open project via DataModel (read-only) ─────────────────────────
        Project project = null;
        try
        {
            SelectionSet selSet = new SelectionSet();
            project = selSet.GetCurrentProject(false);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                $"Could not access project data model:\n{ex.Message}",
                "Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return;
        }

        if (project == null)
        {
            MessageBox.Show(
                "No project is currently open.",
                "Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return;
        }

        // ── Run all checks ─────────────────────────────────────────────────
        var results = new List<ValidationResult>();
        results.AddRange(CheckProjectName(projectName));
        results.Add(CheckProjectProperty("Customer name",         CUSTOMER_PROPERTY_ID));
        results.Add(CheckPageDescriptions(project));
        results.Add(CheckPageDocumentTypes(project));
        results.Add(CheckDeviceFunctionTexts(project));

        // ── Show results ───────────────────────────────────────────────────
        ShowValidationResults(results, projectName);
    }

    [Start]
    public void Function()
    {
        ValidateProject();
    }
    #endregion

    #region Checks

    /// <summary>
    /// Validates each component of the project name convention:
    ///   [F|P]#### [PlantOrMachineCode] [Contract Name & Location] [Type] [Rev]
    /// Returns one ValidationResult per component so failures are specific.
    /// </summary>
    private IEnumerable<ValidationResult> CheckProjectName(string projectName)
    {
        string[] tokens = projectName.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);

        // ── 1. Job prefix: F#### or P#### ─────────────────────────────────
        bool hasPrefix = tokens.Length > 0 && JOB_PREFIX_PATTERN.IsMatch(tokens[0]);
        yield return new ValidationResult(
            "Job prefix (F#### / P####)",
            hasPrefix,
            hasPrefix ? tokens[0] : $"'{(tokens.Length > 0 ? tokens[0] : projectName)}' is not F#### or P####");

        if (!hasPrefix) yield break; // remaining checks are meaningless without a valid prefix

        bool isMachineProject = tokens[0].StartsWith("P", StringComparison.OrdinalIgnoreCase);
        int  contextCodeIndex = 1;

        // ── 2. Plant/Machine code ──────────────────────────────────────────
        if (isMachineProject)
        {
            bool hasMachineCode = tokens.Length > contextCodeIndex && MACHINE_CODES.Contains(tokens[contextCodeIndex]);
            yield return new ValidationResult(
                "Machine code (DTX / WMS / Shuttle / LTron / Ryco / JWE)",
                hasMachineCode,
                hasMachineCode
                    ? tokens[contextCodeIndex]
                    : (tokens.Length > contextCodeIndex
                        ? $"'{tokens[contextCodeIndex]}' is not a recognised machine code (DTX, WMS, Shuttle, LTron, Ryco, JWE)"
                        : "Machine code is missing"));
        }
        else
        {
            bool hasPlantCode = tokens.Length > contextCodeIndex && PLANT_CODES.Contains(tokens[contextCodeIndex]);
            yield return new ValidationResult(
                "Plant code (S / C / P / Cintas)",
                hasPlantCode,
                hasPlantCode
                    ? tokens[contextCodeIndex]
                    : (tokens.Length > contextCodeIndex
                        ? $"'{tokens[contextCodeIndex]}' is not a recognised plant code (S, C, P, Cintas)"
                        : "Plant code is missing"));
        }

        // ── 3. Project type token ──────────────────────────────────────────
        // Search for a known type keyword anywhere after the prefix (and plant code).
        // Blank (no type token) = standard project — also valid.
        int startAt = contextCodeIndex + 1;
        string typeToken = tokens.Skip(startAt).FirstOrDefault(t => PROJECT_TYPES.Contains(t));
        bool hasType = typeToken != null;

        int typeIndex = hasType ? Array.FindIndex(tokens, t => string.Equals(t, typeToken, StringComparison.OrdinalIgnoreCase)) : -1;

        // ── 4. Contract name + location must exist in the name ────────────
        int contractTokenCount = (typeIndex >= 0 ? typeIndex : tokens.Length) - startAt;
        bool hasContractAndLocation = contractTokenCount > 0;
        yield return new ValidationResult(
            "Contract name & location",
            hasContractAndLocation,
            hasContractAndLocation
                ? string.Join(" ", tokens.Skip(startAt).Take(contractTokenCount))
                : "Missing contract name/location segment");

        // Check for an unrecognised capitalised type-like token that isn't the revision
        // (all-caps, 2-3 chars, not a known type) — flag it as suspicious.
        string suspiciousToken = tokens.Skip(startAt)
            .FirstOrDefault(t => t.Length >= 2 && t.Length <= 3
                                 && t == t.ToUpperInvariant()
                                 && !PROJECT_TYPES.Contains(t));

        if (hasType)
        {
            yield return new ValidationResult(
                "Project type",
                true,
                typeToken);
        }
        else if (suspiciousToken != null)
        {
            yield return new ValidationResult(
                "Project type",
                false,
                $"'{suspiciousToken}' is not a recognised type — use MOD, EXT, CU, HU, or leave blank for standard");
        }
        else
        {
            // No type token present — standard project, which is valid.
            yield return new ValidationResult(
                "Project type",
                true,
                "Standard (no type suffix)");
        }

        // ── 5. Revision (from job number property, not parsed from name) ───
        yield return CheckProjectProperty("Job number / revision", JOB_NUMBER_PROPERTY_ID);
    }

    /// <summary>Reads a project property via CLI and checks it is not empty.</summary>
    private ValidationResult CheckProjectProperty(string displayName, string propertyId)
    {
        try
        {
            CommandLineInterpreter cli = new CommandLineInterpreter();
            ActionCallingContext ctx   = new ActionCallingContext();
            ctx.AddParameter("PropertyId",    propertyId);
            ctx.AddParameter("PropertyIndex", "0");
            cli.Execute("XEsGetProjectPropertyAction", ctx);

            string value = string.Empty;
            ctx.GetParameter("PropertyValue", ref value);

            bool filled = !string.IsNullOrWhiteSpace(value);
            return new ValidationResult(
                displayName,
                filled,
                filled ? value.Trim() : "Not set");
        }
        catch (Exception ex)
        {
            return new ValidationResult(displayName, false, $"Error reading property {propertyId}: {ex.Message}");
        }
    }

    /// <summary>Every page must have a non-blank description.</summary>
    private ValidationResult CheckPageDescriptions(Project project)
    {
        var missing = new List<string>();
        try
        {
            foreach (Page page in project.Pages)
            {
                string desc = page.Properties.PAGE_DESCRIPTION.ToString();
                if (string.IsNullOrWhiteSpace(desc))
                    missing.Add(page.Name);
            }
        }
        catch (Exception ex)
        {
            return new ValidationResult("Page descriptions", false, $"Error reading pages: {ex.Message}");
        }

        bool passed = missing.Count == 0;
        return new ValidationResult(
            "Page descriptions",
            passed,
            passed
                ? $"All {project.Pages.Length} pages have descriptions"
                : BuildPageList(missing, "missing description"));
    }

    /// <summary>Every page must have a document type set (not unknown/undefined).</summary>
    private ValidationResult CheckPageDocumentTypes(Project project)
    {
        var missing = new List<string>();
        try
        {
            foreach (Page page in project.Pages)
            {
                // PageType == 0 means the type is not set / unknown in EPLAN
                int pageType = (int)page.Properties.PAGE_TYPE;
                if (pageType <= 0)
                    missing.Add(page.Name);
            }
        }
        catch (Exception ex)
        {
            return new ValidationResult("Page document types", false, $"Error reading pages: {ex.Message}");
        }

        bool passed = missing.Count == 0;
        return new ValidationResult(
            "Page document types",
            passed,
            passed
                ? $"All {project.Pages.Length} pages have document types"
                : BuildPageList(missing, "missing document type"));
    }

    /// <summary>
    /// All main functions (especially terminals) must have a function text.
    /// Terminals most commonly appear without one when placed from generic symbols.
    /// </summary>
    private ValidationResult CheckDeviceFunctionTexts(Project project)
    {
        var missing = new List<string>();
        try
        {
            DMObjectsFinder finder    = new DMObjectsFinder(project);
            Function[]      functions = finder.GetFunctions(new FunctionPropertyList());

            foreach (Function func in functions)
            {
                if (!func.IsMainFunction) continue;

                string funcText = func.Properties.FUNC_TEXT.ToString();
                if (string.IsNullOrWhiteSpace(funcText))
                    missing.Add(func.Name);
            }
        }
        catch (Exception ex)
        {
            return new ValidationResult("Device function texts", false, $"Error reading functions: {ex.Message}");
        }

        bool passed = missing.Count == 0;
        return new ValidationResult(
            "Device function texts",
            passed,
            passed
                ? "All devices have function texts"
                : BuildPageList(missing, "missing function text"));
    }

    /// <summary>Formats a list of offending items into a readable detail string.</summary>
    private static string BuildPageList(List<string> items, string reason)
    {
        const int MAX_SHOWN = 5;
        string truncated = items.Count > MAX_SHOWN ? $"… +{items.Count - MAX_SHOWN} more" : string.Empty;
        return $"{items.Count} item(s) {reason}: {string.Join(", ", items.Take(MAX_SHOWN))}{truncated}";
    }

    #endregion

    #region Results Dialog
    private void ShowValidationResults(List<ValidationResult> results, string projectName)
    {
        int  passCount = results.Count(r => r.Passed);
        bool allPassed = passCount == results.Count;

        const int ROW_HEIGHT   = 46;
        const int LEFT_ICON    = 18;
        const int LEFT_NAME    = 44;
        const int LEFT_DETAIL  = 210;
        const int WIDTH_NAME   = 160;
        const int WIDTH_DETAIL = 320;

        int formHeight = 70 + results.Count * ROW_HEIGHT + 55;

        using (Form form = new Form())
        {
            form.Text            = $"Project Validation — {projectName}";
            form.Width           = 580;
            form.Height          = formHeight;
            form.StartPosition   = FormStartPosition.CenterScreen;
            form.FormBorderStyle = FormBorderStyle.FixedDialog;
            form.MaximizeBox     = false;
            form.MinimizeBox     = false;
            form.TopMost         = true;

            int y = 16;

            // Summary
            form.Controls.Add(new Label
            {
                Text      = allPassed
                                ? $"✔  All {results.Count} checks passed."
                                : $"✘  {passCount} of {results.Count} checks passed — see details below.",
                Location  = new Point(16, y),
                Width     = 530,
                Height    = 22,
                Font      = new Font(SystemFonts.DefaultFont, FontStyle.Bold),
                ForeColor = allPassed ? Color.DarkGreen : Color.Firebrick
            });
            y += 32;

            // Divider
            form.Controls.Add(new Label
            {
                Location  = new Point(16, y),
                Width     = 530,
                Height    = 1,
                BorderStyle = BorderStyle.FixedSingle
            });
            y += 10;

            // Per-check rows
            Font boldFont   = new Font(SystemFonts.DefaultFont, FontStyle.Bold);
            Font symbolFont = new Font(SystemFonts.DefaultFont.FontFamily, 11, FontStyle.Bold);

            foreach (var result in results)
            {
                form.Controls.Add(new Label
                {
                    Text      = result.Passed ? "✔" : "✘",
                    Location  = new Point(LEFT_ICON, y),
                    Width     = 22,
                    Height    = ROW_HEIGHT,
                    ForeColor = result.Passed ? Color.Green : Color.Firebrick,
                    Font      = symbolFont
                });

                form.Controls.Add(new Label
                {
                    Text      = result.Name,
                    Location  = new Point(LEFT_NAME, y + 2),
                    Width     = WIDTH_NAME,
                    Height    = ROW_HEIGHT,
                    Font      = boldFont
                });

                form.Controls.Add(new Label
                {
                    Text      = result.Detail,
                    Location  = new Point(LEFT_DETAIL, y + 2),
                    Width     = WIDTH_DETAIL,
                    Height    = ROW_HEIGHT,
                    ForeColor = result.Passed ? Color.DimGray : Color.Firebrick
                });

                y += ROW_HEIGHT;
            }

            y += 8;

            // Close button
            Button closeButton = new Button
            {
                Text         = "Close",
                Location     = new Point(462, y),
                Width        = 84,
                DialogResult = DialogResult.OK
            };
            form.Controls.Add(closeButton);
            form.AcceptButton = closeButton;
            form.ShowDialog();
        }
    }
    #endregion
}
