using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using Eplan.EplApi.Base;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Scripting;
using Eplan.EplApi.Gui;

/// <summary>
/// Extension for exporting EPLAN projects to PDF by scheme with options for reports and naming conventions.
/// Provides both "Export PDF Rev" and "Export PDF by Scheme" actions.
/// </summary>
public class ExportPDFByScheme_Extension
{
    #region Constants
    private const string TAB_NAME_EN = "Tools";
    private const string TAB_NAME_DE = "Extras";
    private const string GROUP_NAME = "Scripts";
    private const string ACTION_EXPORT_PDF_REV = "ExportPDFRev";
    private const string ACTION_EXPORT_PDF_BY_SCHEME = "ExportPDFByScheme";
    private const string COMMAND_PDF_REV = "Export PDF Rev";
    private const string COMMAND_PDF_BY_SCHEME = "Export PDF by Scheme";
    private const string JOB_NUMBER_PROPERTY_ID = "10013";
    #endregion

    #region Registration
    [DeclareRegister]
    public void Register()
    {
        try
        {
            // Small delay to ensure EPLAN is ready
            System.Threading.Thread.Sleep(100);
            
            SetupRibbonInterface();
            
            MessageBox.Show(
                "Export PDF Rev script has been loaded successfully!\n\n" +
                "Find the 'Export PDF Rev' button in Tools > Scripts\n\n",
                "Script Loaded",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information
            );
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                string.Format("Error during registration: {0}\n\nStack trace:\n{1}", ex.Message, ex.StackTrace),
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
            
            // Small delay to allow cleanup to complete
            System.Threading.Thread.Sleep(50);
            
            MessageBox.Show(
                "Export PDF Rev script removed successfully!\n\n" +
                "The 'Export PDF Rev' button has been removed from Tools > Scripts.\n" +
                "Other script buttons remain unaffected.",
                "Script Unloaded",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information
            );
        }
        catch (Exception ex)
        {
            // During unregistration, we still want to show critical errors
            // but we'll be less verbose to avoid interfering with shutdown
            if (ex.Message.Contains("critical") || ex.Message.Contains("fatal"))
            {
                MessageBox.Show(
                    string.Format("Critical error during unregistration: {0}", ex.Message),
                    "Unregistration Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );
            }
        }
    }
    #endregion

    #region Ribbon Interface Setup
    /// <summary>
    /// Gets the localized tab name for the ribbon
    /// </summary>
    private MultiLangString GetTabName()
    {
        MultiLangString tabName = new MultiLangString();
        tabName.AddString(ISOCode.Language.L_de_DE, TAB_NAME_DE);
        tabName.AddString(ISOCode.Language.L_en_US, TAB_NAME_EN);
        return tabName;
    }

    /// <summary>
    /// Sets up the ribbon interface with PDF export buttons
    /// </summary>
    private void SetupRibbonInterface()
    {
        try
        {
            using (var ribbonBar = new RibbonBar(true))
            {
                var ribbonTab = ribbonBar.GetTab(GetTabName()) ?? ribbonBar.AddTab(GetTabName());
                var ribbonCommandGroup = ribbonTab.GetCommandGroup(GROUP_NAME) ?? ribbonTab.AddCommandGroup(GROUP_NAME);

                // Remove existing commands to prevent duplicates on script reload
                var existingRevCmd = ribbonCommandGroup.GetCommand(ACTION_EXPORT_PDF_REV);
                if (existingRevCmd != null) existingRevCmd.Remove();
                
                var existingSchemeCmd = ribbonCommandGroup.GetCommand(ACTION_EXPORT_PDF_BY_SCHEME);
                if (existingSchemeCmd != null) existingSchemeCmd.Remove();

                ribbonCommandGroup.AddCommand(COMMAND_PDF_REV, ACTION_EXPORT_PDF_REV, new RibbonIcon(CommandIcon.Application));
                ribbonCommandGroup.AddCommand(COMMAND_PDF_BY_SCHEME, ACTION_EXPORT_PDF_BY_SCHEME, new RibbonIcon(CommandIcon.Application));
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                string.Format("Ribbon setup error: {0}\n\nStack trace: {1}", ex.Message, ex.StackTrace),
                "Ribbon Setup Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    /// <summary>
    /// Removes this script's commands from the ribbon interface
    /// </summary>
    private void RemoveRibbonInterface()
    {
        try
        {
            using (var ribbonBar = new RibbonBar(true))
            {
                var ribbonTab = ribbonBar.GetTab(GetTabName());
                if (ribbonTab == null) return;

                var ribbonCommandGroup = ribbonTab.GetCommandGroup(GROUP_NAME);
                if (ribbonCommandGroup == null) return;

                var existingRevCmd = ribbonCommandGroup.GetCommand(ACTION_EXPORT_PDF_REV);
                if (existingRevCmd != null) existingRevCmd.Remove();
                
                var existingSchemeCmd = ribbonCommandGroup.GetCommand(ACTION_EXPORT_PDF_BY_SCHEME);
                if (existingSchemeCmd != null) existingSchemeCmd.Remove();
            }
        }
        catch
        {
            // Silent catch during unregistration to avoid interfering with EPLAN shutdown
        }
    }
    #endregion

    #region Main Action Methods

    [DeclareAction(ACTION_EXPORT_PDF_BY_SCHEME)]
    public void ExportPDFByScheme()
    {
        // ── Pre-flight checks ──────────────────────────────────────────────
        if (!GetProjectInfo(out string projectName, out string projectPath))
            return;

        if (!GetRevision(out string revision))
            return;

        string[] schemes = new string[] { "Default", "Production", "Software", "Installation", "Only Revision" };
        string[] selectedSchemes = PromptForSchemes(schemes);
        if (selectedSchemes == null || selectedSchemes.Length == 0)
            return;

        if (!PromptGenerateReports(out bool shouldGenerateReports))
            return;

        // ── Main work ──────────────────────────────────────────────────────
        var generatedFiles = new List<string>();
        string docPath = PathMap.SubstitutePath("$(DOC)");

        try
        {
            if (shouldGenerateReports)
            {
                if (!GenerateProjectReports())
                {
                    if (MessageBox.Show(
                        "Project reports generation failed or was cancelled.\n\nDo you want to continue with PDF export anyway?",
                        "Reports Generation Issue",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Warning) == DialogResult.No)
                    {
                        return;
                    }
                }
            }

            foreach (var schemeName in selectedSchemes)
            {
                string pdfFileName = BuildPdfFileName(projectName, schemeName, revision);
                if (ExportProjectToPDFByScheme(pdfFileName, schemeName))
                {
                    string fullFilePath = Path.Combine(docPath, pdfFileName + ".pdf");
                    if (File.Exists(fullFilePath))
                        generatedFiles.Add(fullFilePath);
                }
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Error during PDF export: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }

        // ── Post-completion ───────────────────────────────────────────────
        if (generatedFiles.Count > 0)
        {
            ShowExportCompleteDialogMultiple(generatedFiles, docPath);
        }
        else
        {
            MessageBox.Show("No PDF files were generated.", "Export Complete", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }

    [DeclareAction(ACTION_EXPORT_PDF_REV)]
    public void ExportPDFRev()
    {
        // ── Pre-flight checks ──────────────────────────────────────────────
        if (!GetProjectInfo(out string projectName, out string projectPath))
            return;

        if (!GetRevision(out string revision))
            return;

        if (!PromptGenerateReports(out bool shouldGenerateReports))
            return;

        // ── Main work ──────────────────────────────────────────────────────
        try
        {
            if (shouldGenerateReports)
            {
                if (!GenerateProjectReports())
                {
                    if (MessageBox.Show(
                        "Project reports generation failed or was cancelled.\n\nDo you want to continue with PDF export anyway?",
                        "Reports Generation Issue",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Warning) == DialogResult.No)
                    {
                        return;
                    }
                }
            }

            string pdfFileName = $"{projectName.Trim()} {revision.Trim()}";
            ExportProjectToPDFDefault(pdfFileName);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Error during PDF export: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    [Start]
    public void Function()
    {
        ExportPDFRev();
    }

    #endregion

    #region Preflight Check Helpers

    /// <summary>
    /// Gets project information from EPLAN
    /// </summary>
    /// <returns>True if project info retrieved successfully</returns>
    private bool GetProjectInfo(out string projectName, out string projectPath)
    {
        projectName = PathMap.SubstitutePath("$(PROJECTNAME)");
        projectPath = PathMap.SubstitutePath("$(PROJECTPATH)");

        if (string.IsNullOrEmpty(projectName) || string.IsNullOrEmpty(projectPath))
        {
            MessageBox.Show(
                "No project is currently open.",
                "Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return false;
        }
        return true;
    }

    /// <summary>
    /// Gets or prompts for project revision
    /// </summary>
    /// <returns>True if revision obtained, false if cancelled</returns>
    private bool GetRevision(out string revision)
    {
        revision = ExtractRevisionFromJobNumber();
        
        if (string.IsNullOrEmpty(revision))
        {
            revision = PromptForRevision();
            if (string.IsNullOrEmpty(revision))
                return false; // User cancelled
        }
        return true;
    }

    /// <summary>
    /// Prompts user whether to generate reports
    /// </summary>
    /// <returns>True if user didn't cancel, false otherwise</returns>
    private bool PromptGenerateReports(out bool shouldGenerate)
    {
        DialogResult result = MessageBox.Show(
            "Do you want to generate project reports before exporting the PDF?\n\n" +
            "• Yes: Generate reports first, then export PDF\n" +
            "• No: Export PDF only (faster)\n" +
            "• Cancel: Cancel the operation",
            "Generate Reports?",
            MessageBoxButtons.YesNoCancel,
            MessageBoxIcon.Question);

        shouldGenerate = (result == DialogResult.Yes);
        return (result != DialogResult.Cancel);
    }

    #endregion

    #region PDF Export Helpers

    /// <summary>
    /// Builds the PDF filename based on project name, scheme, and revision
    /// </summary>
    private string BuildPdfFileName(string projectName, string schemeName, string revision)
    {
        if (IsDefaultScheme(schemeName))
            return $"{projectName.Trim()} {revision.Trim()}";
        else
            return $"{projectName.Trim()} ({schemeName}) {revision.Trim()}";
    }

    /// <summary>
    /// Exports project to PDF by specific scheme
    /// </summary>
    private bool ExportProjectToPDFByScheme(string fileName, string schemeName)
    {
        try
        {
            string docPath = PathMap.SubstitutePath("$(DOC)");
            string fullFilePath = Path.Combine(docPath, fileName) + ".pdf";

            if (!PrepareExportFile(fullFilePath))
                return false;

            using (var progress = new Progress("PDF Export"))
            {
                progress.SetAllowCancel(false);
                progress.BeginPart(100, "Exporting PDF by scheme...");
                progress.ShowImmediately();

                CommandLineInterpreter cli = new CommandLineInterpreter();
                ActionCallingContext ctx = new ActionCallingContext();
                
                ctx.AddParameter("TYPE", "PDFPROJECTSCHEME");
                ctx.AddParameter("EXPORTFILE", Path.Combine(docPath, fileName));
                ctx.AddParameter("EXPORTSCHEME", IsDefaultScheme(schemeName) ? "EPLAN_default_value" : schemeName);
                
                cli.Execute("export", ctx);
                progress.EndPart(true);
            }

            if (File.Exists(fullFilePath))
                return true;

            MessageBox.Show(
                $"Export command completed but no PDF file was created.\n\nExpected: {fullFilePath}",
                "Export Warning",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
            return false;
        }
        catch (Exception ex)
        {
            MessageBox.Show($"PDF export failed: {ex.Message}", "Export Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
    }

    /// <summary>
    /// Exports project to PDF using default scheme
    /// </summary>
    private bool ExportProjectToPDFDefault(string fileName)
    {
        try
        {
            string docPath = PathMap.SubstitutePath("$(DOC)");
            string fullFilePath = Path.Combine(docPath, fileName) + ".pdf";

            if (!PrepareExportFile(fullFilePath))
                return false;

            using (var progress = new Progress("PDF Export"))
            {
                progress.SetAllowCancel(false);
                progress.BeginPart(100, "Exporting PDF...");
                progress.ShowImmediately();

                CommandLineInterpreter cli = new CommandLineInterpreter();
                ActionCallingContext ctx = new ActionCallingContext();
                
                ctx.AddParameter("TYPE", "PDFPROJECTSCHEME");
                ctx.AddParameter("EXPORTFILE", Path.Combine(docPath, fileName));
                ctx.AddParameter("EXPORTSCHEME", "EPLAN_default_value");
                
                cli.Execute("export", ctx);
                progress.EndPart(true);
            }

            if (File.Exists(fullFilePath))
            {
                ShowExportCompleteDialog(fileName, docPath, fullFilePath);
                return true;
            }

            MessageBox.Show(
                $"Export command completed but no PDF file was created.\n\nExpected: {fullFilePath}",
                "Export Warning",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
            return false;
        }
        catch (Exception ex)
        {
            MessageBox.Show($"PDF export failed: {ex.Message}", "Export Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
    }

    /// <summary>
    /// Prepares a file for export (checks if exists, prompts for overwrite)
    /// </summary>
    private bool PrepareExportFile(string filePath)
    {
        if (!File.Exists(filePath))
            return true;

        DialogResult result = MessageBox.Show(
            $"The PDF file already exists:\n{filePath}\n\nDo you want to overwrite it?",
            "File Already Exists",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question);

        if (result == DialogResult.No)
            return false;

        try
        {
            File.Delete(filePath);
            System.Threading.Thread.Sleep(100);
            
            if (File.Exists(filePath))
            {
                MessageBox.Show(
                    "File deletion failed - file still exists. Export cancelled.",
                    "Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return false;
            }
            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                $"Could not delete existing file: {ex.Message}\n\n" +
                "Possible causes:\n" +
                "• The PDF file is currently open in a PDF viewer\n" +
                "• The file is being previewed in Windows Explorer\n" +
                "• The file is being used by another application\n\n" +
                "Please close the file and try again.",
                "Delete Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return false;
        }
    }

    #endregion

    #region User Interaction Helpers

    /// <summary>
    /// Extracts revision from EPLAN job number
    /// </summary>
    private string ExtractRevisionFromJobNumber()
    {
        try
        {
            CommandLineInterpreter cli = new CommandLineInterpreter();
            ActionCallingContext ctx = new ActionCallingContext();
            ctx.AddParameter("PropertyId", JOB_NUMBER_PROPERTY_ID);
            ctx.AddParameter("PropertyIndex", "0");
            cli.Execute("XEsGetProjectPropertyAction", ctx);
            
            string jobNumber = string.Empty;
            ctx.GetParameter("PropertyValue", ref jobNumber);

            return ExtractRevision(jobNumber);
        }
        catch
        {
            return string.Empty;
        }
    }

    /// <summary>
    /// Extracts revision from job number string (expects format like "F7000 RevA")
    /// </summary>
    private string ExtractRevision(string jobNumber)
    {
        if (string.IsNullOrEmpty(jobNumber))
            return string.Empty;

        try
        {
            string[] parts = jobNumber.Split(' ');
            return (parts != null && parts.Length > 1) ? parts[parts.Length - 1].Trim() : string.Empty;
        }
        catch
        {
            return string.Empty;
        }
    }

    /// <summary>
    /// Prompts user to enter revision name
    /// </summary>
    private string PromptForRevision()
    {
        using (Form form = new Form())
        {
            form.Text = "Enter Revision";
            form.Width = 400;
            form.Height = 150;
            form.StartPosition = FormStartPosition.CenterScreen;
            form.FormBorderStyle = FormBorderStyle.FixedDialog;
            form.MaximizeBox = false;
            form.MinimizeBox = false;
            form.TopMost = true;

            Label label = new Label
            {
                Text = "No revision found in job number.\nPlease enter the revision name:",
                Location = new Point(20, 20),
                Width = 350,
                Height = 40
            };
            form.Controls.Add(label);

            TextBox textBox = new TextBox
            {
                Text = "RevA",
                Location = new Point(20, 65),
                Width = 250
            };
            textBox.SelectAll();
            form.Controls.Add(textBox);

            Button okButton = new Button
            {
                Text = "OK",
                Location = new Point(280, 63),
                Width = 75,
                DialogResult = DialogResult.OK
            };
            form.Controls.Add(okButton);

            Button cancelButton = new Button
            {
                Text = "Cancel",
                Location = new Point(280, 90),
                Width = 75,
                DialogResult = DialogResult.Cancel
            };
            form.Controls.Add(cancelButton);

            form.AcceptButton = okButton;
            form.CancelButton = cancelButton;

            return (form.ShowDialog() == DialogResult.OK) ? textBox.Text?.Trim() ?? string.Empty : string.Empty;
        }
    }

    /// <summary>
    /// Prompts user to select which PDF schemes to export
    /// </summary>
    private string[] PromptForSchemes(string[] schemes)
    {
        using (Form form = new Form())
        {
            form.Text = "Select Schemes to Export";
            form.Width = 350;
            form.Height = 220;
            form.StartPosition = FormStartPosition.CenterScreen;
            form.FormBorderStyle = FormBorderStyle.FixedDialog;
            form.MaximizeBox = false;
            form.MinimizeBox = false;
            form.TopMost = true;

            Label label = new Label
            {
                Text = "Select which PDF schemes to export:",
                Location = new Point(20, 15),
                Width = 300
            };
            form.Controls.Add(label);

            CheckedListBox checkedListBox = new CheckedListBox
            {
                Location = new Point(20, 40),
                Width = 290,
                Height = 80,
                CheckOnClick = true
            };
            foreach (var scheme in schemes)
                checkedListBox.Items.Add(scheme, true);
            form.Controls.Add(checkedListBox);

            Button okButton = new Button
            {
                Text = "OK",
                Location = new Point(140, 140),
                Width = 75,
                DialogResult = DialogResult.OK
            };
            form.Controls.Add(okButton);

            Button cancelButton = new Button
            {
                Text = "Cancel",
                Location = new Point(235, 140),
                Width = 75,
                DialogResult = DialogResult.Cancel
            };
            form.Controls.Add(cancelButton);

            form.AcceptButton = okButton;
            form.CancelButton = cancelButton;

            if (form.ShowDialog() == DialogResult.OK)
            {
                var selected = new List<string>();
                foreach (var item in checkedListBox.CheckedItems)
                    selected.Add(item.ToString());
                return selected.ToArray();
            }
            return null;
        }
    }

    /// <summary>
    /// Checks if a scheme name is the default scheme
    /// </summary>
    private bool IsDefaultScheme(string schemeName)
    {
        return string.Equals(schemeName, "Default", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Generates project reports using EPLAN CLI command
    /// </summary>
    private bool GenerateProjectReports()
    {
        try
        {
            using (var progress = new Progress("Generate Reports"))
            {
                progress.SetAllowCancel(false);
                progress.BeginPart(100, "Generating project reports...");
                progress.ShowImmediately();

                CommandLineInterpreter cli = new CommandLineInterpreter();
                cli.Execute("reports /TYPE:PROJECT");
                
                progress.EndPart(true);
            }
            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                $"Project reports generation failed: {ex.Message}",
                "Reports Generation Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return false;
        }
    }

    /// <summary>
    /// Shows completion dialog for single PDF export
    /// </summary>
    private void ShowExportCompleteDialog(string fileName, string docPath, string fullFilePathWithExt)
    {
        try
        {
            using (Form dialog = new Form())
            {
                dialog.Text = "Export Complete";
                dialog.Width = 480;
                dialog.Height = 200;
                dialog.StartPosition = FormStartPosition.CenterScreen;
                dialog.FormBorderStyle = FormBorderStyle.FixedDialog;
                dialog.MaximizeBox = false;
                dialog.MinimizeBox = false;
                dialog.TopMost = true;

                Label messageLabel = new Label
                {
                    Text = $"PDF export completed successfully!\n\nFile: {fileName}.pdf\nLocation: {docPath}",
                    Location = new Point(20, 20),
                    Width = 420,
                    Height = 80
                };
                dialog.Controls.Add(messageLabel);

                Button openFolderButton = new Button
                {
                    Text = "Open Folder",
                    Location = new Point(20, 120),
                    Width = 100
                };
                openFolderButton.Click += (sender, e) =>
                {
                    try
                    {
                        System.Diagnostics.Process.Start("explorer.exe", docPath);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Could not open folder: {ex.Message}", "Folder Open Error", 
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                };
                dialog.Controls.Add(openFolderButton);

                Button copyToClipboardButton = new Button
                {
                    Text = "Copy to Clipboard",
                    Location = new Point(140, 120),
                    Width = 120
                };
                copyToClipboardButton.Click += (sender, e) =>
                {
                    try
                    {
                        StringCollection files = new StringCollection { fullFilePathWithExt };
                        Clipboard.SetFileDropList(files);
                        MessageBox.Show("PDF file copied to clipboard!\n\nYou can now paste it into the contract folder.",
                            "Copied to Clipboard", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Could not copy file to clipboard: {ex.Message}", "Clipboard Error",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                };
                dialog.Controls.Add(copyToClipboardButton);

                Button closeButton = new Button
                {
                    Text = "Close",
                    Location = new Point(280, 120),
                    Width = 75,
                    DialogResult = DialogResult.OK
                };
                dialog.Controls.Add(closeButton);

                dialog.AcceptButton = closeButton;
                dialog.ShowDialog();
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Error showing export dialog: {ex.Message}", "Dialog Error",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    /// <summary>
    /// Shows completion dialog for multiple PDF exports
    /// </summary>
    private void ShowExportCompleteDialogMultiple(List<string> filePaths, string docPath)
    {
        try
        {
            using (Form dialog = new Form())
            {
                dialog.Text = "Export Complete";
                dialog.Width = 520;
                dialog.Height = 260;
                dialog.StartPosition = FormStartPosition.CenterScreen;
                dialog.FormBorderStyle = FormBorderStyle.FixedDialog;
                dialog.MaximizeBox = false;
                dialog.MinimizeBox = false;
                dialog.TopMost = true;

                Label messageLabel = new Label
                {
                    Text = "PDF export completed successfully!\n\nFiles:",
                    Location = new Point(20, 20),
                    Width = 460,
                    Height = 30
                };
                dialog.Controls.Add(messageLabel);

                ListBox listBox = new ListBox
                {
                    Location = new Point(20, 55),
                    Width = 460,
                    Height = 100
                };
                foreach (var file in filePaths)
                    listBox.Items.Add(Path.GetFileName(file));
                dialog.Controls.Add(listBox);

                Label locationLabel = new Label
                {
                    Text = $"Location: {docPath}",
                    Location = new Point(20, 160),
                    Width = 460,
                    Height = 20
                };
                dialog.Controls.Add(locationLabel);

                Button openFolderButton = new Button
                {
                    Text = "Open Folder",
                    Location = new Point(20, 190),
                    Width = 100
                };
                openFolderButton.Click += (sender, e) =>
                {
                    try
                    {
                        System.Diagnostics.Process.Start("explorer.exe", docPath);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Could not open folder: {ex.Message}", "Folder Open Error",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                };
                dialog.Controls.Add(openFolderButton);

                Button copyToClipboardButton = new Button
                {
                    Text = "Copy to Clipboard",
                    Location = new Point(140, 190),
                    Width = 120
                };
                copyToClipboardButton.Click += (sender, e) =>
                {
                    try
                    {
                        StringCollection files = new StringCollection();
                        files.AddRange(filePaths.ToArray());
                        Clipboard.SetFileDropList(files);
                        MessageBox.Show("PDF files copied to clipboard!\n\nYou can now paste them into the contract folder.",
                            "Copied to Clipboard", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Could not copy files to clipboard: {ex.Message}", "Clipboard Error",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                };
                dialog.Controls.Add(copyToClipboardButton);

                Button closeButton = new Button
                {
                    Text = "Close",
                    Location = new Point(380, 190),
                    Width = 100,
                    DialogResult = DialogResult.OK
                };
                dialog.Controls.Add(closeButton);

                dialog.AcceptButton = closeButton;
                dialog.ShowDialog();
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Error showing export dialog: {ex.Message}", "Dialog Error",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    #endregion
}
