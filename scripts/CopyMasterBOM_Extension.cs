using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Eplan.EplApi.Gui;

// Created by Mark Spratt

/* How to use this script:
 * 1. Copy this script into your EPLAN Scripts directory (e.g. C:\EPLAN\Scripts\)
 * 2. Open EPLAN and go to File -> Extras -> Interfaces -> Script: Load
 * 3. Select the script "MasterBOM_Extension.cs" in the file dialog and open
 * 4. Click "OK" in the Register Script Dialog if it's already registered (this will update the script)
 * 5. A confirmation message will appear once the script is loaded successfully
 * 6. Use the "Copy Master BOM" button in Tools > Scripts ribbon
    * Features:
    * • Copy Master BOM to project DOC folder with automatic renaming
    * • Extract project number from F#### format
    * • Auto-populate BOM with project name, number, and editor name
    * • Built-in progress indicator and file overwrite protection
 */

/// <summary>
/// Extension to automate Master BOM copying and project information population.
/// </summary>
public class CopyMasterBOM_Extension
{
    #region Constants
    private const string TAB_NAME = "Tools";
    private const string GROUP_NAME = "Scripts";

    // Master BOM file locations - add more paths as needed
    // Multiple common locations are used in case the Hard Drive letter or network path differs due to structural changes.
    private static readonly string[] MASTER_BOM_PATHS = {
        @"E:\Electrical Design Team\Form\Master BoM.xlsm",
        @"\\jensen-group.intra\jeusdfs01\Engineering\Electrical Design Team\Form\Master BoM.xlsm",
        // Add more possible locations here
    };
    
    /*
        Excel worksheet and cell coordinates for project information
        For our Excel BOM template, we have a Master that displays all worksheets:
        - Project Name goes to cell B5
        - Project Number goes to cell D3
        - Editor Name goes to cell D6
     */
    private const string WORKSHEET_NAME = "005";
    private const string PROJECT_NAME_CELL = "B5";
    private const string PROJECT_NUMBER_CELL = "D3";
    private const string EDITOR_NAME_CELL = "D6";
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
                "Master BOM Extension script has been loaded successfully!\n\n" +
                "Features added:\n" +
                "• Copy Master BOM to project DOC folder with automatic renaming\n" +
                "• Extract project number from F#### format\n" +
                "• Auto-populate BOM with project name, number, and editor name\n" +
                "• Built-in progress indicator and file overwrite protection\n\n" +
                "Find the 'Copy Master BOM' button in Tools > Scripts\n\n" +
                "Note: If you're reloading this script, the previous button has been safely replaced.",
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
                "Master BOM Extension script removed successfully!\n\n" +
                "The 'Copy Master BOM' button has been removed from Tools > Scripts.\n" +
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
    /// Sets up the ribbon interface with the Copy Master BOM button
    /// </summary>
    private void SetupRibbonInterface()
    {
        try
        {
            // refreshAfterChanges: true ensures the ribbon updates immediately
            using (var ribbonBar = new RibbonBar(true))
            {
                var ribbonTab = ribbonBar.GetTab(TAB_NAME) ?? ribbonBar.AddTab(TAB_NAME);
                var ribbonCommandGroup = ribbonTab.GetCommandGroup(GROUP_NAME) ?? ribbonTab.AddCommandGroup(GROUP_NAME);

                // Remove existing command to prevent duplicates on script reload
                var existingCmd = ribbonCommandGroup.GetCommand("CopyMasterBOMToProject");
                if (existingCmd != null) existingCmd.Remove();

                ribbonCommandGroup.AddCommand("Copy Master BOM", "CopyMasterBOMToProject", new RibbonIcon(CommandIcon.Application));
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(string.Format("Ribbon setup error: {0}\n\nStack trace: {1}", ex.Message, ex.StackTrace), "Ribbon Setup Error");
        }
    }

    /// <summary>
    /// Removes only this script's command from the ribbon interface
    /// </summary>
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

                // Remove only our specific command using GetCommand — leave other scripts' commands intact
                var cmd = ribbonCommandGroup.GetCommand("CopyMasterBOMToProject");
                if (cmd != null) cmd.Remove();
            }
        }
        catch
        {
            // Silent catch during unregistration to avoid interfering with EPLAN shutdown
        }
    }
    #endregion

    #region Main Action Methods
    [DeclareAction("CopyMasterBOMToProject")]
    public void CopyMasterBOMToProject()
    {
        // ── Pre-flight checks (before showing progress) ──────────────────────

        // Step 1: Get project information
        string projectPath = PathMap.SubstitutePath("$(PROJECTPATH)");
        string projectName = PathMap.SubstitutePath("$(PROJECTNAME)");

        if (string.IsNullOrEmpty(projectPath) || string.IsNullOrEmpty(projectName))
        {
            MessageBox.Show("No project is currently open.", "Error",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }

        // Step 2: Locate Master BOM
        string masterBOMPath = FindMasterBOMFile();
        if (string.IsNullOrEmpty(masterBOMPath) || !File.Exists(masterBOMPath))
        {
            MessageBox.Show("Master BOM file not found. Please check the Master BOM location.",
                "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }

        // Step 3: Check if destination file exists and handle overwrite
        string docFolderPath = Path.Combine(projectPath, "DOC");
        string destinationPath = Path.Combine(docFolderPath, projectName + " BOM.xlsm");

        if (File.Exists(destinationPath))
        {
            DialogResult overwriteResult = MessageBox.Show(
                "The BOM file already exists:\n" + destinationPath + "\n\nDo you want to overwrite it?",
                "File Already Exists",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (overwriteResult == DialogResult.No)
            {
                DialogResult openResult = MessageBox.Show(
                    "Would you like to open the existing BOM file?",
                    "Open Existing File",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question);

                if (openResult == DialogResult.Yes)
                {
                    try { Process.Start(destinationPath); }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Could not open BOM file: " + ex.Message, "Error",
                            MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
                return;
            }
        }

        // ── Main work with a single, clean progress dialog ───────────────────
        bool bomUpdated = false;

        using (var progress = new Progress("CopyMasterBOM"))
        {
            progress.SetAllowCancel(false);
            progress.ShowImmediately();

            try
            {
                progress.BeginPart(10, "Creating DOC folder...");
                if (!Directory.Exists(docFolderPath))
                    Directory.CreateDirectory(docFolderPath);
                progress.EndPart();

                progress.BeginPart(30, "Copying Master BOM file...");
                File.Copy(masterBOMPath, destinationPath, true);
                progress.EndPart();

                progress.BeginPart(10, "Extracting project information...");
                string projectNumber = ExtractProjectNumber(projectName);
                string editorName = GetEditorName();
                progress.EndPart();

                progress.BeginPart(50, "Updating BOM with project information...");
                bomUpdated = UpdateBOMWithProjectInfo(destinationPath, projectName, projectNumber, editorName);
                progress.EndPart();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error copying Master BOM: " + ex.Message,
                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        // ── Post-completion action dialog ─────────────────────────────────────
        string message = bomUpdated
            ? "Master BOM copied and updated successfully to:\n" + destinationPath + "\n\nProject name has been applied to cell " + PROJECT_NAME_CELL + " in worksheet '" + WORKSHEET_NAME + "'."
            : "Master BOM copied successfully to:\n" + destinationPath + "\n\nNote: Could not automatically update project name in BOM.";

        CustomActionDialog actionDialog = new CustomActionDialog(message);
        DialogResult result = actionDialog.ShowDialog();

        if (result == DialogResult.Yes) // BOM button
        {
            try { Process.Start(destinationPath); }
            catch (Exception ex)
            {
                MessageBox.Show("Could not open BOM file: " + ex.Message, "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        else if (result == DialogResult.No) // DOC button
        {
            Process.Start("explorer", docFolderPath);
        }
    }

    [Start]
    public void Function()
    {
        CopyMasterBOMToProject();
    }
    #endregion

    #region Helper Methods
    /// <summary>
    /// Locates the Master BOM file from predefined locations or prompts user to select
    /// </summary>
    /// <returns>Path to the Master BOM file</returns>
    private string FindMasterBOMFile()
    {
        // Check predefined locations first
        foreach (string path in MASTER_BOM_PATHS)
        {
            if (File.Exists(path))
            {
                return path;
            }
        }

        // If not found in common locations, prompt user to select the file
        using (OpenFileDialog openFileDialog = new OpenFileDialog())
        {
            openFileDialog.Title = "Select Master BOM File";
            openFileDialog.Filter = "Excel files (*.xlsx;*.xls;*.xlsm)|*.xlsx;*.xls;*.xlsm|All files (*.*)|*.*";
            openFileDialog.InitialDirectory = @"C:\EPLAN\Data";

            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                return openFileDialog.FileName;
            }
        }

        return string.Empty;
    }

    /// <summary>
    /// Extracts project number from project name using F#### pattern
    /// </summary>
    /// <param name="projectName">The project name</param>
    /// <returns>Extracted project number or empty string</returns>
    private string ExtractProjectNumber(string projectName)
    {
        // Use regex to find F followed by digits (F####)
        Match match = Regex.Match(projectName, @"F(\d+)");
        if (match.Success)
        {
            return match.Groups[1].Value; // Return just the number part
        }
        return ""; // Return empty if no F#### pattern found
    }

    /// <summary>
    /// Gets the current editor's name from environment
    /// </summary>
    /// <returns>Formatted editor name</returns>
    private string GetEditorName()
    {
        try
        {
            string userName = Environment.UserName;
            return FormatUserName(userName);
        }
        catch
        {
            return "";
        }
    }

    /// <summary>
    /// Formats username for display (e.g., "first.last" -> "F. Last")
    /// </summary>
    /// <param name="userName">Raw username</param>
    /// <returns>Formatted username</returns>
    private string FormatUserName(string userName)
    {
        if (string.IsNullOrEmpty(userName))
            return "";

        try
        {
            // Handle format like "first.last" -> "F. Last"
            if (userName.Contains("."))
            {
                string[] parts = userName.Split('.');
                if (parts.Length >= 2)
                {
                    string firstName = parts[0];
                    string lastName = parts[1];
                    
                    // Capitalize first letter of first name, first letter of last name
                    string formattedFirstName = firstName.Length > 0 ? firstName.Substring(0, 1).ToUpper() : "";
                    string formattedLastName = lastName.Length > 0 ? 
                        lastName.Substring(0, 1).ToUpper() + lastName.Substring(1).ToLower() : "";
                    
                    return formattedFirstName + ". " + formattedLastName;
                }
            }
            
            // Handle other formats or fallback - just capitalize first letter
            if (userName.Length > 0)
            {
                return userName.Substring(0, 1).ToUpper() + userName.Substring(1).ToLower();
            }
            
            return userName;
        }
        catch
        {
            // If formatting fails, return original username
            return userName;
        }
    }

    /// <summary>
    /// Updates the BOM file with project information using Excel COM automation
    /// </summary>
    /// <param name="filePath">Path to the BOM file</param>
    /// <param name="projectName">Project name</param>
    /// <param name="projectNumber">Project number</param>
    /// <param name="editorName">Editor name</param>
    /// <returns>True if successful, false otherwise</returns>
    private bool UpdateBOMWithProjectInfo(string filePath, string projectName, string projectNumber, string editorName)
    {
        object excelApp = null;
        object workbook = null;
        object worksheet = null;
        object worksheets = null;
        object rangeProjectName = null;
        object rangeProjectNumber = null;
        object rangeEditorName = null;
        
        try
        {
            // Create Excel application
            Type excelType = Type.GetTypeFromProgID("Excel.Application");
            if (excelType == null)
            {
                MessageBox.Show("Excel is not installed on this system.", "Warning", 
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            excelApp = Activator.CreateInstance(excelType);
            
            // Keep Excel hidden initially - user will choose whether to open it
            excelApp.GetType().InvokeMember("Visible", BindingFlags.SetProperty, null, excelApp, new object[] { false });
            
            // Open the workbook
            object workbooks = excelApp.GetType().InvokeMember("Workbooks", BindingFlags.GetProperty, null, excelApp, null);
            workbook = workbooks.GetType().InvokeMember("Open", BindingFlags.InvokeMethod, null, workbooks, new object[] { filePath });
            Marshal.ReleaseComObject(workbooks);
            
            // Get the worksheets collection
            worksheets = workbook.GetType().InvokeMember("Worksheets", BindingFlags.GetProperty, null, workbook, null);
            
            // Try to get the worksheet
            try
            {
                worksheet = worksheets.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, worksheets, new object[] { WORKSHEET_NAME });
            }
            catch
            {
                MessageBox.Show("Could not find worksheet '" + WORKSHEET_NAME + "' in the BOM file.", "Warning", 
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
            
            // Set project name in designated cell
            rangeProjectName = worksheet.GetType().InvokeMember("Range", BindingFlags.GetProperty, null, worksheet, new object[] { PROJECT_NAME_CELL });
            rangeProjectName.GetType().InvokeMember("Value", BindingFlags.SetProperty, null, rangeProjectName, new object[] { projectName });
            
            // Set project number in designated cell
            rangeProjectNumber = worksheet.GetType().InvokeMember("Range", BindingFlags.GetProperty, null, worksheet, new object[] { PROJECT_NUMBER_CELL });
            rangeProjectNumber.GetType().InvokeMember("Value", BindingFlags.SetProperty, null, rangeProjectNumber, new object[] { projectNumber });
            
            // Set editor name in designated cell
            rangeEditorName = worksheet.GetType().InvokeMember("Range", BindingFlags.GetProperty, null, worksheet, new object[] { EDITOR_NAME_CELL });
            rangeEditorName.GetType().InvokeMember("Value", BindingFlags.SetProperty, null, rangeEditorName, new object[] { editorName });
            
            // Save the workbook then mark objects null so finally does not re-close
            workbook.GetType().InvokeMember("Save", BindingFlags.InvokeMethod, null, workbook, null);
            workbook.GetType().InvokeMember("Close", BindingFlags.InvokeMethod, null, workbook, new object[] { false });
            
            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show("Error updating BOM file: " + ex.Message, "Error", 
                MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
        finally
        {
            // Release range COM objects
            if (rangeProjectName != null) try { Marshal.ReleaseComObject(rangeProjectName); } catch { }
            if (rangeProjectNumber != null) try { Marshal.ReleaseComObject(rangeProjectNumber); } catch { }
            if (rangeEditorName != null) try { Marshal.ReleaseComObject(rangeEditorName); } catch { }
            if (worksheet != null) try { Marshal.ReleaseComObject(worksheet); } catch { }
            if (worksheets != null) try { Marshal.ReleaseComObject(worksheets); } catch { }

            // Ensure the workbook is closed and Excel quits — covers both the success path
            // (already closed) and any exception path where Close was never called.
            if (workbook != null)
            {
                try { workbook.GetType().InvokeMember("Close", BindingFlags.InvokeMethod, null, workbook, new object[] { false }); } catch { }
                try { Marshal.ReleaseComObject(workbook); } catch { }
            }
            if (excelApp != null)
            {
                try { excelApp.GetType().InvokeMember("Quit", BindingFlags.InvokeMethod, null, excelApp, null); } catch { }
                try { Marshal.ReleaseComObject(excelApp); } catch { }
            }
        }
    }
    #endregion
}

/// <summary>
/// Custom dialog with properly named buttons for post-completion actions
/// </summary>
public class CustomActionDialog : Form
{
    #region Fields
    private Button bomButton;
    private Button docButton;
    private Button cancelButton;
    private Label messageLabel;
    #endregion
    
    #region Constructor
    public CustomActionDialog(string message)
    {
        InitializeDialog(message);
    }
    #endregion
    
    #region Private Methods
    /// <summary>
    /// Initializes the dialog components and layout
    /// </summary>
    /// <param name="message">Message to display</param>
    private void InitializeDialog(string message)
    {
        // Form properties
        this.Text = "Success - Choose Action";
        this.Size = new System.Drawing.Size(500, 200);
        this.StartPosition = FormStartPosition.CenterScreen;
        this.FormBorderStyle = FormBorderStyle.FixedDialog;
        this.MaximizeBox = false;
        this.MinimizeBox = false;
        this.TopMost = true;
        
        // Message label
        messageLabel = new Label();
        messageLabel.Text = message + "\n\nWhat would you like to do next?";
        messageLabel.Location = new System.Drawing.Point(20, 20);
        messageLabel.Size = new System.Drawing.Size(450, 100);
        messageLabel.AutoSize = false;
        
        // BOM button
        bomButton = new Button();
        bomButton.Text = "BOM";
        bomButton.Location = new System.Drawing.Point(120, 130);
        bomButton.Size = new System.Drawing.Size(75, 23);
        bomButton.Click += (sender, e) => { this.DialogResult = DialogResult.Yes; this.Close(); };
        
        // DOC button
        docButton = new Button();
        docButton.Text = "DOC";
        docButton.Location = new System.Drawing.Point(205, 130);
        docButton.Size = new System.Drawing.Size(75, 23);
        docButton.Click += (sender, e) => { this.DialogResult = DialogResult.No; this.Close(); };
        
        // Cancel button
        cancelButton = new Button();
        cancelButton.Text = "Cancel";
        cancelButton.Location = new System.Drawing.Point(290, 130);
        cancelButton.Size = new System.Drawing.Size(75, 23);
        cancelButton.Click += (sender, e) => { this.DialogResult = DialogResult.Cancel; this.Close(); };
        
        // Add controls to form
        this.Controls.Add(messageLabel);
        this.Controls.Add(bomButton);
        this.Controls.Add(docButton);
        this.Controls.Add(cancelButton);
        
        // Set default button
        this.AcceptButton = bomButton;
        this.CancelButton = cancelButton;
    }
    #endregion
}
