# EPLAN Script Manager

The manager lists the top-level C# scripts in
`C:\Codebase\Eplan_2026_AI_MCP_scripts\scripts` and uses EPLAN's normal script
registration actions.

## Setup and use

1. In EPLAN, select **File > Extras > Interfaces > Script: Load**, and load
   `Manager_Scripts.cs` from that folder.
2. Open **Tools > Scripts > Script Manager**. Each script has **Load** and
   **Unload** buttons on its row; the unavailable action is greyed out.
   Use **Refresh** to reread the folder while
   the window is open; reopening the manager also discovers new files.
3. If an operation fails or is interrupted, the row shows an **Unknown**
   status and enables the button to retry the interrupted operation. A missing
   recorded file remains in the list so the manager can still ask EPLAN to
   unload it.

The manager records successful actions per Windows user in
`%LOCALAPPDATA%\EplanRepositoryScriptManager\state.xml`; the folder is locked
while the manager is open. **Loaded** means the manager recorded a successful
load, not that it has checked EPLAN's current state. Changes made outside the
manager and changes in EPLAN after a restart are not reflected automatically.
The manager does not reload scripts at startup or unload them when it closes.
Loading an already registered script may replace its existing registration.
EPLAN or the script itself may still display its own messages.

When the manager opens and after it unloads a script, it removes known
repository ribbon commands in **Tools > Scripts** only if their action is no
longer registered with EPLAN. Registered actions and unrelated or customized
commands are left alone. This action lookup cleans up old ribbon buttons; it
does not determine the live load status displayed in the script list.

All top-level `.cs` files other than the manager are listed, including one-shot
scripts. Listing a file does not establish that it can be registered, compiles,
or has the required dependencies. Loading a script is not the same as running
its `[Start]` entrypoint.

`Script_Structure_Identifier_Descriptions.cs` needs
`StructureDescriptions.xlsx` beside the script.

The PDF-by-scheme script now adds only **Export PDF by Scheme**. Load
`ExportProjectPDF_Extension.cs` for **Export PDF Rev**. Its `ExportPDFRev`
action remains available; the scheme script's duplicate project-export action
is now named `ExportPDFBySchemeProjectRev`. Update any custom commands that
called the scheme script's former `ExportPDFRev` action. When updating both
scripts from older versions, reload the scheme script first and the project
script second, then open the manager to clean up inactive legacy buttons.

For source-level tests, run `.\test\Test-ScriptManager.ps1` from the repository
root, optionally supplying `-EplanBin` for a different EPLAN installation.
Run `.\test\Test-RibbonRegistration.ps1` for the isolated ribbon lifecycle
tests; these use simulated ribbon objects, not a running EPLAN instance.
Also test the manager and a disposable script in EPLAN: the offline tests cannot
verify EPLAN's registration behavior or the appearance of the window.
