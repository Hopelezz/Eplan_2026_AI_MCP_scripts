# EPLAN Script Manager

The manager provides a checkbox list for extensions in
`C:\Codebase\Eplan_2026_AI_MCP_scripts\scripts`. It uses EPLAN's normal script
registration, not a separate loader.

## Setup and use

1. Keep the repository and its `scripts` folder at the path above. In EPLAN,
   select **File > Extras > Interfaces > Script: Load**, and load
   `ScriptManager_Extension.cs` from that folder.
2. Open **Tools > Scripts > Script Manager**. Check the extensions you want,
   uncheck manager-owned entries you want to unload, and choose **Apply changes**.
   The manager immediately asks EPLAN to unregister each unchecked, previously
   enabled entry; EPLAN or the script itself may still show its own dialogs.
   **Refresh** discards unapplied checkbox changes and rereads the folder.
3. Before enabling, verify the script is not already registered outside the
   manager. If EPLAN asks to register an existing script again, cancel; do not
   run this manager in EPLAN's quiet mode, which can suppress that prompt.
   Confirm the actual result after each enable operation. Existing scripts' own
   registration and unregistration messages may also appear.
4. On an error, cancellation, uncertain result, or interrupted operation, the
   record is marked **needs attention**. Inspect the registration using EPLAN's
   script tools, then uncheck the entry and choose **Apply changes**. The
   recovery dialog offers **Yes** to ask EPLAN to unload a manager-owned
   registration, **No** to clear the record without unloading if the script
   is not loaded, or **Cancel** to leave it unchanged. An unsuccessful unload
   keeps the pending record. Alternatively, select the entry and choose
   **Forget record** to remove only the manager's record.

The manager's records are stored per Windows user under
`%LOCALAPPDATA%\EplanRepositoryScriptManager\state.xml`; the folder is locked
while the manager is open. A checked entry means the manager recorded an
enable, **not** that it has verified the current EPLAN state. If scripts are
registered, unregistered, or replaced outside the manager, reconcile them
manually before using its controls. The manager does not inspect or take
ownership of separately registered scripts, and unloading the manager does not
unload the other scripts.

An uncheck only unloads a script recorded as enabled by this manager. An
already-unchecked **not managed** entry is not a request to unload a script
registered separately. A pending entry is checked until you choose a recovery
action. Check its actual state in EPLAN before choosing to unload or clear it.

The manager does not re-register scripts at startup: it relies on EPLAN's
normal handling of registered scripts. Verify persistence by restarting your
EPLAN installation; the API documentation consulted does not establish a
startup guarantee for scripts. If EPLAN does not restore a script, resolve it
with EPLAN's script controls and reconcile the manager's record as above.

Only top-level `.cs` files with apparent registration, action, menu, or event
attributes are listed. One-shot-only `[Start]` scripts are excluded; `[Start]`
is never run automatically, even for an extension that also defines one.
Discovery is heuristic: listing a file does not establish that it compiles,
that its license or dependencies are present, or that its commands are safe
to use together. EPLAN reports compilation and registration failures.

In particular, `ManageStructureDescriptions_Extension.cs` and
`MangageStructureDescriptions_Extension.cs` are alternative variants sharing a
class and action; avoid loading both. The manager warns if both are recorded
by it, but cannot detect conflicts with registrations outside it or guarantee
that other scripts have no conflicting actions. The structure-description
script also needs `StructureDescriptions.xlsx` beside the script.

For source-level tests, run `.\test\Test-ScriptManager.ps1` from the repository
root, optionally supplying `-EplanBin` for a different EPLAN installation.
In EPLAN, additionally test loading the manager, enabling and disabling a
disposable extension, failure and cancellation recovery, reloading the manager,
and restarting EPLAN. These live checks exercise behavior that the offline
tests cannot establish.
