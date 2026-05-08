using System;
using System.Collections.Generic;
using System.IO;
using System.Windows.Forms;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Base;
using Eplan.EplApi.Gui;
using Eplan.EplApi.Scripting;

// Created by Mark Spratt

/* How to use this script:
 * 1. Copy this script into your EPLAN Scripts directory (e.g. C:\EPLAN\Scripts\)
 * 2. Open EPLAN and go to File -> Extras -> Interfaces -> Script: Load
 * 3. Select the script "Insert_X67_Extension.cs" in the file dialog and open
 * 4. Click "OK" in the Register Script Dialog if it's already registered (this will update the script)
 * 5. A confirmation message will appear once the script is loaded successfully
  *
 * Eventually, I want to increase the macros added dynamically.
 */

/// <summary>
/// Extension to add context menu options for inserting macros
/// Right-click on a page in the Page Navigator to see the options. These are specific to common insertable pages.
/// </summary>
public class InsertMacroContextMenu
{
    private const string CONTEXT_MENU_DIALOG = "PmPageObjectTreeDialog";
    private const string CONTEXT_MENU_NAME = "1007";

    private const string ACTION_INSERT_PAGE_MACRO_1 = "InsertPageMacro1";
    private const string ACTION_INSERT_PAGE_MACRO_2 = "InsertPageMacro2";
    private const string ACTION_INSERT_PAGE_MACRO_3 = "InsertPageMacro3";

    private const string INSERT_ACTION = "XMInsertPageMacro";
    private const string VARIANT = "0";
    private const string REPRESENTATION_TYPE = "1";
    private const string ASK_FOR_NUMERATION = "false";
    private const string NUMBER_MODUS = "1";
    private const string RENUMBER_PREFIXES = "false";

    private static readonly List<MacroDefinition> MACROS = new List<MacroDefinition>
    {
        new MacroDefinition(
            ACTION_INSERT_PAGE_MACRO_1,
            "X67DM1321",
            "Y:\\EPLAN\\Macros\\STD\\N\\Modules\\B_X67DM1321_DIGITAL_MIXED.emp"),
        new MacroDefinition(
            ACTION_INSERT_PAGE_MACRO_2,
            "X67PS1300",
            "Y:\\EPLAN\\Macros\\STD\\N\\Modules\\A_X67PS1300_POWER_SUPPLY.emp"),
        new MacroDefinition(
            ACTION_INSERT_PAGE_MACRO_3,
            "X67UM1352",
            "Y:\\EPLAN\\Macros\\STD\\N\\Modules\\C_X67UM1352_ANALOG_INPUT.emp")
    };

    private class MacroDefinition
    {
        public string ActionName { get; private set; }
        public string MacroName { get; private set; }
        public string MacroPath { get; private set; }

        public MacroDefinition(string actionName, string macroName, string macroPath)
        {
            ActionName = actionName;
            MacroName = macroName;
            MacroPath = macroPath;
        }
    }

    [DeclareMenu]
    public void SetupContextMenu()
    {
        var contextMenu = new Eplan.EplApi.Gui.ContextMenu();
        var menuLocation = new ContextMenuLocation
        {
            DialogName = CONTEXT_MENU_DIALOG,
            ContextMenuName = CONTEXT_MENU_NAME
        };

        foreach (var macro in MACROS)
        {
            contextMenu.AddMenuItem(menuLocation, "Insert " + macro.MacroName, macro.ActionName, false, false);
        }
    }

    [DeclareAction(ACTION_INSERT_PAGE_MACRO_1)]
    public void InsertPageMacro1(ActionCallingContext context)
    {
        InsertMacroByAction(ACTION_INSERT_PAGE_MACRO_1);
    }

    [DeclareAction(ACTION_INSERT_PAGE_MACRO_2)]
    public void InsertPageMacro2(ActionCallingContext context)
    {
        InsertMacroByAction(ACTION_INSERT_PAGE_MACRO_2);
    }

    [DeclareAction(ACTION_INSERT_PAGE_MACRO_3)]
    public void InsertPageMacro3(ActionCallingContext context)
    {
        InsertMacroByAction(ACTION_INSERT_PAGE_MACRO_3);
    }

    private void InsertMacroByAction(string actionName)
    {
        MacroDefinition targetMacro = null;
        foreach (var macro in MACROS)
        {
            if (string.Equals(macro.ActionName, actionName, StringComparison.Ordinal))
            {
                targetMacro = macro;
                break;
            }
        }

        if (targetMacro == null)
        {
            MessageBox.Show("Macro definition not found for action: " + actionName, "Macro Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }

        InsertMacro(targetMacro);
    }

    private void InsertMacro(MacroDefinition macro)
    {
        try
        {
            if (!File.Exists(macro.MacroPath))
            {
                MessageBox.Show(
                    "Macro file not found:\n" + macro.MacroPath,
                    "File Not Found",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            ActionCallingContext insertContext = new ActionCallingContext();
            CommandLineInterpreter cli = new CommandLineInterpreter();

            insertContext.AddParameter("filename", macro.MacroPath);
            insertContext.AddParameter("pagename", macro.MacroName);
            insertContext.AddParameter("variant", VARIANT); // Variant A
            insertContext.AddParameter("RepresentationType", REPRESENTATION_TYPE); // MultiLine
            insertContext.AddParameter("AskForNumeration", ASK_FOR_NUMERATION);
            insertContext.AddParameter("NumberModus", NUMBER_MODUS);
            insertContext.AddParameter("RenumberPrefixes", RENUMBER_PREFIXES);

            bool success = cli.Execute(INSERT_ACTION, insertContext);
            if (!success)
            {
                MessageBox.Show(
                    "EPLAN could not insert the macro: " + macro.MacroName,
                    "Insert Failed",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Error inserting macro " + macro.MacroName + ": " + ex.Message,
                "Insert Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }
}