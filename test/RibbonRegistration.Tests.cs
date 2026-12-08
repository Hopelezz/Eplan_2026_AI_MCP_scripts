using System;
using System.Collections.Generic;
using System.Reflection;
using Eplan.EplApi.Base;
using Eplan.EplApi.Gui;

namespace Eplan.EplApi.Base
{
    public static class ISOCode
    {
        public enum Language { L_en_US, L_de_DE }
    }
    public sealed class MultiLangString
    {
        public void AddString(ISOCode.Language language, string value) { }
    }
    public static class PathMap
    {
        public static string SubstitutePath(string path) { throw new NotSupportedException(); }
    }
    public sealed class Progress : IDisposable
    {
        public Progress(string title) { throw new NotSupportedException(); }
        public void SetAllowCancel(bool allow) { throw new NotSupportedException(); }
        public void ShowImmediately() { throw new NotSupportedException(); }
        public void BeginPart(int percentage, string text) { throw new NotSupportedException(); }
        public void EndPart(bool end = false) { throw new NotSupportedException(); }
        public void Dispose() { }
    }
}

namespace Eplan.EplApi.ApplicationFramework
{
    public sealed class ActionCallingContext
    {
        public void AddParameter(string name, string value) { throw new NotSupportedException(); }
        public void GetParameter(string name, ref string value) { throw new NotSupportedException(); }
    }
    public sealed class CommandLineInterpreter
    {
        public bool Execute(string action) { throw new NotSupportedException(); }
        public bool Execute(string action, ActionCallingContext context) { throw new NotSupportedException(); }
    }
}

namespace Eplan.EplApi.Scripting
{
    public sealed class DeclareRegister : Attribute { }
    public sealed class DeclareUnregister : Attribute { }
    public sealed class DeclareAction : Attribute { public DeclareAction(string name) { } }
    public sealed class Start : Attribute { }
}

namespace Eplan.EplApi.Gui
{
    public enum CommandIcon { Application }
    public sealed class RibbonIcon { public RibbonIcon(CommandIcon icon) { } }
    public sealed class RibbonCommand
    {
        private readonly RibbonCommandGroup group;
        public readonly string ActionCommandLine;
        public readonly bool IsCustom;
        internal RibbonCommand(RibbonCommandGroup owner, string action, bool custom)
        {
            group = owner;
            ActionCommandLine = action;
            IsCustom = custom;
        }
        public void Remove() { group.Remove(this); }
    }
    public sealed class RibbonCommandGroup
    {
        private readonly List<RibbonCommand> commands = new List<RibbonCommand>();
        public Dictionary<int, RibbonCommand> Commands
        {
            get
            {
                var result = new Dictionary<int, RibbonCommand>();
                for (int i = 0; i < commands.Count; i++) result.Add(i, commands[i]);
                return result;
            }
        }
        public void AddCommand(string text, string action, RibbonIcon icon) { Add(action, true); }
        public void Add(string action, bool custom) { commands.Add(new RibbonCommand(this, action, custom)); }
        internal void Remove(RibbonCommand command) { commands.Remove(command); }
        public int Count(string action)
        {
            int count = 0;
            foreach (RibbonCommand command in commands)
                if (command.ActionCommandLine == action) count++;
            return count;
        }
    }
    public sealed class RibbonTab
    {
        private readonly RibbonCommandGroup group = new RibbonCommandGroup();
        public RibbonCommandGroup GetCommandGroup(string name) { return group; }
        public RibbonCommandGroup AddCommandGroup(string name) { return group; }
    }
    public sealed class RibbonBar : IDisposable
    {
        internal static readonly RibbonTab Tab = new RibbonTab();
        public RibbonBar(bool refresh) { }
        public RibbonTab GetTab(MultiLangString name, bool useTranslated) { return Tab; }
        public RibbonTab AddTab(MultiLangString name) { return Tab; }
        public void Dispose() { }
    }
}

public static class RibbonRegistrationTests
{
    public static int Run()
    {
        RibbonCommandGroup group = RibbonBar.Tab.GetCommandGroup("Scripts");
        group.Add("UnrelatedAction", true);
        group.Add("ExportPDFByScheme", true);
        group.Add("ExportPDFByScheme", true);
        group.Add("CopyMasterBOMToProject", true);
        group.Add("CopyMasterBOMToProject", true);

        object scheme = new Export_PDF_By_Scheme();
        object project = new ExportProjectPDF_Extension();
        object bom = new BOM_Copy();
        Setup(scheme);
        Setup(project);
        Setup(bom);
        Setup(scheme);
        Setup(project);
        Setup(bom);
        Assert(group.Count("ExportPDFByScheme") == 1 && group.Count("ExportPDFRev") == 1
            && group.Count("CopyMasterBOMToProject") == 1,
            "reload must leave one button per script");
        Assert(group.Count("UnrelatedAction") == 1, "reload removed an unrelated button");

        Assert(ActionName(typeof(ExportProjectPDF_Extension), "Function") == "ExportPDFRev",
            "project export action changed");
        Assert(ActionName(typeof(Export_PDF_By_Scheme), "Function") != "ExportPDFRev",
            "scheme and project export actions conflict");

        Remove(scheme);
        Assert(group.Count("ExportPDFByScheme") == 0 && group.Count("ExportPDFRev") == 1,
            "unloading scheme affected project export");
        Setup(scheme);
        Remove(project);
        Assert(group.Count("ExportPDFRev") == 0 && group.Count("ExportPDFByScheme") == 1,
            "unloading project affected scheme export");
        Remove(bom);
        Assert(group.Count("CopyMasterBOMToProject") == 0
            && group.Count("UnrelatedAction") == 1, "unload removed the wrong button");
        Console.WriteLine("Passed ribbon registration lifecycle tests.");
        return 0;
    }

    private static string ActionName(Type type, string method)
    {
        foreach (CustomAttributeData attribute in CustomAttributeData.GetCustomAttributes(type.GetMethod(method)))
            if (attribute.AttributeType.Name == "DeclareAction")
                return (string)attribute.ConstructorArguments[0].Value;
        throw new Exception("Action attribute missing.");
    }

    private static void Setup(object script) { Invoke(script, "SetupRibbonInterface"); }
    private static void Remove(object script) { Invoke(script, "RemoveRibbonInterface"); }
    private static void Invoke(object script, string method)
    {
        script.GetType().GetMethod(method, BindingFlags.Instance | BindingFlags.NonPublic).Invoke(script, null);
    }
    private static void Assert(bool condition, string message)
    {
        if (!condition) throw new Exception(message);
    }
}
