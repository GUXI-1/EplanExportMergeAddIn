using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Gui;

namespace EplanTools.EplAddin.ExportMergeDwgDxf
{
    /// <summary>
    /// EPLAN Electric P8 2025 原生 API 插件入口（IEplAddIn + IEplAddInShadowCopy）
    /// 内置 AssemblyResolve 解析器，确保 ShadowCopy 模式下准确加载同目录的 ACadSharp 与 System.Memory 依赖。
    /// </summary>
    public class AddInModule : IEplAddIn, IEplAddInShadowCopy
    {
        internal const string ACTION_NAME = "EplanDwgDxfMergeProApi";
        internal const string RIBBON_TAB_NAME = "自定义工具";
        internal const string RIBBON_GROUP_NAME = "图纸导出合并";
        internal const string RIBBON_BUTTON_TEXT = "导出合并 DWG/DXF";
        internal const string CONTEXT_MENU_TEXT = "导出合并DWG/DXF";

        private static readonly string[][] ContextMenuTargets = new string[][]
        {
            new string[] { "PmPageObjectTreeDialog", "1007" },
            new string[] { "PmPageObjectListDialog", "1006" },
            new string[] { "PmPageObjectListDialog", "1007" }
        };

        internal static string OriginalAssemblyPath { get; private set; }
        private static bool _resolverHooked = false;

        static AddInModule()
        {
            HookAssemblyResolver();
        }

        private static void HookAssemblyResolver()
        {
            if (_resolverHooked) return;
            _resolverHooked = true;
            AppDomain.CurrentDomain.AssemblyResolve += OnResolveDependency;
        }

        private static Assembly OnResolveDependency(object sender, ResolveEventArgs args)
        {
            try
            {
                AssemblyName req = new AssemblyName(args.Name);
                string dllFile = req.Name + ".dll";

                // 1. 优先从插件原始安装目录查找（ShadowCopy 不会自动复制第三方依赖 DLL）
                if (!string.IsNullOrEmpty(OriginalAssemblyPath))
                {
                    string dir = Path.GetDirectoryName(OriginalAssemblyPath);
                    if (!string.IsNullOrEmpty(dir))
                    {
                        string p = Path.Combine(dir, dllFile);
                        if (File.Exists(p)) return Assembly.LoadFrom(p);
                    }
                }

                // 2. 尝试当前程序集目录
                string curDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
                if (!string.IsNullOrEmpty(curDir))
                {
                    string p = Path.Combine(curDir, dllFile);
                    if (File.Exists(p)) return Assembly.LoadFrom(p);
                }
            }
            catch { }
            return null;
        }

        internal static bool IsAcadSharpAvailable()
        {
            try
            {
                string dir = !string.IsNullOrEmpty(OriginalAssemblyPath)
                    ? Path.GetDirectoryName(OriginalAssemblyPath)
                    : Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
                if (!string.IsNullOrEmpty(dir) && File.Exists(Path.Combine(dir, "ACadSharp.dll")))
                {
                    return true;
                }
                Assembly asm = Assembly.Load("ACadSharp");
                return asm != null;
            }
            catch
            {
                return false;
            }
        }

        public void OnBeforeInit(string strOriginalAssemblyPath)
        {
            OriginalAssemblyPath = strOriginalAssemblyPath ?? "";
            HookAssemblyResolver();
        }

        public bool OnRegister(ref bool bLoadOnStart)
        {
            HookAssemblyResolver();
            bLoadOnStart = true;
            EnsureRibbonCommand();
            EnsureContextMenuItems();
            return true;
        }

        public bool OnUnregister()
        {
            RemoveContextMenuItems();
            RemoveRibbonCommand();
            return true;
        }

        public bool OnInit()
        {
            HookAssemblyResolver();
            return true;
        }

        public bool OnInitGui()
        {
            EnsureRibbonCommand();
            EnsureContextMenuItems();
            return true;
        }

        public bool OnExit()
        {
            RemoveContextMenuItems();
            return true;
        }

        private static void EnsureContextMenuItems()
        {
            try
            {
                Eplan.EplApi.Gui.ContextMenu cm = new Eplan.EplApi.Gui.ContextMenu();
                for (int t = 0; t < ContextMenuTargets.Length; t++)
                {
                    Eplan.EplApi.Gui.ContextMenuLocation loc =
                        new Eplan.EplApi.Gui.ContextMenuLocation(ContextMenuTargets[t][0], ContextMenuTargets[t][1]);
                    uint cnt = cm.GetMenuItemCount(loc);
                    for (int i = (int)cnt - 1; i >= 0; i--)
                    {
                        string name = "";
                        string act = "";
                        bool sep = false;
                        if (cm.GetMenuItem(loc, (uint)i, ref name, ref act, ref sep))
                        {
                            if (string.Equals(act, "EplanMergeCoreApiAction", StringComparison.OrdinalIgnoreCase) ||
                                (string.Equals(act, ACTION_NAME, StringComparison.OrdinalIgnoreCase) && !string.Equals(name, CONTEXT_MENU_TEXT, StringComparison.Ordinal)))
                            {
                                cm.RemoveMenuItem(loc, (uint)i);
                            }
                        }
                    }
                    if (HasContextMenuAction(cm, loc, ACTION_NAME)) continue;
                    cm.AddMenuItem(loc, CONTEXT_MENU_TEXT, ACTION_NAME, true, false);
                }
            }
            catch { }
        }

        private static void RemoveContextMenuItems()
        {
            try
            {
                Eplan.EplApi.Gui.ContextMenu cm = new Eplan.EplApi.Gui.ContextMenu();
                for (int t = 0; t < ContextMenuTargets.Length; t++)
                {
                    Eplan.EplApi.Gui.ContextMenuLocation loc =
                        new Eplan.EplApi.Gui.ContextMenuLocation(ContextMenuTargets[t][0], ContextMenuTargets[t][1]);
                    uint cnt = cm.GetMenuItemCount(loc);
                    for (int i = (int)cnt - 1; i >= 0; i--)
                    {
                        string name = "";
                        string act = "";
                        bool sep = false;
                        if (cm.GetMenuItem(loc, (uint)i, ref name, ref act, ref sep) &&
                            string.Equals(act, ACTION_NAME, StringComparison.OrdinalIgnoreCase))
                        {
                            cm.RemoveMenuItem(loc, (uint)i);
                        }
                    }
                }
            }
            catch { }
        }

        private static bool HasContextMenuAction(Eplan.EplApi.Gui.ContextMenu cm, Eplan.EplApi.Gui.ContextMenuLocation loc, string actionName)
        {
            try
            {
                uint cnt = cm.GetMenuItemCount(loc);
                for (uint i = 0; i < cnt; i++)
                {
                    string name = "";
                    string act = "";
                    bool sep = false;
                    if (cm.GetMenuItem(loc, i, ref name, ref act, ref sep) &&
                        string.Equals(act, actionName, StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
            }
            catch { }
            return false;
        }

        private static void EnsureRibbonCommand()
        {
            try
            {
                RibbonBar ribbonBar = new RibbonBar();
                RibbonTab tab = ribbonBar.GetTab(RIBBON_TAB_NAME);
                if (tab == null)
                {
                    tab = ribbonBar.AddTab(RIBBON_TAB_NAME);
                }

                // 清理旧版 B 方案功能区分组（教程核心插件）
                try
                {
                    RibbonCommandGroup legacyB = tab.GetCommandGroup("教程核心插件");
                    if (legacyB != null)
                    {
                        var cmdsB = legacyB.GetCommands(true);
                        if (cmdsB != null)
                        {
                            foreach (RibbonCommand c in new System.Collections.Generic.List<RibbonCommand>(cmdsB.Values))
                            {
                                try { c.Remove(); } catch { }
                            }
                        }
                        legacyB.Remove();
                    }
                }
                catch { }

                RibbonCommandGroup group = tab.GetCommandGroup(RIBBON_GROUP_NAME);
                if (group == null)
                {
                    group = tab.AddCommandGroup(RIBBON_GROUP_NAME);
                }
                else
                {
                    // 清理同名分组下残留的旧脚本/重复按钮，只保留当前原生 API 按钮
                    try
                    {
                        var existingCmds = group.GetCommands(true);
                        if (existingCmds != null)
                        {
                            foreach (RibbonCommand c in new System.Collections.Generic.List<RibbonCommand>(existingCmds.Values))
                            {
                                string act = (c.ActionCommandLine ?? "").Trim();
                                if (!string.Equals(act, ACTION_NAME, StringComparison.OrdinalIgnoreCase))
                                {
                                    try { c.Remove(); } catch { }
                                }
                            }
                        }
                    }
                    catch { }
                }

                RibbonCommand existingCmd = group.GetCommand(ACTION_NAME);
                if (existingCmd != null)
                {
                    try
                    {
                        if (string.IsNullOrEmpty(existingCmd.SvgIcon) ||
                            existingCmd.SvgIcon.IndexOf("export_merge_api_logo_v2.svg", StringComparison.OrdinalIgnoreCase) < 0)
                        {
                            existingCmd.Remove();
                            existingCmd = null;
                        }
                    }
                    catch { }
                }
                if (existingCmd == null)
                {
                    RibbonIcon icon = TryCreateRibbonIcon(ribbonBar);
                    string shortDesc = "原生 API 可视化勾选页面并导出合并为单个 DWG / DXF 图纸";
                    string longDesc = "基于 EPLAN 2025 DataModel 与 HEServices 原生 API：毫秒级加载页面与中文结构描述、实时缩略图、ACadSharp 免 AutoCAD 内存直合引擎 + AutoCAD Core Console + 纯 DXF 三引擎合并、方案临时托管自动还原。";
                    if (icon != null)
                    {
                        group.AddCommand(RIBBON_BUTTON_TEXT, ACTION_NAME, shortDesc, longDesc, icon);
                    }
                    else
                    {
                        group.AddCommand(RIBBON_BUTTON_TEXT, ACTION_NAME, shortDesc, longDesc);
                    }
                }
            }
            catch { }
        }

        private static void RemoveRibbonCommand()
        {
            try
            {
                RibbonBar ribbonBar = new RibbonBar();
                RibbonTab tab = ribbonBar.GetTab(RIBBON_TAB_NAME);
                if (tab == null) return;

                RibbonCommandGroup group = tab.GetCommandGroup(RIBBON_GROUP_NAME);
                if (group != null)
                {
                    RibbonCommand cmd = group.GetCommand(ACTION_NAME);
                    if (cmd != null) cmd.Remove();

                    var remaining = group.GetCommands(true);
                    if (remaining == null || remaining.Count == 0)
                    {
                        group.Remove();
                    }
                }

                RibbonCommandGroup[] groups = tab.CommandGroups;
                if (groups == null || groups.Length == 0)
                {
                    tab.Remove();
                }
            }
            catch { }
        }

        private static RibbonIcon TryCreateRibbonIcon(RibbonBar ribbonBar)
        {
            try
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "EplanExportMergeAddIn");
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                string svgPath = Path.Combine(dir, "export_merge_api_logo_v2.svg");
                string svg =
                    "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"32\" height=\"32\" viewBox=\"0 0 32 32\">" +
                    "<defs><linearGradient id=\"bg\" x1=\"0\" y1=\"0\" x2=\"1\" y2=\"1\">" +
                    "<stop offset=\"0%\" stop-color=\"#0F6CBD\"/><stop offset=\"100%\" stop-color=\"#008B8B\"/>" +
                    "</linearGradient></defs>" +
                    "<rect x=\"2\" y=\"2\" width=\"28\" height=\"28\" rx=\"6\" fill=\"url(#bg)\"/>" +
                    "<rect x=\"6\" y=\"6.5\" width=\"9\" height=\"6.8\" rx=\"1.2\" fill=\"#FFFFFF\" fill-opacity=\"0.95\"/>" +
                    "<rect x=\"17\" y=\"6.5\" width=\"9\" height=\"6.8\" rx=\"1.2\" fill=\"#BDE0FE\"/>" +
                    "<rect x=\"6\" y=\"15.2\" width=\"9\" height=\"6.8\" rx=\"1.2\" fill=\"#BDE0FE\"/>" +
                    "<rect x=\"17\" y=\"15.2\" width=\"9\" height=\"6.8\" rx=\"1.2\" fill=\"#FFFFFF\" fill-opacity=\"0.95\"/>" +
                    "<rect x=\"6\" y=\"23.5\" width=\"20\" height=\"4.2\" rx=\"1.5\" fill=\"#FFB703\"/>" +
                    "<path d=\"M13 25.6 L21 25.6 M19 24.1 L21.2 25.6 L19 27.1\" fill=\"none\" stroke=\"#0B2545\" stroke-width=\"1.4\" stroke-linecap=\"round\" stroke-linejoin=\"round\"/>" +
                    "</svg>";
                File.WriteAllText(svgPath, svg, new UTF8Encoding(false));
                return ribbonBar.AddIcon(svgPath);
            }
            catch
            {
                return null;
            }
        }
    }

    /// <summary>
    /// EPLAN 动作注册：打开三引擎导出合并工作台（支持可选 /FILTER /SELECT /OUTDIR /OUTNAME /ENGINE 参数）
    /// </summary>
    public class ExportMergeApiAction : IEplAction
    {
        private class WindowHandleWrapper : IWin32Window
        {
            private readonly IntPtr _hwnd;
            public WindowHandleWrapper(IntPtr hwnd) { _hwnd = hwnd; }
            public IntPtr Handle { get { return _hwnd; } }
        }

        public bool OnRegister(ref string Name, ref int Ordinal)
        {
            Name = AddInModule.ACTION_NAME;
            Ordinal = 20;
            return true;
        }

        public bool Execute(ActionCallingContext oActionCallingContext)
        {
            try
            {
                string initialFilter = "";
                string initialSelect = "";
                string overrideOutDir = "";
                string overrideOutName = "";
                string overrideEngine = "";
                if (oActionCallingContext != null)
                {
                    oActionCallingContext.GetParameter("FILTER", ref initialFilter);
                    oActionCallingContext.GetParameter("SELECT", ref initialSelect);
                    oActionCallingContext.GetParameter("OUTDIR", ref overrideOutDir);
                    oActionCallingContext.GetParameter("OUTNAME", ref overrideOutName);
                    oActionCallingContext.GetParameter("ENGINE", ref overrideEngine);
                }

                IntPtr ownerHwnd = IntPtr.Zero;
                try { ownerHwnd = Process.GetCurrentProcess().MainWindowHandle; } catch { }

                using (ExportMergeWorkbenchForm dlg = new ExportMergeWorkbenchForm(initialFilter, initialSelect, overrideOutDir, overrideOutName, overrideEngine))
                {
                    if (ownerHwnd != IntPtr.Zero)
                    {
                        dlg.ShowDialog(new WindowHandleWrapper(ownerHwnd));
                    }
                    else
                    {
                        dlg.ShowDialog();
                    }
                }
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "打开导出合并 DWG/DXF 工作台（API 版）时发生异常：\r\n" + ex.ToString(),
                    "导出合并 DWG/DXF (API)",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return false;
            }
        }

        public void GetActionProperties(ref ActionProperties actionProperties)
        {
            string[] paramNames = new string[] { "FILTER", "SELECT", "OUTDIR", "OUTNAME", "ENGINE" };
            for (int i = 0; i < paramNames.Length; i++)
            {
                ActionParameterProperties p = new ActionParameterProperties();
                p.Set(paramNames[i]);
                actionProperties.AddParameter(p);
            }
        }
    }
}
