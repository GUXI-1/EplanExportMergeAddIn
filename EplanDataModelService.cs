using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Base;
using Eplan.EplApi.DataModel;
using Eplan.EplApi.HEServices;

namespace EplanTools.EplAddin.ExportMergeDwgDxf
{
    /// <summary>
    /// EPLAN 2025 原生 DataModel + HEServices 数据服务：
    /// 1. 内存级读取当前打开项目的全部页面、真实图框尺寸、页类型及中文结构标识符描述（无需外部导出中转文件）
    /// 2. 直接调用 HEServices.Export.GraphicPageEx 渲染高精度 PNG 缩略图
    /// 3. 直接调用 HEServices.Reports 更新项目报表
    /// 4. 调用 EPLAN 官方 DWG/DXF 导出并建立页面元数据与导出文件的精确一一映射
    /// </summary>
    internal class EplanDataModelService
    {
        private Project _activeProject;
        private Dictionary<string, Page> _pageCache = new Dictionary<string, Page>(StringComparer.OrdinalIgnoreCase);

        public Project ActiveProject { get { return _activeProject; } }

        public Project RefreshActiveProject()
        {
            _pageCache.Clear();
            _activeProject = null;

            try
            {
                SelectionSet sel = new SelectionSet();
                sel.LockProjectByDefault = false;
                sel.LockSelectionByDefault = false;
                _activeProject = sel.GetCurrentProject(false);
            }
            catch { }

            if (_activeProject == null)
            {
                try
                {
                    using (ProjectManager pm = new ProjectManager())
                    {
                        pm.LockProjectByDefault = false;
                        _activeProject = pm.CurrentProject;
                        if (_activeProject == null)
                        {
                            Project[] opens = pm.OpenProjects;
                            if (opens != null && opens.Length > 0) _activeProject = opens[0];
                        }
                    }
                }
                catch { }
            }

            return _activeProject;
        }

        public HashSet<string> GetCurrentlySelectedPageNames()
        {
            HashSet<string> set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                SelectionSet sel = new SelectionSet();
                sel.LockProjectByDefault = false;
                sel.LockSelectionByDefault = false;
                Page[] pages = sel.GetSelectedPages();
                if (pages != null)
                {
                    for (int i = 0; i < pages.Length; i++)
                    {
                        string name = ReadPageFullName(pages[i]);
                        if (!string.IsNullOrEmpty(name)) set.Add(name);
                    }
                }
            }
            catch { }
            return set;
        }

        public List<PageItem> LoadProjectPages(Action<string> log)
        {
            List<PageItem> items = new List<PageItem>();
            _pageCache.Clear();

            Project prj = RefreshActiveProject();
            if (prj == null)
            {
                if (log != null) log("未检测到当前打开的 EPLAN 项目。");
                return items;
            }

            Stopwatch sw = Stopwatch.StartNew();

            // 1. 直接从 DataModel.Location 读取项目结构标识符中文描述（如 =LCD -> LCD 自动螺丝机, ++MP1 -> PLC安装板）
            Dictionary<string, string> descMap = ReadStructureDescriptions(prj);

            // 2. 直接遍历内存中的 Project.Pages
            Page[] pages = null;
            try { pages = prj.Pages; } catch { }
            if (pages == null || pages.Length == 0)
            {
                if (log != null) log("当前项目不包含页面。");
                return items;
            }

            // 预先从各页属性补全结构描述（防某些结构项未在 LocationObjects 出现）
            for (int i = 0; i < pages.Length; i++)
            {
                HarvestPageStructureDescriptions(pages[i], descMap);
            }

            for (int i = 0; i < pages.Length; i++)
            {
                Page page = pages[i];
                if (page == null) continue;

                string fullName = ReadPageFullName(page);
                if (string.IsNullOrEmpty(fullName)) continue;
                _pageCache[fullName] = page;

                string desc = ReadMultiLangProperty(page.Properties.PAGE_NOMINATIOMN);
                string plotFrame = ReadSimpleProperty(page.Properties.PAGE_FORMPLOT);
                // 25020 (PAGE_COUNTERPAGENUMBER) 才是全项目连续页码；PAGE_COUNTER (11012) 只是结构内页号
                int seqNo = ReadIntProperty(page.Properties.PAGE_COUNTERPAGENUMBER, i + 1);

                PageItem item = PageItem.ParseFromFullName(fullName, desc, seqNo, plotFrame, descMap);

                try { item.PageTypeName = page.PageTypeName ?? ""; } catch { }
                try { item.IsReportPage = (page.ReportBlock != null); } catch { }
                item.IsHeavyModelView = DetectHeavyModelView(page, item);

                try
                {
                    PointD sz = page.Size;
                    if (sz.X > 50.0 && sz.X < 5000.0 && sz.Y > 50.0 && sz.Y < 5000.0)
                    {
                        item.PreviewWidthMm = sz.X;
                        item.PreviewHeightMm = sz.Y;
                    }
                }
                catch { }

                items.Add(item);
            }

            items.Sort(delegate(PageItem a, PageItem b)
            {
                int cmp = a.SeqNo.CompareTo(b.SeqNo);
                if (cmp != 0) return cmp;
                return new NaturalPathComparer().Compare(a.FullName, b.FullName);
            });

            sw.Stop();
            if (log != null)
            {
                log(string.Format(
                    "已通过 EPLAN DataModel API 加载项目“{0}”：共 {1} 页，{2} 条结构描述，耗时 {3} ms。",
                    prj.ProjectName, items.Count, descMap.Count, sw.ElapsedMilliseconds));
            }
            return items;
        }

        private static Dictionary<string, string> ReadStructureDescriptions(Project prj)
        {
            Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                Location[] locs = prj.GetLocationObjects();
                if (locs == null) return map;

                for (int i = 0; i < locs.Length; i++)
                {
                    Location loc = locs[i];
                    if (loc == null) continue;
                    string desc = "";
                    try { desc = ReadMultiLangProperty(loc.Properties.LOCATION_DESCRIPTION); } catch { }
                    if (string.IsNullOrEmpty(desc)) continue;

                    string prefix = HierarchyToPrefix(loc.HierarchyId);
                    string rawName = "";
                    try { rawName = (loc.Name ?? "").Trim(); } catch { }
                    string withPrefix = "";
                    try { withPrefix = ReadSimpleProperty(loc.Properties.LOCATION_FULLNAME_WITHPREFIX); } catch { }
                    string fullName = "";
                    try { fullName = ReadSimpleProperty(loc.Properties.LOCATION_FULLNAME); } catch { }

                    AddDescriptionKey(map, withPrefix, desc);
                    if (!string.IsNullOrEmpty(prefix) && !string.IsNullOrEmpty(rawName))
                    {
                        AddDescriptionKey(map, prefix + rawName, desc);
                    }
                    if (!string.IsNullOrEmpty(prefix) && !string.IsNullOrEmpty(fullName))
                    {
                        AddDescriptionKey(map, prefix + fullName, desc);
                    }
                    AddDescriptionKey(map, rawName, desc);
                }
            }
            catch { }
            return map;
        }

        private static void HarvestPageStructureDescriptions(Page page, Dictionary<string, string> map)
        {
            if (page == null) return;
            try
            {
                PagePropertyList props = page.Properties;
                TryRecordCodeDesc(map, "=", ReadSimpleProperty(props.DESIGNATION_PLANT), ReadMultiLangProperty(props.DESIGNATION_PLANT_DESCR));
                TryRecordCodeDesc(map, "++", ReadSimpleProperty(props.DESIGNATION_PLACEOFINSTALLATION), ReadMultiLangProperty(props.DESIGNATION_PLACEOFINSTALLATION_DESCR));
                TryRecordCodeDesc(map, "+", ReadSimpleProperty(props.DESIGNATION_LOCATION), ReadMultiLangProperty(props.DESIGNATION_LOCATION_DESCR));
                TryRecordCodeDesc(map, "&", ReadSimpleProperty(props.DESIGNATION_DOCTYPE), ReadMultiLangProperty(props.DESIGNATION_DOCTYPE_DESCR));
            }
            catch { }
        }

        private static void TryRecordCodeDesc(Dictionary<string, string> map, string prefix, string code, string desc)
        {
            if (string.IsNullOrEmpty(code) || string.IsNullOrEmpty(desc)) return;
            string clean = code.Trim();
            if (clean.StartsWith(prefix, StringComparison.Ordinal))
            {
                AddDescriptionKey(map, clean, desc);
                AddDescriptionKey(map, clean.Substring(prefix.Length).Trim(), desc);
            }
            else
            {
                AddDescriptionKey(map, prefix + clean, desc);
                AddDescriptionKey(map, clean, desc);
            }
        }

        private static void AddDescriptionKey(Dictionary<string, string> map, string key, string desc)
        {
            if (string.IsNullOrEmpty(key) || string.IsNullOrEmpty(desc)) return;
            string k = key.Trim();
            if (k.Length == 0) return;
            if (!map.ContainsKey(k)) map[k] = desc.Trim();
        }

        private static string HierarchyToPrefix(Project.Hierarchy h)
        {
            if (h == Project.Hierarchy.Functional) return "==";
            if (h == Project.Hierarchy.Plant) return "=";
            if (h == Project.Hierarchy.Place) return "++";
            if (h == Project.Hierarchy.Location) return "+";
            if (h == Project.Hierarchy.Document) return "&";
            if (h == Project.Hierarchy.UserDef) return "#";
            return "";
        }

        private static string ReadPageFullName(Page page)
        {
            if (page == null) return "";
            try
            {
                string n = ReadSimpleProperty(page.Properties.PAGE_FULLNAME);
                if (!string.IsNullOrEmpty(n)) return n;
            }
            catch { }
            try { return (page.Name ?? "").Trim(); } catch { }
            return "";
        }

        private static string ReadSimpleProperty(PropertyValue pv)
        {
            try
            {
                if (pv == null || pv.IsEmpty) return "";
                return CleanLocalizedText(pv.ToString());
            }
            catch { return ""; }
        }

        private static int ReadIntProperty(PropertyValue pv, int fallback)
        {
            try
            {
                if (pv == null || pv.IsEmpty) return fallback;
                int v = pv.ToInt();
                if (v > 0) return v;
            }
            catch
            {
                try
                {
                    int parsed;
                    if (pv != null && !pv.IsEmpty && int.TryParse(pv.ToString(), out parsed) && parsed > 0) return parsed;
                }
                catch { }
            }
            return fallback;
        }

        private static string ReadMultiLangProperty(PropertyValue pv)
        {
            if (pv == null) return "";
            try
            {
                if (pv.IsEmpty) return "";
                MultiLangString mls = pv.ToMultiLangString();
                if (mls != null && mls.ContainsData())
                {
                    string s = TryGetLang(mls, ISOCode.Language.L_zh_CN);
                    if (!string.IsNullOrEmpty(s)) return s;
                    s = TryGetLang(mls, ISOCode.Language.L___);
                    if (!string.IsNullOrEmpty(s)) return s;
                    s = TryGetLang(mls, ISOCode.Language.L_en_US);
                    if (!string.IsNullOrEmpty(s)) return s;
                    s = TryGetLang(mls, ISOCode.Language.L_en_EN);
                    if (!string.IsNullOrEmpty(s)) return s;
                    s = CleanLocalizedText(mls.GetAsString());
                    if (!string.IsNullOrEmpty(s)) return s;
                }
            }
            catch { }

            try
            {
                if (!pv.IsEmpty) return CleanLocalizedText(pv.ToString());
            }
            catch { }
            return "";
        }

        private static string TryGetLang(MultiLangString mls, ISOCode.Language lang)
        {
            try
            {
                string s = mls.GetStringToDisplay(lang);
                if (!string.IsNullOrEmpty(s) && s.Trim().Length > 0) return CleanLocalizedText(s);
            }
            catch { }
            try
            {
                string s = mls.GetString(lang);
                if (!string.IsNullOrEmpty(s) && s.Trim().Length > 0) return CleanLocalizedText(s);
            }
            catch { }
            return "";
        }

        private static string CleanLocalizedText(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return "";
            string t = raw.Trim();
            if (t.Contains("@") && t.Contains(";"))
            {
                Match mCn = Regex.Match(t, @"zh_CN@([^;]+)");
                if (mCn.Success) return mCn.Groups[1].Value.Trim();
                Match mAny = Regex.Match(t, @"[a-zA-Z?]{2}_[a-zA-Z?]{2}@([^;]+)");
                if (mAny.Success) return mAny.Groups[1].Value.Trim();
            }
            return t;
        }

        public List<string> DiscoverExportSchemes()
        {
            HashSet<string> schemes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                Settings st = new Settings();
                string[] keys = new string[] { "USER.DXF.SCHEMES.Default", "USER.DXF.SCHEMES.LastUsed" };
                for (int i = 0; i < keys.Length; i++)
                {
                    try
                    {
                        string val = st.GetStringSetting(keys[i], 0);
                        if (!string.IsNullOrEmpty(val) && val.Trim().Length > 0) schemes.Add(val.Trim());
                    }
                    catch { }
                }
            }
            catch { }

            try
            {
                string mdSchemes = PathMap.SubstitutePath("$(MD_SCHEMES)");
                if (!string.IsNullOrEmpty(mdSchemes) && Directory.Exists(mdSchemes))
                {
                    string[] files = Directory.GetFiles(mdSchemes, "*.xml", SearchOption.AllDirectories);
                    for (int i = 0; i < files.Length; i++)
                    {
                        string fn = Path.GetFileNameWithoutExtension(files[i]);
                        if (fn.IndexOf("dxf", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            fn.IndexOf("dwg", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            fn.IndexOf("cad", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            schemes.Add(fn);
                        }
                    }
                }
            }
            catch { }

            schemes.Add("Standard Settings");
            List<string> result = new List<string>(schemes);
            result.Sort(StringComparer.OrdinalIgnoreCase);
            return result;
        }

        public bool UpdateProjectReports(Action<string> log)
        {
            try
            {
                if (_activeProject != null && _activeProject.IsOpen)
                {
                    if (log != null) log("正在调用 EPLAN HEServices.Reports 更新项目报表...");
                    using (Reports reports = new Reports())
                    {
                        reports.GenerateProject(_activeProject);
                    }
                    if (log != null) log("项目报表更新完成。");
                    return true;
                }
            }
            catch (Exception ex)
            {
                if (log != null) log("HEServices.Reports 返回异常，尝试命令行更新报表：" + ex.Message);
            }

            try
            {
                ActionCallingContext ctx = new ActionCallingContext();
                ctx.AddParameter("TYPE", "UPDATEPROJECT");
                if (_activeProject != null && !string.IsNullOrEmpty(_activeProject.ProjectLinkFilePath))
                {
                    ctx.AddParameter("PROJECTNAME", _activeProject.ProjectLinkFilePath);
                }
                bool ok = new CommandLineInterpreter().Execute("reports", ctx);
                if (log != null) log(ok ? "项目报表更新完成。" : "提示：报表更新动作返回 false，继续导出。");
                return ok;
            }
            catch (Exception ex)
            {
                if (log != null) log("报表更新异常（已跳过）：" + ex.Message);
                return false;
            }
        }

        public string ExportSinglePageThumbnail(PageItem item, string outDir)
        {
            if (item == null || string.IsNullOrEmpty(item.FullName)) return "";
            try
            {
                if (!Directory.Exists(outDir)) Directory.CreateDirectory(outDir);
                string key = NormalizePageKey(item.FullName);

                // 先查缓存
                string cached = FindMatchingFile(outDir, "*.png", key);
                if (!string.IsNullOrEmpty(cached)) return cached;

                Page livePage;
                if (_pageCache.TryGetValue(item.FullName, out livePage) && livePage != null && livePage.IsValid)
                {
                    try
                    {
                        using (Export exp = new Export())
                        {
                            string created = exp.GraphicPageEx(
                                livePage,
                                outDir,
                                Export.Format.PNG,
                                24,
                                360,
                                Export.Compression.None,
                                false);
                            if (!string.IsNullOrEmpty(created) && File.Exists(created))
                            {
                                return created;
                            }
                            string scanned = FindMatchingFile(outDir, "*.png", key);
                            if (!string.IsNullOrEmpty(scanned)) return scanned;
                        }
                    }
                    catch
                    {
                        // 回退到标准 GRAPHICPAGE 动作
                    }
                }

                ActionCallingContext ctx = new ActionCallingContext();
                ctx.AddParameter("TYPE", "GRAPHICPAGE");
                if (_activeProject != null && !string.IsNullOrEmpty(_activeProject.ProjectLinkFilePath))
                {
                    ctx.AddParameter("PROJECTNAME", _activeProject.ProjectLinkFilePath);
                }
                ctx.AddParameter("DESTINATIONPATH", outDir);
                ctx.AddParameter("PAGENAME", item.FullName);
                ctx.AddParameter("FORMAT", "PNG");
                ctx.AddParameter("IMAGEWIDTH", "360");
                ctx.AddParameter("COLORDEPTH", "24");
                ctx.AddParameter("BLACKWHITE", "0");
                ctx.AddParameter("IMAGECOMPRESSION", "NONE");
                ctx.AddParameter("USEPAGEFILTER", "0");
                new CommandLineInterpreter().Execute("export", ctx);

                return FindMatchingFile(outDir, "*.png", key);
            }
            catch
            {
                return "";
            }
        }

        private static bool DetectHeavyModelView(Page page, PageItem item)
        {
            if (item != null && item.IsReportPage) return false;
            try
            {
                if (page != null && page.ReportBlock != null) return false;
                if (page != null && page.PageType == DocumentTypeManager.DocumentType.ModelView) return true;
            }
            catch { }

            string pt = item != null ? (item.PageTypeName ?? "") : "";
            if (pt.IndexOf("模型视图", StringComparison.OrdinalIgnoreCase) >= 0 ||
                pt.IndexOf("ModelView", StringComparison.OrdinalIgnoreCase) >= 0 ||
                pt.IndexOf("Model view", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return true;
            }

            string desc = item != null ? (item.Description ?? "") : "";
            if (desc.IndexOf("3D", StringComparison.OrdinalIgnoreCase) >= 0 &&
                (desc.IndexOf("布局", StringComparison.OrdinalIgnoreCase) >= 0 ||
                 desc.IndexOf("视图", StringComparison.OrdinalIgnoreCase) >= 0 ||
                 desc.IndexOf("模型", StringComparison.OrdinalIgnoreCase) >= 0))
            {
                return true;
            }
            return false;
        }

        public bool ExportDwgOrDxf(
            SourceMode mode,
            List<PageItem> selectedPages,
            bool exportAsDwg,
            string exportScheme,
            string exportLanguage,
            string destinationDir,
            MergeOptions opt,
            Action<string> log,
            Action<int, int, string, bool, bool, double> onProgress,
            Func<bool> isCancelled)
        {
            if (!Directory.Exists(destinationDir)) Directory.CreateDirectory(destinationDir);
            string projectPath = (_activeProject != null) ? (_activeProject.ProjectLinkFilePath ?? "") : "";
            CommandLineInterpreter cli = new CommandLineInterpreter();

            using (EplanExportSchemeScope schemeScope = new EplanExportSchemeScope(exportScheme, exportAsDwg, opt, log))
            {
                string effectiveScheme = !string.IsNullOrEmpty(exportScheme) ? exportScheme : schemeScope.ResolvedSchemeName;

                if (selectedPages != null && selectedPages.Count > 0)
                {
                    // 智能分批 DWGPAGE/DXFPAGE 导出：
                    // - 普通原理图/报表页：每批 10 页（约 2~3 秒/批，兼顾提速与随时响应“取消任务”）
                    // - 大型 3D 模型视图页：单页独立批次并输出明确耗时提示
                    string typeParam = exportAsDwg ? "DWGPAGE" : "DXFPAGE";
                    List<List<PageItem>> batches = BuildSmartBatches(selectedPages, 10);
                    int donePages = 0;
                    int totalPages = selectedPages.Count;

                    for (int b = 0; b < batches.Count; b++)
                    {
                        if (isCancelled != null && isCancelled())
                        {
                            if (log != null) log(string.Format("用户已取消导出（已完成 {0}/{1} 页）。", donePages, totalPages));
                            return false;
                        }

                        List<PageItem> batch = batches[b];
                        bool isHeavy = (batch.Count == 1 && batch[0].IsHeavyModelView);
                        if (isHeavy)
                        {
                            if (log != null)
                            {
                                log(string.Format("正在导出 [{0}/{1}] {2}（大型 3D 布局/模型视图页，图元量大，EPLAN 单页导出较耗时，请稍候）...",
                                    donePages + 1, totalPages, batch[0].FullName));
                            }
                        }
                        else if (log != null)
                        {
                            log(string.Format("正在导出第 {0}/{1} 批（第 {2}~{3}/{4} 页，格式={5}）...",
                                b + 1, batches.Count, donePages + 1, donePages + batch.Count, totalPages, exportAsDwg ? "DWG" : "DXF"));
                        }

                        if (onProgress != null) onProgress(donePages, totalPages, batch[0].FullName, isHeavy, false, 0.0);

                        ActionCallingContext ctx = new ActionCallingContext();
                        ctx.AddParameter("TYPE", typeParam);
                        ctx.AddParameter("TARGET", "Disk");
                        ctx.AddParameter("DESTINATIONPATH", destinationDir);
                        if (!string.IsNullOrEmpty(projectPath)) ctx.AddParameter("PROJECTNAME", projectPath);
                        if (!string.IsNullOrEmpty(effectiveScheme)) ctx.AddParameter("EXPORTSCHEME", effectiveScheme);
                        if (!string.IsNullOrEmpty(exportLanguage)) ctx.AddParameter("LANGUAGE", exportLanguage);

                        if (batch.Count == 1)
                        {
                            ctx.AddParameter("PAGENAME", batch[0].FullName);
                        }
                        else
                        {
                            for (int i = 0; i < batch.Count; i++)
                            {
                                ctx.AddParameter("PAGENAME" + (i + 1).ToString(CultureInfo.InvariantCulture), batch[i].FullName);
                            }
                        }

                        Stopwatch swBatch = Stopwatch.StartNew();
                        cli.Execute("export", ctx);
                        swBatch.Stop();

                        donePages += batch.Count;
                        if (isHeavy && log != null)
                        {
                            log(string.Format("3D 布局页导出完成：{0}（单页耗时 {1:F1} s）", batch[0].FullName, swBatch.Elapsed.TotalSeconds));
                        }
                        if (onProgress != null) onProgress(donePages, totalPages, batch[batch.Count - 1].FullName, isHeavy, true, swBatch.Elapsed.TotalSeconds);
                    }
                    return true;
                }
                else
                {
                    string typeParam = exportAsDwg ? "DWGPROJECT" : "DXFPROJECT";
                    ActionCallingContext ctx = new ActionCallingContext();
                    ctx.AddParameter("TYPE", typeParam);
                    ctx.AddParameter("TARGET", "Disk");
                    ctx.AddParameter("DESTINATIONPATH", destinationDir);
                    if (!string.IsNullOrEmpty(projectPath)) ctx.AddParameter("PROJECTNAME", projectPath);
                    if (!string.IsNullOrEmpty(effectiveScheme)) ctx.AddParameter("EXPORTSCHEME", effectiveScheme);
                    if (!string.IsNullOrEmpty(exportLanguage)) ctx.AddParameter("LANGUAGE", exportLanguage);

                    if (log != null) log(string.Format("正在调用 EPLAN 导出全项目：TYPE={0}", typeParam));
                    return cli.Execute("export", ctx);
                }
            }
        }

        private static List<List<PageItem>> BuildSmartBatches(List<PageItem> pages, int normalBatchSize)
        {
            List<List<PageItem>> batches = new List<List<PageItem>>();
            List<PageItem> cur = new List<PageItem>();
            for (int i = 0; i < pages.Count; i++)
            {
                PageItem p = pages[i];
                if (p.IsHeavyModelView)
                {
                    if (cur.Count > 0) { batches.Add(cur); cur = new List<PageItem>(); }
                    batches.Add(new List<PageItem> { p });
                }
                else
                {
                    cur.Add(p);
                    if (cur.Count >= normalBatchSize)
                    {
                        batches.Add(cur);
                        cur = new List<PageItem>();
                    }
                }
            }
            if (cur.Count > 0) batches.Add(cur);
            return batches;
        }

        private static string FindMatchingFile(string dir, string pattern, string normalizedKey)
        {
            if (!Directory.Exists(dir)) return "";
            string[] files = Directory.GetFiles(dir, pattern, SearchOption.AllDirectories);
            for (int i = 0; i < files.Length; i++)
            {
                if (NormalizePageKey(Path.GetFileNameWithoutExtension(files[i])) == normalizedKey)
                {
                    return files[i];
                }
            }
            return "";
        }

        public static string NormalizePageKey(string name)
        {
            if (string.IsNullOrEmpty(name)) return "";
            return Regex.Replace(name.Trim(), @"[\\/:*?""<>|\s]+", "_").ToUpperInvariant();
        }
    }

    /// <summary>
    /// 临时托管 EPLAN DXF/DWG 导出方案（符号成块/表格成块/图框成块/不可见属性/格式），导出完毕或异常时自动还原。
    /// 若当前为只读内置方案（如 Standard Settings），自动安全跳过。
    /// </summary>
    internal sealed class EplanExportSchemeScope : IDisposable
    {
        private readonly Settings _settings;
        private readonly string _schemePath;
        private readonly List<KeyValuePair<string, bool>> _boolBackups = new List<KeyValuePair<string, bool>>();
        private readonly List<KeyValuePair<string, int>> _intBackups = new List<KeyValuePair<string, int>>();
        private readonly Action<string> _log;
        private bool _disposed;

        public string ResolvedSchemeName { get; private set; }

        public EplanExportSchemeScope(string preferredScheme, bool exportAsDwg, MergeOptions opt, Action<string> log)
        {
            _log = log;
            _settings = new Settings();
            ResolvedSchemeName = ResolveScheme(_settings, preferredScheme);
            _schemePath = "USER.DXF.SCHEMES." + ResolvedSchemeName;

            if (opt == null || !opt.ManageSchemeSettings || string.IsNullOrEmpty(ResolvedSchemeName)) return;

            TrySetBool("EXPORT.SYMBOLS_AS_BLOCKS", opt.SchemeSymbolsAsBlocks);
            TrySetBool("EXPORT.FORMS_AS_BLOCKS", opt.SchemeFormsAsBlocks);
            TrySetBool("EXPORT.STD_SHEETS_AS_BLOCKS", opt.SchemePlotFramesAsBlocks);
            TrySetBool("EXPORT.INVISIBLE_PROPERTIES", opt.SchemeInvisibleProperties);
            TrySetInt("EXPORT.FILE_FORMAT", exportAsDwg ? 1 : 0);

            if (_boolBackups.Count + _intBackups.Count > 0 && _log != null)
            {
                _log(string.Format("已临时托管 EPLAN 导出方案“{0}”的 {1} 项参数（导出完成后自动还原）。",
                    ResolvedSchemeName, _boolBackups.Count + _intBackups.Count));
            }
        }

        private static string ResolveScheme(Settings st, string preferred)
        {
            if (!string.IsNullOrWhiteSpace(preferred)) return preferred.Trim();
            string[] keys = new string[] { "USER.DXF.SCHEMES.LastUsed", "USER.DXF.SCHEMES.Default" };
            for (int i = 0; i < keys.Length; i++)
            {
                try
                {
                    string v = st.GetStringSetting(keys[i], 0);
                    if (!string.IsNullOrWhiteSpace(v)) return v.Trim();
                }
                catch { }
            }
            return "";
        }

        private void TrySetBool(string leaf, bool newVal)
        {
            string key = _schemePath + ".Data<." + leaf;
            try
            {
                bool oldVal = _settings.GetBoolSetting(key, 0);
                if (oldVal == newVal) return;
                _settings.SetBoolSetting(key, newVal, 0);
                _boolBackups.Add(new KeyValuePair<string, bool>(key, oldVal));
            }
            catch { }
        }

        private void TrySetInt(string leaf, int newVal)
        {
            string key = _schemePath + ".Data<." + leaf;
            try
            {
                int oldVal = _settings.GetNumericSetting(key, 0);
                if (oldVal == newVal) return;
                _settings.SetNumericSetting(key, newVal, 0);
                _intBackups.Add(new KeyValuePair<string, int>(key, oldVal));
            }
            catch { }
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            for (int i = _boolBackups.Count - 1; i >= 0; i--)
            {
                try { _settings.SetBoolSetting(_boolBackups[i].Key, _boolBackups[i].Value, 0); } catch { }
            }
            for (int i = _intBackups.Count - 1; i >= 0; i--)
            {
                try { _settings.SetNumericSetting(_intBackups[i].Key, _intBackups[i].Value, 0); } catch { }
            }
            if (_boolBackups.Count + _intBackups.Count > 0 && _log != null)
            {
                _log(string.Format("已自动还原 EPLAN 导出方案“{0}”的原始参数。", ResolvedSchemeName));
            }
        }
    }
}
