using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace EplanTools.EplAddin.ExportMergeDwgDxf
{
    internal enum SourceMode
    {
        CurrentProject = 0,
        SelectedPages = 1,
        ExistingFolder = 2
    }

    internal enum OutputFormatMode
    {
        DwgOnly = 0,
        DxfOnly = 1,
        BothDwgAndDxf = 2
    }

    internal enum LayoutMode
    {
        Grid = 0,
        HorizontalRow = 1,
        VerticalColumn = 2,
        MultiLayoutTabs = 3
    }

    internal enum RowBreakRule
    {
        ByLocation = 0,          // 位置代号分行（+ / ++ 变化自动换行）
        ByFunction = 1,          // 高层代号分行（= 变化自动换行）
        ByDocumentType = 2,      // 文档类型分行（& 变化自动换行）
        ContinuousGrid = 3,      // 连续网格排列
        PickedOrder = 4,         // 勾选先后排序
        PageNumberDescending = 5,// 按页码降序
        HorizontalSingle = 6,    // 横向单行排列
        VerticalSingle = 7,      // 纵向单列排列
        MultiLayoutTabs = 8      // 多布局选项卡（每页独立 Layout）
    }

    internal enum PageScaleMode
    {
        A3UniformHeight = 0,   // A3 等高（统一缩放到 297mm 高）
        A3UniformWidth = 1,    // A3 等宽（统一缩放到 420mm 宽）
        KeepOriginal = 2       // 保持原尺寸（不缩放）
    }

    internal enum SortMode
    {
        EplanPageNumber = 0,
        NaturalName = 1,
        OrdinalName = 2,
        LastWriteTime = 3
    }

    internal enum EngineMode
    {
        Auto = 0,                // 自动选择（优先 ACadSharp 免 CAD 内存直合；多布局切 AutoCAD）
        AcadSharpInMemory = 1,   // 强制 ACadSharp 免 AutoCAD 内存直合引擎
        AutoCadCoreConsole = 2,  // 强制 AutoCAD Core Console 引擎
        PureDxfEngine = 3        // 强制内置纯代码 DXF 引擎
    }

    internal class StructureSegmentInfo
    {
        public string Prefix = "";      // == / = / ++ / + / & / #
        public string Code = "";        // 如 LCD / MP1 / OP2 / DOC / SV
        public string FullToken = "";   // 如 =LCD / ++MP1 / +OP2 / &DOC
        public string Description = ""; // 来自 DataModel.Location 的中文结构描述

        public string DisplayText
        {
            get
            {
                string sym = Prefix == "&" ? "" : Prefix;
                string head = string.IsNullOrEmpty(sym) ? Code : (sym + " " + Code);
                if (!string.IsNullOrEmpty(Description))
                {
                    return head + "  (" + Description + ")";
                }
                return head;
            }
        }
    }

    internal class PageItem
    {
        public string FullName = "";        // 如 =LCD++MP1+OP2&SV/4
        public string FunctionId = "";      // =LCD
        public string LocationId = "";      // ++MP1+OP2
        public string DocTypeId = "";       // &SV
        public List<StructureSegmentInfo> Segments = new List<StructureSegmentInfo>();
        public string PageNumber = "";      // 4
        public string Description = "";     // 下流道步进A
        public string PlotFrame = "";       // 图框名
        public string PageTypeName = "";    // 页类型名（多线原理图 / 端子图表 / 模型视图 等）
        public bool IsReportPage = false;   // 是否为报表/总览页
        public bool IsHeavyModelView = false; // 是否为大型 3D 布局/模型视图页（单页图元可达数十万）
        public int SeqNo = 0;               // EPLAN 连续页码 (PAGE_COUNTERPAGENUMBER / 25020)
        public int PickOrderIndex = 0;      // 用户勾选先后序号
        public string FilePath = "";        // 文件夹模式或导出后的本地文件路径
        public bool IsChecked = false;      // 是否勾选导出
        public bool ForceRowBreak = false;  // 手动换行标记
        public double PreviewWidthMm = 420.0;
        public double PreviewHeightMm = 297.0;
        public Image Thumbnail = null;

        public string DisplayLabel
        {
            get
            {
                string shortName = string.IsNullOrEmpty(PageNumber) ? FullName : PageNumber;
                if (!string.IsNullOrEmpty(Description))
                {
                    return shortName + " " + Description;
                }
                return shortName;
            }
        }

        public string GroupKeyFor(RowBreakRule rule)
        {
            if (rule == RowBreakRule.ByFunction) return FunctionId ?? "";
            if (rule == RowBreakRule.ByLocation) return (FunctionId ?? "") + "|" + (LocationId ?? "");
            if (rule == RowBreakRule.ByDocumentType) return (FunctionId ?? "") + "|" + (LocationId ?? "") + "|" + (DocTypeId ?? "");
            return "";
        }

        public string GroupTitleFor(RowBreakRule rule)
        {
            if (rule == RowBreakRule.ByFunction) return string.IsNullOrEmpty(FunctionId) ? "(无高层代号)" : FunctionId;
            if (rule == RowBreakRule.ByLocation)
            {
                string s = (FunctionId + LocationId).Trim();
                return string.IsNullOrEmpty(s) ? "(无位置代号)" : s;
            }
            if (rule == RowBreakRule.ByDocumentType)
            {
                string s = (FunctionId + LocationId + DocTypeId).Trim();
                return string.IsNullOrEmpty(s) ? "(无文档类型)" : s;
            }
            return "";
        }

        public string GroupDescriptionFor(RowBreakRule rule)
        {
            if (Segments == null || Segments.Count == 0) return "";
            if (rule == RowBreakRule.ByFunction)
            {
                return JoinSegmentDescriptions("==", "=");
            }
            if (rule == RowBreakRule.ByLocation)
            {
                string locDesc = JoinSegmentDescriptions("++", "+");
                return !string.IsNullOrEmpty(locDesc) ? locDesc : JoinSegmentDescriptions("==", "=");
            }
            if (rule == RowBreakRule.ByDocumentType)
            {
                string ldDesc = JoinSegmentDescriptions("++", "+", "&");
                return !string.IsNullOrEmpty(ldDesc) ? ldDesc : JoinSegmentDescriptions("==", "=");
            }
            return "";
        }

        private string JoinSegmentDescriptions(params string[] prefixes)
        {
            List<string> parts = new List<string>();
            for (int i = 0; i < Segments.Count; i++)
            {
                StructureSegmentInfo seg = Segments[i];
                if (seg == null || string.IsNullOrEmpty(seg.Description)) continue;
                bool match = false;
                for (int p = 0; p < prefixes.Length; p++)
                {
                    if (seg.Prefix == prefixes[p]) { match = true; break; }
                }
                if (!match) continue;
                string d = seg.Description.Trim();
                if (d.Length == 0) continue;
                bool dup = false;
                for (int k = 0; k < parts.Count; k++)
                {
                    if (string.Equals(parts[k], d, StringComparison.OrdinalIgnoreCase)) { dup = true; break; }
                }
                if (!dup) parts.Add(d);
            }
            return string.Join(" / ", parts.ToArray());
        }

        public static PageItem ParseFromFullName(
            string fullName,
            string description,
            int seqNo,
            string plotFrame,
            Dictionary<string, string> structureDescriptions)
        {
            PageItem item = new PageItem();
            item.FullName = (fullName ?? "").Trim();
            item.Description = (description ?? "").Trim();
            item.SeqNo = seqNo;
            item.PlotFrame = (plotFrame ?? "").Trim();

            string s = item.FullName;
            int slash = s.LastIndexOf('/');
            string prefix = slash >= 0 ? s.Substring(0, slash) : "";
            item.PageNumber = slash >= 0 ? s.Substring(slash + 1).Trim() : s;

            MatchCollection mc = Regex.Matches(prefix, @"(==|=|\+\+|\+|&|#)([^=+\&#]*)");
            StringBuilder fnSb = new StringBuilder();
            StringBuilder locSb = new StringBuilder();
            StringBuilder docSb = new StringBuilder();

            for (int i = 0; i < mc.Count; i++)
            {
                string sym = mc[i].Groups[1].Value;
                string val = mc[i].Groups[2].Value.Trim();
                if (val.Length == 0) continue;

                string token = sym + val;
                StructureSegmentInfo seg = new StructureSegmentInfo();
                seg.Prefix = sym;
                seg.Code = val;
                seg.FullToken = token;
                seg.Description = ResolveDescription(structureDescriptions, sym, val);
                item.Segments.Add(seg);

                if (sym == "==" || sym == "=") fnSb.Append(token);
                else if (sym == "++" || sym == "+") locSb.Append(token);
                else if (sym == "&") docSb.Append(token);
            }

            item.FunctionId = fnSb.ToString();
            item.LocationId = locSb.ToString();
            item.DocTypeId = docSb.ToString();
            return item;
        }

        private static string ResolveDescription(Dictionary<string, string> map, string sym, string code)
        {
            if (map == null || map.Count == 0 || string.IsNullOrEmpty(code)) return "";
            string desc;
            if (map.TryGetValue(sym + code, out desc) && !string.IsNullOrEmpty(desc)) return desc;
            if (sym == "++" && map.TryGetValue("+" + code, out desc) && !string.IsNullOrEmpty(desc)) return desc;
            if (sym == "+" && map.TryGetValue("++" + code, out desc) && !string.IsNullOrEmpty(desc)) return desc;
            if (map.TryGetValue(code, out desc) && !string.IsNullOrEmpty(desc)) return desc;
            return "";
        }
    }

    internal class ExportedPageFile
    {
        public string FilePath = "";
        public int SeqNo = 0;
        public int PickOrderIndex = 0;
        public string FullName = "";
        public string FunctionId = "";
        public string LocationId = "";
        public string DocTypeId = "";
        public string GroupDescription = "";
        public double PreviewWidthMm = 420.0;
        public double PreviewHeightMm = 297.0;
        public bool ForceRowBreak = false;
        public string DisplayTitle = "";
    }

    internal class MergeOptions
    {
        public SourceMode Source = SourceMode.CurrentProject;
        public string ProjectPath = "";
        public List<string> SelectedPages = new List<string>();
        public string ExistingFolder = "";
        public string ExportScheme = "";
        public string ExportLanguage = "";
        public string OutputDirectory = "";
        public string OutputBaseName = "";
        public OutputFormatMode OutputFormat = OutputFormatMode.DwgOnly;
        public string TargetCadVersion = "2018";
        public LayoutMode Layout = LayoutMode.Grid;
        public RowBreakRule BreakRule = RowBreakRule.ByLocation;
        public PageScaleMode ScaleMode = PageScaleMode.A3UniformHeight;
        public int GridColumns = 10;
        public double GapX = 10.0;
        public double GapY = 10.0;
        public SortMode Sort = SortMode.EplanPageNumber;
        public bool UpdateReportsBeforeExport = false;
        public bool EnableThumbnails = true;
        public bool ExplodePageBlocks = false;
        public bool AddPageLabels = false;
        public bool AddStructureLabels = true;
        public bool PurgeAndZoom = true;
        public bool GroupBySubfolder = false;
        public bool KeepSinglePages = false;
        public bool OpenOutputFolder = true;
        public bool ManageSchemeSettings = true;
        public bool SchemeSymbolsAsBlocks = true;
        public bool SchemeFormsAsBlocks = true;
        public bool SchemePlotFramesAsBlocks = true;
        public bool SchemeInvisibleProperties = false;
        public EngineMode Engine = EngineMode.Auto;
        public string AcCoreConsolePath = "";
        public string OdaConverterPath = "";

        // 运行时携带的已排序页面清单（供精确排版、换行标记及文件映射使用）
        public List<PageItem> OrderedPages = new List<PageItem>();

        private static string ConfigPath
        {
            get
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "EplanExportMergeAddIn");
                return Path.Combine(dir, "settings.ini");
            }
        }

        public static MergeOptions Load()
        {
            MergeOptions opt = new MergeOptions();
            try
            {
                string path = ConfigPath;
                if (!File.Exists(path)) return opt;
                string[] lines = File.ReadAllLines(path, Encoding.UTF8);
                for (int i = 0; i < lines.Length; i++)
                {
                    string line = lines[i].Trim();
                    if (line.Length == 0 || line.StartsWith("#")) continue;
                    int eq = line.IndexOf('=');
                    if (eq <= 0) continue;
                    string k = line.Substring(0, eq).Trim();
                    string v = line.Substring(eq + 1).Trim();
                    int iv; double dv; bool bv;

                    if (k == "OutputDirectory")
                    {
                        if (!IsTemporaryOrScratchPath(v)) opt.OutputDirectory = v;
                    }
                    else if (k == "ExportScheme") opt.ExportScheme = v;
                    else if (k == "ExportLanguage") opt.ExportLanguage = v;
                    else if (k == "OutputFormat" && int.TryParse(v, out iv)) opt.OutputFormat = (OutputFormatMode)iv;
                    else if (k == "TargetCadVersion" && v.Length > 0) opt.TargetCadVersion = v;
                    else if (k == "Layout" && int.TryParse(v, out iv)) opt.Layout = (LayoutMode)iv;
                    else if (k == "BreakRule" && int.TryParse(v, out iv)) opt.BreakRule = (RowBreakRule)iv;
                    else if (k == "ScaleMode" && int.TryParse(v, out iv)) opt.ScaleMode = (PageScaleMode)iv;
                    else if (k == "GridColumns" && int.TryParse(v, out iv) && iv > 0) opt.GridColumns = iv;
                    else if (k == "GapX" && double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out dv)) opt.GapX = dv;
                    else if (k == "GapY" && double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out dv)) opt.GapY = dv;
                    else if (k == "Sort" && int.TryParse(v, out iv)) opt.Sort = (SortMode)iv;
                    else if (k == "UpdateReportsBeforeExport" && bool.TryParse(v, out bv)) opt.UpdateReportsBeforeExport = bv;
                    else if (k == "EnableThumbnails" && bool.TryParse(v, out bv)) opt.EnableThumbnails = bv;
                    else if (k == "ExplodePageBlocks" && bool.TryParse(v, out bv)) opt.ExplodePageBlocks = bv;
                    else if (k == "AddPageLabels" && bool.TryParse(v, out bv)) opt.AddPageLabels = bv;
                    else if (k == "AddStructureLabels" && bool.TryParse(v, out bv)) opt.AddStructureLabels = bv;
                    else if (k == "PurgeAndZoom" && bool.TryParse(v, out bv)) opt.PurgeAndZoom = bv;
                    else if (k == "GroupBySubfolder" && bool.TryParse(v, out bv)) opt.GroupBySubfolder = bv;
                    else if (k == "KeepSinglePages" && bool.TryParse(v, out bv)) opt.KeepSinglePages = bv;
                    else if (k == "OpenOutputFolder" && bool.TryParse(v, out bv)) opt.OpenOutputFolder = bv;
                    else if (k == "ManageSchemeSettings" && bool.TryParse(v, out bv)) opt.ManageSchemeSettings = bv;
                    else if (k == "SchemeSymbolsAsBlocks" && bool.TryParse(v, out bv)) opt.SchemeSymbolsAsBlocks = bv;
                    else if (k == "SchemeFormsAsBlocks" && bool.TryParse(v, out bv)) opt.SchemeFormsAsBlocks = bv;
                    else if (k == "SchemePlotFramesAsBlocks" && bool.TryParse(v, out bv)) opt.SchemePlotFramesAsBlocks = bv;
                    else if (k == "SchemeInvisibleProperties" && bool.TryParse(v, out bv)) opt.SchemeInvisibleProperties = bv;
                    else if (k == "Engine" && int.TryParse(v, out iv)) opt.Engine = (EngineMode)iv;
                    else if (k == "AcCoreConsolePath") opt.AcCoreConsolePath = v;
                    else if (k == "OdaConverterPath") opt.OdaConverterPath = v;
                }
            }
            catch { }
            return opt;
        }

        public static bool IsTemporaryOrScratchPath(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return true;
            string p = path.Replace('/', '\\');
            return p.IndexOf(@"\.gemini\", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   p.IndexOf(@"\scratch\", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   p.IndexOf(@"\Temp\", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        public void Save()
        {
            try
            {
                string path = ConfigPath;
                string dir = Path.GetDirectoryName(path);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("OutputDirectory=" + (OutputDirectory ?? ""));
                sb.AppendLine("ExportScheme=" + (ExportScheme ?? ""));
                sb.AppendLine("ExportLanguage=" + (ExportLanguage ?? ""));
                sb.AppendLine("OutputFormat=" + ((int)OutputFormat).ToString(CultureInfo.InvariantCulture));
                sb.AppendLine("TargetCadVersion=" + (TargetCadVersion ?? "2018"));
                sb.AppendLine("Layout=" + ((int)Layout).ToString(CultureInfo.InvariantCulture));
                sb.AppendLine("BreakRule=" + ((int)BreakRule).ToString(CultureInfo.InvariantCulture));
                sb.AppendLine("ScaleMode=" + ((int)ScaleMode).ToString(CultureInfo.InvariantCulture));
                sb.AppendLine("GridColumns=" + GridColumns.ToString(CultureInfo.InvariantCulture));
                sb.AppendLine("GapX=" + GapX.ToString("0.###", CultureInfo.InvariantCulture));
                sb.AppendLine("GapY=" + GapY.ToString("0.###", CultureInfo.InvariantCulture));
                sb.AppendLine("Sort=" + ((int)Sort).ToString(CultureInfo.InvariantCulture));
                sb.AppendLine("UpdateReportsBeforeExport=" + UpdateReportsBeforeExport.ToString());
                sb.AppendLine("EnableThumbnails=" + EnableThumbnails.ToString());
                sb.AppendLine("ExplodePageBlocks=" + ExplodePageBlocks.ToString());
                sb.AppendLine("AddPageLabels=" + AddPageLabels.ToString());
                sb.AppendLine("AddStructureLabels=" + AddStructureLabels.ToString());
                sb.AppendLine("PurgeAndZoom=" + PurgeAndZoom.ToString());
                sb.AppendLine("GroupBySubfolder=" + GroupBySubfolder.ToString());
                sb.AppendLine("KeepSinglePages=" + KeepSinglePages.ToString());
                sb.AppendLine("OpenOutputFolder=" + OpenOutputFolder.ToString());
                sb.AppendLine("ManageSchemeSettings=" + ManageSchemeSettings.ToString());
                sb.AppendLine("SchemeSymbolsAsBlocks=" + SchemeSymbolsAsBlocks.ToString());
                sb.AppendLine("SchemeFormsAsBlocks=" + SchemeFormsAsBlocks.ToString());
                sb.AppendLine("SchemePlotFramesAsBlocks=" + SchemePlotFramesAsBlocks.ToString());
                sb.AppendLine("SchemeInvisibleProperties=" + SchemeInvisibleProperties.ToString());
                sb.AppendLine("Engine=" + ((int)Engine).ToString(CultureInfo.InvariantCulture));
                sb.AppendLine("AcCoreConsolePath=" + (AcCoreConsolePath ?? ""));
                sb.AppendLine("OdaConverterPath=" + (OdaConverterPath ?? ""));
                File.WriteAllText(path, sb.ToString(), new UTF8Encoding(false));
            }
            catch { }
        }
    }
}
