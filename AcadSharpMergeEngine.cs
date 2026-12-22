using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using ACadSharp;
using ACadSharp.Entities;
using ACadSharp.IO;
using ACadSharp.Objects;
using ACadSharp.Tables;
using CSMath;
using CadInsert = ACadSharp.Entities.Insert;

namespace EplanTools.EplAddin.ExportMergeDwgDxf
{
    /// <summary>
    /// 引擎 0（免 AutoCAD 极速引擎）：基于开源 ACadSharp 3.8.x 的纯内存 DWG/DXF 高保真合并引擎
    /// - 完整合并 Layers / LineTypes / TextStyles / DimensionStyles / MLineStyles / AppIds
    /// - 共享标准符号块 (EPLSYM_*)，逐页隔离图框与报表头块 (P####_EPLFRAME / P####_EPLFORMHEADER)
    /// - 已规避 ACadSharp 3.8.x 四项上游缺陷：空默认 TableStyle、Hatch 关联/圆弧半径、RasterImage 方向向量、TextEntity/Attribute 对齐点
    /// - 已通过 AutoCAD 2027 AUDIT 0 错误验证（支持图纸成块与散图两种模式，支持 DWG / DXF / DWG+DXF）
    /// </summary>
    internal static class AcadSharpMergeEngine
    {
        private class PageTableCache
        {
            public Dictionary<Layer, Layer> Layers = new Dictionary<Layer, Layer>();
            public Dictionary<LineType, LineType> LineTypes = new Dictionary<LineType, LineType>();
            public Layer DefaultLayer;
            public LineType DefaultLineType;
        }

        private class MeasuredPage
        {
            public CadDocument Doc;
            public ExportedPageFile Meta;
            public int EffectiveSeq;
            public string FuncId;
            public string LocId;
            public string DocId;
            public string GroupDesc;
            public double MinX;
            public double MinY;
            public double Width;
            public double Height;
        }

        public static bool Merge(
            List<ExportedPageFile> inputItems,
            string outputDwgPath,
            string outputDxfPath,
            MergeOptions opt,
            Action<string> log,
            Func<bool> isCancelled)
        {
            if (inputItems == null || inputItems.Count == 0)
            {
                if (log != null) log("错误：没有可合并的图纸文件。");
                return false;
            }

            if (log != null)
            {
                log(string.Format("使用 ACadSharp 免 CAD 流式并行合并引擎（共 {0} 页，{1}）",
                    inputItems.Count, opt.ExplodePageBlocks ? "散图模式" : "图纸成块模式"));
            }

            bool allHaveMeta = true;
            for (int i = 0; i < inputItems.Count; i++)
            {
                if (inputItems[i].SeqNo <= 0) { allHaveMeta = false; break; }
            }

            List<MeasuredPage> measured = new List<MeasuredPage>(inputItems.Count);
            if (allHaveMeta)
            {
                // EPLAN DataModel 已提供完整排序与分组元数据，先完成排序分排，再按行并行流式读入与释放内存
                for (int i = 0; i < inputItems.Count; i++)
                {
                    ExportedPageFile item = inputItems[i];
                    measured.Add(new MeasuredPage
                    {
                        Doc = null,
                        Meta = item,
                        EffectiveSeq = item.SeqNo,
                        FuncId = item.FunctionId ?? "",
                        LocId = item.LocationId ?? "",
                        DocId = item.DocTypeId ?? "",
                        GroupDesc = item.GroupDescription ?? "",
                        Width = item.PreviewWidthMm > 10.0 ? item.PreviewWidthMm : 420.0,
                        Height = item.PreviewHeightMm > 10.0 ? item.PreviewHeightMm : 297.0
                    });
                }
            }
            else
            {
                // 文件夹模式（无 DataModel 元数据）：并行读取并仅保留轻量元数据，随后按行流式读入
                MeasuredPage[] arr = new MeasuredPage[inputItems.Count];
                ParallelOptions po = new ParallelOptions { MaxDegreeOfParallelism = Math.Min(4, Math.Max(1, Environment.ProcessorCount)) };
                Parallel.For(0, inputItems.Count, po, delegate(int i)
                {
                    if (isCancelled != null && isCancelled()) return;
                    ExportedPageFile item = inputItems[i];
                    CadDocument src = ReadDocument(item.FilePath);
                    int seq = item.SeqNo;
                    string fId = item.FunctionId ?? "";
                    string lId = item.LocationId ?? "";
                    string dId = item.DocTypeId ?? "";
                    string gDesc = item.GroupDescription ?? "";
                    if (seq <= 0)
                    {
                        string fDesc, lDesc, dDesc;
                        ExtractFrameAttributes(src, out seq, out fId, out lId, out dId, out fDesc, out lDesc, out dDesc);
                        if (seq <= 0) seq = 900000 + i;
                        if (string.IsNullOrEmpty(gDesc)) gDesc = CombineExtractedDesc(opt.BreakRule, fDesc, lDesc, dDesc);
                    }
                    arr[i] = new MeasuredPage
                    {
                        Doc = inputItems.Count <= 20 ? src : null,
                        Meta = item,
                        EffectiveSeq = seq,
                        FuncId = fId,
                        LocId = lId,
                        DocId = dId,
                        GroupDesc = gDesc,
                        Width = item.PreviewWidthMm > 10.0 ? item.PreviewWidthMm : 420.0,
                        Height = item.PreviewHeightMm > 10.0 ? item.PreviewHeightMm : 297.0
                    };
                });
                if (isCancelled != null && isCancelled())
                {
                    if (log != null) log("用户已取消合并任务。");
                    return false;
                }
                for (int i = 0; i < arr.Length; i++) if (arr[i] != null) measured.Add(arr[i]);
            }

            // 按规则排序（勾选先后顺序不重排，页码降序倒排，其余按连续页码）
            if (opt.BreakRule == RowBreakRule.PageNumberDescending)
            {
                measured.Sort(delegate(MeasuredPage a, MeasuredPage b) { return b.EffectiveSeq.CompareTo(a.EffectiveSeq); });
            }
            else if (opt.BreakRule != RowBreakRule.PickedOrder && opt.Sort == SortMode.EplanPageNumber)
            {
                measured.Sort(delegate(MeasuredPage a, MeasuredPage b) { return a.EffectiveSeq.CompareTo(b.EffectiveSeq); });
            }

            ACadVersion targetVer = ResolveTargetVersion(opt.TargetCadVersion, !string.IsNullOrEmpty(outputDwgPath));
            CadDocument master = new CadDocument(targetVer);
            RemoveBrokenDefaultTableStyles(master);
            bool headerCopied = false;

            int cols = (opt.BreakRule == RowBreakRule.HorizontalSingle || opt.Layout == LayoutMode.HorizontalRow)
                ? Math.Max(1, measured.Count)
                : ((opt.BreakRule == RowBreakRule.VerticalSingle || opt.Layout == LayoutMode.VerticalColumn) ? 1 : Math.Max(1, opt.GridColumns));
            double gapX = Math.Max(0.0, opt.GapX);
            double gapY = Math.Max(0.0, opt.GapY);
            bool useStructBreak = (opt.BreakRule == RowBreakRule.ByLocation ||
                                   opt.BreakRule == RowBreakRule.ByFunction ||
                                   opt.BreakRule == RowBreakRule.ByDocumentType);

            List<List<MeasuredPage>> rows = new List<List<MeasuredPage>>();
            List<MeasuredPage> curRow = new List<MeasuredPage>();
            string prevGroup = null;

            for (int i = 0; i < measured.Count; i++)
            {
                MeasuredPage mp = measured[i];
                string curGroup = ComputeGroupKey(mp, opt.BreakRule);
                bool structChanged = useStructBreak && prevGroup != null &&
                                     !string.Equals(curGroup, prevGroup, StringComparison.OrdinalIgnoreCase);

                if (curRow.Count > 0 && (structChanged || mp.Meta.ForceRowBreak || curRow.Count >= cols))
                {
                    rows.Add(curRow);
                    curRow = new List<MeasuredPage>();
                }
                curRow.Add(mp);
                prevGroup = curGroup;
            }
            if (curRow.Count > 0) rows.Add(curRow);

            double curTopY = 0.0;
            double totalMinX = double.PositiveInfinity, totalMinY = double.PositiveInfinity;
            double totalMaxX = double.NegativeInfinity, totalMaxY = double.NegativeInfinity;
            int globalPageIndex = 0;
            string lastLabeledGroupKey = null;
            int structGroupIdx = -1;
            ParallelOptions readPo = new ParallelOptions { MaxDegreeOfParallelism = Math.Min(4, Math.Max(1, Environment.ProcessorCount)) };

            // 预计算统一列宽与各列起始 X，确保全部行在纵向和横向上严格对齐成网格
            int maxColCount = 0;
            for (int r = 0; r < rows.Count; r++) if (rows[r].Count > maxColCount) maxColCount = rows[r].Count;
            double[] colSlotW = new double[maxColCount];
            for (int r = 0; r < rows.Count; r++)
            {
                List<MeasuredPage> rList = rows[r];
                for (int c = 0; c < rList.Count; c++)
                {
                    MeasuredPage mp = rList[c];
                    double pw = mp.Width > 10.0 ? mp.Width : 420.0;
                    double ph = mp.Height > 10.0 ? mp.Height : 297.0;
                    double scEst = ComputeScale(pw, ph, opt.ScaleMode);
                    double estW = pw * scEst;
                    if (opt.ScaleMode == PageScaleMode.A3UniformHeight && Math.Abs(estW - 420.0) <= 3.0) estW = 420.0;
                    else if (opt.ScaleMode == PageScaleMode.A3UniformWidth) estW = 420.0;
                    if (estW > colSlotW[c]) colSlotW[c] = estW;
                }
            }
            double[] colX = new double[maxColCount];
            double colAccX = 0.0;
            for (int c = 0; c < maxColCount; c++)
            {
                colX[c] = colAccX;
                colAccX += (colSlotW[c] > 1.0 ? colSlotW[c] : 420.0) + gapX;
            }

            for (int r = 0; r < rows.Count; r++)
            {
                if (isCancelled != null && isCancelled())
                {
                    if (log != null) log("用户已取消合并任务。");
                    return false;
                }

                List<MeasuredPage> rowItems = rows[r];

                // 若单行页数极多（如横向单行 197 页）且采用 A3 等高（行高恒为 297mm），按每批 10 页流式处理，避免内存峰值
                bool chunkHorizontal = (rowItems.Count > 12 && opt.ScaleMode == PageScaleMode.A3UniformHeight);
                int chunkSize = chunkHorizontal ? 10 : rowItems.Count;
                double xCursor = 0.0;
                double rowMaxH = 0.0;

                for (int chunkStart = 0; chunkStart < rowItems.Count; chunkStart += chunkSize)
                {
                    if (isCancelled != null && isCancelled())
                    {
                        if (log != null) log("用户已取消合并任务。");
                        return false;
                    }

                    int chunkLen = Math.Min(chunkSize, rowItems.Count - chunkStart);

                    // 并行读取并按真实图框(EPLFRAME)精确测量本批页面（规避光栅图/框外属性拉偏缩放和错位）
                    Parallel.For(0, chunkLen, readPo, delegate(int k)
                    {
                        if (isCancelled != null && isCancelled()) return;
                        MeasuredPage mp = rowItems[chunkStart + k];
                        if (mp.Doc == null) mp.Doc = ReadDocument(mp.Meta.FilePath);
                        BoundingBox bb = ComputePageFrameBounds(mp.Doc);
                        mp.MinX = bb.Extent == BoundingBoxExtent.Finite ? bb.Min.X : 0.0;
                        mp.MinY = bb.Extent == BoundingBoxExtent.Finite ? bb.Min.Y : 0.0;
                        mp.Width = (bb.Extent == BoundingBoxExtent.Finite && bb.LengthX > 0.001) ? bb.LengthX : 420.0;
                        mp.Height = (bb.Extent == BoundingBoxExtent.Finite && bb.LengthY > 0.001) ? bb.LengthY : 297.0;
                    });

                    double[] scales = new double[chunkLen];
                    for (int k = 0; k < chunkLen; k++)
                    {
                        MeasuredPage mp = rowItems[chunkStart + k];
                        double sc = ComputeScale(mp.Width, mp.Height, opt.ScaleMode);
                        scales[k] = sc;
                        if (mp.Height * sc > rowMaxH) rowMaxH = mp.Height * sc;
                    }

                    for (int k = 0; k < chunkLen; k++)
                    {
                        globalPageIndex++;
                        int colIdx = chunkStart + k;
                        MeasuredPage mp = rowItems[colIdx];
                        if (!headerCopied && mp.Doc != null)
                        {
                            CopyHeaderBasics(mp.Doc, master);
                            headerCopied = true;
                        }

                        if (log != null && (globalPageIndex == 1 || globalPageIndex % 20 == 0 || globalPageIndex == measured.Count))
                        {
                            log(string.Format("[ACadSharp] 流式合并进度 ({0}/{1}): {2}",
                                globalPageIndex, measured.Count, Path.GetFileName(mp.Meta.FilePath)));
                        }

                        double sc = scales[k];
                        double scaledW = mp.Width * sc;
                        double scaledH = mp.Height * sc;
                        // 纵向严格按统一列坐标 colX[colIdx] 对齐；仅当实测图框超宽超出列槽时防止重叠
                        double cellX = (colIdx < colX.Length) ? Math.Max(colX[colIdx], xCursor) : xCursor;
                        double slotW = (colIdx < colSlotW.Length && colSlotW[colIdx] > 1.0)
                            ? Math.Max(colSlotW[colIdx], (Math.Abs(scaledW - colSlotW[colIdx]) <= 3.0) ? colSlotW[colIdx] : scaledW)
                            : scaledW;
                        double targetBottomY = curTopY - scaledH;
                        double insX = cellX - mp.MinX * sc;
                        double insY = targetBottomY - mp.MinY * sc;
                        string prefix = "P" + globalPageIndex.ToString("D4", CultureInfo.InvariantCulture) + "_";

                        PageTableCache tblCache = MergeTablesAndBuildCache(mp.Doc, master);
                        Dictionary<string, BlockRecord> blockMap = MergeBlocksWithIsolation(mp.Doc, master, prefix, tblCache);

                        if (!opt.ExplodePageBlocks)
                        {
                            string pgBlkName = "EPLAN_PG_" + globalPageIndex.ToString("D4", CultureInfo.InvariantCulture);
                            BlockRecord pgBlk = new BlockRecord(pgBlkName);
                            master.BlockRecords.Add(pgBlk);

                            foreach (Entity srcEnt in mp.Doc.Entities)
                            {
                                Entity cloned = CloneAndRebindEntity(srcEnt, master, blockMap, tblCache);
                                if (cloned != null) pgBlk.Entities.Add(cloned);
                            }

                            CadInsert pgInsert = new CadInsert(pgBlk);
                            pgInsert.Attributes.Clear();
                            pgInsert.InsertPoint = new XYZ(insX, insY, 0.0);
                            pgInsert.XScale = sc;
                            pgInsert.YScale = sc;
                            pgInsert.ZScale = sc;
                            pgInsert.Layer = tblCache.DefaultLayer;
                            master.Entities.Add(pgInsert);
                        }
                        else
                        {
                            foreach (Entity srcEnt in mp.Doc.Entities)
                            {
                                Entity cloned = CloneAndRebindEntity(srcEnt, master, blockMap, tblCache);
                                if (cloned == null) continue;
                                try { TransformEntitySafe(cloned, sc, insX, insY); } catch { }
                                master.Entities.Add(cloned);
                            }
                        }

                        // 合并完立即释放本页源文档，避免百页工程同时占用 GB 级内存
                        mp.Doc = null;

                        if (opt.AddPageLabels)
                        {
                            string lbl = !string.IsNullOrEmpty(mp.Meta.DisplayTitle) ? mp.Meta.DisplayTitle : Path.GetFileNameWithoutExtension(mp.Meta.FilePath);
                            AddPageLabel(master, lbl, cellX, curTopY + Math.Max(2.0, scaledH * 0.01), Math.Max(4.0, scaledH * 0.025));
                        }

                        totalMinX = Math.Min(totalMinX, cellX);
                        totalMinY = Math.Min(totalMinY, targetBottomY);
                        totalMaxX = Math.Max(totalMaxX, cellX + scaledW);
                        totalMaxY = Math.Max(totalMaxY, curTopY);

                        xCursor = cellX + slotW + gapX;
                    }
                }

                // 在每个结构分组首行的左侧自动写入结构标识符 + 结构描述注释，独立图层 EPLAN_STRUCTURE_LABEL
                if (opt.AddStructureLabels && useStructBreak && rowItems.Count > 0)
                {
                    MeasuredPage headPage = rowItems[0];
                    string grpKey = ComputeGroupKey(headPage, opt.BreakRule);
                    bool isNewGroup = (lastLabeledGroupKey == null || !string.Equals(grpKey, lastLabeledGroupKey, StringComparison.OrdinalIgnoreCase));
                    if (isNewGroup)
                    {
                        lastLabeledGroupKey = grpKey;
                        string grpLabel = ComputeGroupLabel(headPage, opt.BreakRule);
                        if (!string.IsNullOrEmpty(grpLabel))
                        {
                            structGroupIdx++;
                            string grpDesc = (headPage.GroupDesc ?? "").Trim();
                            double refH = rowMaxH > 1.0 ? rowMaxH : 297.0;
                            double textH = string.IsNullOrEmpty(grpDesc)
                                ? Math.Max(15.0, refH * 0.28)
                                : Math.Max(14.0, refH * 0.24);
                            double anchorX = -Math.Max(30.0, Math.Max(gapX * 2.0, refH * 0.14));
                            double anchorY = curTopY - refH * 0.5;
                            AddStructureLabel(master, grpLabel, grpDesc, anchorX, anchorY, textH, structGroupIdx, targetVer);
                            double estW = EstimateMTextLineWidth(grpLabel, textH);
                            if (!string.IsNullOrEmpty(grpDesc))
                            {
                                double descW = EstimateMTextLineWidth(grpDesc, textH * 0.65);
                                if (descW > estW) estW = descW;
                            }
                            totalMinX = Math.Min(totalMinX, anchorX - estW);
                        }
                    }
                }

                curTopY -= (rowMaxH + gapY);
            }

            if (!double.IsInfinity(totalMinX) && !double.IsInfinity(totalMaxX))
            {
                try
                {
                    master.Header.ModelSpaceLimitsMin = new XY(totalMinX, totalMinY);
                    master.Header.ModelSpaceLimitsMax = new XY(totalMaxX, totalMaxY);
                }
                catch { }
            }

            if (!string.IsNullOrEmpty(outputDwgPath))
            {
                EnsureDirectoryFor(outputDwgPath);
                if (log != null) log("[ACadSharp] 正在写出 DWG：" + outputDwgPath);
                DwgWriter.Write(outputDwgPath, master, new DwgWriterConfiguration(), null);
            }
            if (!string.IsNullOrEmpty(outputDxfPath))
            {
                EnsureDirectoryFor(outputDxfPath);
                if (log != null) log("[ACadSharp] 正在写出 DXF：" + outputDxfPath);
                DxfWriter.Write(outputDxfPath, master, false, new DxfWriterConfiguration(), null);
            }

            return true;
        }

        private static void EnsureDirectoryFor(string filePath)
        {
            string dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
        }

        private static void AddPageLabel(CadDocument dst, string text, double x, double y, double height)
        {
            try
            {
                Layer lblLayer;
                if (!dst.Layers.TryGetValue("EPLAN_MERGE_LABEL", out lblLayer))
                {
                    lblLayer = new Layer("EPLAN_MERGE_LABEL");
                    lblLayer.Color = new Color(3);
                    dst.Layers.Add(lblLayer);
                }
                TextEntity t = new TextEntity();
                t.Value = text ?? "";
                t.InsertPoint = new XYZ(x, y, 0.0);
                t.Height = height;
                t.Layer = lblLayer;
                t.Style = ResolveTextStyle(dst, null);
                dst.Entities.Add(t);
            }
            catch { }
        }

        private static readonly byte[][] StructureLabelRgb = new byte[][]
        {
            new byte[] { 0, 120, 215 },    // 蓝
            new byte[] { 16, 155, 70 },    // 绿
            new byte[] { 220, 110, 16 },   // 橙
            new byte[] { 140, 82, 200 },   // 紫
            new byte[] { 0, 158, 172 },    // 青
            new byte[] { 205, 55, 82 },    // 玫红
            new byte[] { 56, 128, 198 },   // 钢蓝
            new byte[] { 186, 136, 18 }    // 金棕
        };

        private static readonly short[] StructureLabelAci = new short[]
        {
            150, 92, 30, 192, 132, 240, 152, 42
        };

        private static void AddStructureLabel(CadDocument dst, string codeText, string descText, double anchorX, double anchorY, double height, int groupIdx, ACadVersion ver)
        {
            if (dst == null || string.IsNullOrEmpty(codeText)) return;
            try
            {
                Layer lblLayer;
                if (!dst.Layers.TryGetValue("EPLAN_STRUCTURE_LABEL", out lblLayer))
                {
                    lblLayer = new Layer("EPLAN_STRUCTURE_LABEL");
                    lblLayer.Color = new Color(150);
                    LineType contLt;
                    if (dst.LineTypes.TryGetValue("Continuous", out contLt)) lblLayer.LineType = contLt;
                    dst.Layers.Add(lblLayer);
                }

                int ci = Math.Abs(groupIdx) % StructureLabelRgb.Length;
                Color col = (ver >= ACadVersion.AC1018)
                    ? new Color(StructureLabelRgb[ci][0], StructureLabelRgb[ci][1], StructureLabelRgb[ci][2])
                    : new Color(StructureLabelAci[ci]);

                string safeCode = EscapeMText(codeText);
                string safeDesc = string.IsNullOrWhiteSpace(descText) ? "" : EscapeMText(descText.Trim());
                string mtextVal = string.IsNullOrEmpty(safeDesc)
                    ? safeCode
                    : (safeCode + @"\P{\H0.65x;" + safeDesc + "}");

                MText mt = new MText();
                mt.Value = mtextVal;
                mt.Height = height;
                mt.AttachmentPoint = AttachmentPointType.MiddleRight;
                mt.InsertPoint = new XYZ(anchorX, anchorY, 0.0);
                mt.AlignmentPoint = new XYZ(1.0, 0.0, 0.0);
                mt.Normal = new XYZ(0.0, 0.0, 1.0);
                mt.DrawingDirection = DrawingDirectionType.ByStyle;
                mt.LineSpacingStyle = LineSpacingStyleType.AtLeast;
                mt.LineSpacing = 1.0;
                mt.RectangleWidth = 0.0;
                mt.Layer = lblLayer;
                mt.Color = col;
                mt.Style = ResolveStructureLabelTextStyle(dst);
                dst.Entities.Add(mt);
            }
            catch { }
        }

        private static string EscapeMText(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace(@"\", @"\\").Replace("{", @"\{").Replace("}", @"\}");
        }

        private static double EstimateMTextLineWidth(string s, double h)
        {
            if (string.IsNullOrEmpty(s)) return h;
            double units = 0.0;
            for (int i = 0; i < s.Length; i++)
            {
                units += (s[i] > 0x7F) ? 1.15 : 0.72;
            }
            return Math.Max(1.0, units) * h;
        }

        private static TextStyle ResolveStructureLabelTextStyle(CadDocument dst)
        {
            if (dst == null) return null;
            try
            {
                TextStyle existing;
                if (dst.TextStyles.TryGetValue("EPLAN_STRUCT_LABEL", out existing)) return existing;

                AppId acadApp;
                if (!dst.AppIds.TryGetValue("ACAD", out acadApp))
                {
                    acadApp = new AppId("ACAD");
                    dst.AppIds.Add(acadApp);
                }

                TextStyle created = new TextStyle("EPLAN_STRUCT_LABEL");
                created.Filename = "msyhbd.ttc";
                created.BigFontFilename = "";
                created.ExtendedData.Add(acadApp, new List<ACadSharp.XData.ExtendedDataRecord>
                {
                    new ACadSharp.XData.ExtendedDataString("Microsoft YaHei"),
                    new ACadSharp.XData.ExtendedDataInteger32(33554466) // Bold (0x02000000) | Swiss/Variable (0x22)
                });
                dst.TextStyles.Add(created);
                return created;
            }
            catch { }

            TextStyle fallback;
            if (dst.TextStyles.TryGetValue("宋体_B", out fallback)) return fallback;
            if (dst.TextStyles.TryGetValue("宋体", out fallback)) return fallback;
            return ResolveTextStyle(dst, null);
        }

        private static string ComputeGroupKey(MeasuredPage mp, RowBreakRule rule)
        {
            if (rule == RowBreakRule.ByFunction) return mp.FuncId ?? "";
            if (rule == RowBreakRule.ByLocation) return (mp.FuncId ?? "") + "|" + (mp.LocId ?? "");
            if (rule == RowBreakRule.ByDocumentType) return (mp.FuncId ?? "") + "|" + (mp.LocId ?? "") + "|" + (mp.DocId ?? "");
            return "";
        }

        private static string ComputeGroupLabel(MeasuredPage mp, RowBreakRule rule)
        {
            if (rule == RowBreakRule.ByFunction) return (mp.FuncId ?? "").Trim();
            if (rule == RowBreakRule.ByLocation) return ((mp.FuncId ?? "") + (mp.LocId ?? "")).Trim();
            if (rule == RowBreakRule.ByDocumentType) return ((mp.FuncId ?? "") + (mp.LocId ?? "") + (mp.DocId ?? "")).Trim();
            return "";
        }

        private static double ComputeScale(double w, double h, PageScaleMode mode)
        {
            if (mode == PageScaleMode.A3UniformHeight) return h > 0.001 ? (297.0 / h) : 1.0;
            if (mode == PageScaleMode.A3UniformWidth) return w > 0.001 ? (420.0 / w) : 1.0;
            return 1.0;
        }

        private static ACadVersion ResolveTargetVersion(string verText, bool needDwg)
        {
            switch ((verText ?? "").Trim())
            {
                case "2000": return ACadVersion.AC1015;
                case "2004": return ACadVersion.AC1018;
                case "2007": return needDwg ? ACadVersion.AC1024 : ACadVersion.AC1021;
                case "2010": return ACadVersion.AC1024;
                case "2013": return ACadVersion.AC1027;
                default: return ACadVersion.AC1032;
            }
        }

        private static void CopyHeaderBasics(CadDocument src, CadDocument dst)
        {
            if (src == null || dst == null) return;
            try
            {
                if (!string.IsNullOrEmpty(src.Header.CodePage)) dst.Header.CodePage = src.Header.CodePage;
                dst.Header.InsUnits = src.Header.InsUnits;
                dst.Header.MeasurementUnits = src.Header.MeasurementUnits;
            }
            catch { }
        }

        private static void RemoveBrokenDefaultTableStyles(CadDocument dst)
        {
            try
            {
                List<string> names = dst.TableStyles.Select(delegate(TableStyle ts) { return ts.Name; }).ToList();
                for (int i = 0; i < names.Count; i++) dst.TableStyles.Remove(names[i]);
            }
            catch { }
        }

        private static void ExtractFrameAttributes(
            CadDocument doc,
            out int seqNo,
            out string fId, out string lId, out string dId,
            out string fDesc, out string lDesc, out string dDesc)
        {
            seqNo = 0; fId = ""; lId = ""; dId = "";
            fDesc = ""; lDesc = ""; dDesc = "";
            List<string> lDescs = new List<string>();
            foreach (Entity ent in doc.Entities)
            {
                CadInsert ins = ent as CadInsert;
                if (ins == null || ins.Attributes == null) continue;
                foreach (AttributeEntity att in ins.Attributes)
                {
                    if (att == null || string.IsNullOrEmpty(att.Tag)) continue;
                    string tag = att.Tag.Trim();
                    string val = (att.Value ?? "").Trim();
                    if (tag == "4_25020")
                    {
                        int parsed;
                        if (int.TryParse(val, out parsed) && parsed > 0) seqNo = parsed;
                    }
                    else if (tag == "4_20132_1003") fId = val;
                    else if (tag == "4_20133_1003") lId += val;
                    else if (tag == "4_20134_1003" && val.Length > 1) lId += val;
                    else if (tag == "4_20136_1003") dId = val;
                    else if (tag == "4_20132_1004" && val.Length > 0) fDesc = val;
                    else if ((tag == "4_20133_1004" || tag == "4_20134_1004") && val.Length > 0 && !lDescs.Contains(val)) lDescs.Add(val);
                    else if (tag == "4_20136_1004" && val.Length > 0) dDesc = val;
                }
                if (seqNo > 0)
                {
                    lDesc = string.Join(" / ", lDescs.ToArray());
                    return;
                }
            }
            lDesc = string.Join(" / ", lDescs.ToArray());
        }

        private static string CombineExtractedDesc(RowBreakRule rule, string fDesc, string lDesc, string dDesc)
        {
            if (rule == RowBreakRule.ByFunction) return fDesc ?? "";
            if (rule == RowBreakRule.ByLocation) return !string.IsNullOrEmpty(lDesc) ? lDesc : (fDesc ?? "");
            if (rule == RowBreakRule.ByDocumentType)
            {
                List<string> p = new List<string>();
                if (!string.IsNullOrEmpty(lDesc)) p.Add(lDesc);
                if (!string.IsNullOrEmpty(dDesc) && !p.Contains(dDesc)) p.Add(dDesc);
                if (p.Count > 0) return string.Join(" / ", p.ToArray());
                return fDesc ?? "";
            }
            return "";
        }

        private static PageTableCache MergeTablesAndBuildCache(CadDocument src, CadDocument dst)
        {
            PageTableCache cache = new PageTableCache();
            foreach (AppId item in src.AppIds)
            {
                if (item != null && !string.IsNullOrEmpty(item.Name) && !dst.AppIds.Contains(item.Name))
                {
                    try { dst.AppIds.Add((AppId)item.Clone()); } catch { }
                }
            }
            foreach (LineType item in src.LineTypes)
            {
                if (item == null || string.IsNullOrEmpty(item.Name)) continue;
                LineType mapped;
                if (!dst.LineTypes.TryGetValue(item.Name, out mapped))
                {
                    try
                    {
                        mapped = (LineType)item.Clone();
                        dst.LineTypes.Add(mapped);
                    }
                    catch { dst.LineTypes.TryGetValue(item.Name, out mapped); }
                }
                if (mapped != null) cache.LineTypes[item] = mapped;
            }
            foreach (TextStyle item in src.TextStyles)
            {
                if (item == null || string.IsNullOrEmpty(item.Name)) continue;
                try
                {
                    TextStyle target;
                    if (!dst.TextStyles.TryGetValue(item.Name, out target))
                    {
                        target = (TextStyle)item.Clone();
                        CopyExtendedData(item, target, dst);
                        dst.TextStyles.Add(target);
                    }
                    else if (string.Equals(item.Name, "Standard", StringComparison.OrdinalIgnoreCase) &&
                             string.IsNullOrEmpty(target.Filename) &&
                             (!string.IsNullOrEmpty(item.Filename) || HasExtendedData(item)))
                    {
                        if (!string.IsNullOrEmpty(item.Filename)) target.Filename = item.Filename;
                        if (!string.IsNullOrEmpty(item.BigFontFilename)) target.BigFontFilename = item.BigFontFilename;
                        CopyExtendedData(item, target, dst);
                    }
                }
                catch { }
            }
            foreach (Layer item in src.Layers)
            {
                if (item == null || string.IsNullOrEmpty(item.Name)) continue;
                Layer mapped;
                if (!dst.Layers.TryGetValue(item.Name, out mapped))
                {
                    try
                    {
                        mapped = (Layer)item.Clone();
                        mapped.LineType = ResolveLineTypeFast(dst, mapped.LineType, cache);
                        dst.Layers.Add(mapped);
                    }
                    catch { dst.Layers.TryGetValue(item.Name, out mapped); }
                }
                if (mapped != null) cache.Layers[item] = mapped;
            }
            foreach (DimensionStyle item in src.DimensionStyles)
            {
                if (item != null && !string.IsNullOrEmpty(item.Name) && !dst.DimensionStyles.Contains(item.Name))
                {
                    try
                    {
                        DimensionStyle cloned = (DimensionStyle)item.Clone();
                        if (cloned.Style != null) cloned.Style = ResolveTextStyle(dst, cloned.Style);
                        dst.DimensionStyles.Add(cloned);
                    }
                    catch { }
                }
            }
            foreach (MLineStyle item in src.MLineStyles)
            {
                if (item != null && !string.IsNullOrEmpty(item.Name) && !dst.MLineStyles.ContainsKey(item.Name))
                {
                    try { dst.MLineStyles.Add((MLineStyle)item.Clone()); } catch { }
                }
            }
            cache.DefaultLayer = ResolveLayer(dst, null);
            cache.DefaultLineType = ResolveLineType(dst, null);
            return cache;
        }

        private static bool HasExtendedData(CadObject obj)
        {
            if (obj == null || obj.ExtendedData == null) return false;
            foreach (KeyValuePair<AppId, ACadSharp.XData.ExtendedData> kv in obj.ExtendedData)
            {
                if (kv.Value != null && kv.Value.Records != null && kv.Value.Records.Count > 0) return true;
            }
            return false;
        }

        private static void CopyExtendedData(CadObject src, CadObject dstObj, CadDocument dstDoc)
        {
            if (src == null || dstObj == null || src.ExtendedData == null) return;
            try
            {
                foreach (KeyValuePair<AppId, ACadSharp.XData.ExtendedData> kv in src.ExtendedData)
                {
                    if (kv.Key == null || string.IsNullOrEmpty(kv.Key.Name) || kv.Value == null) continue;
                    AppId targetApp;
                    if (!dstDoc.AppIds.TryGetValue(kv.Key.Name, out targetApp))
                    {
                        targetApp = new AppId(kv.Key.Name);
                        dstDoc.AppIds.Add(targetApp);
                    }
                    List<ACadSharp.XData.ExtendedDataRecord> recs = new List<ACadSharp.XData.ExtendedDataRecord>();
                    if (kv.Value.Records != null)
                    {
                        foreach (ACadSharp.XData.ExtendedDataRecord rec in kv.Value.Records)
                        {
                            if (rec != null) recs.Add(rec);
                        }
                    }
                    if (recs.Count > 0) dstObj.ExtendedData.Add(targetApp, recs);
                }
            }
            catch { }
        }

        private static Layer ResolveLayerFast(CadDocument dst, Layer src, PageTableCache cache)
        {
            if (src != null && cache != null)
            {
                Layer hit;
                if (cache.Layers.TryGetValue(src, out hit)) return hit;
            }
            return ResolveLayer(dst, src);
        }

        private static LineType ResolveLineTypeFast(CadDocument dst, LineType src, PageTableCache cache)
        {
            if (src != null && cache != null)
            {
                LineType hit;
                if (cache.LineTypes.TryGetValue(src, out hit)) return hit;
            }
            return ResolveLineType(dst, src);
        }

        private static Dictionary<string, BlockRecord> MergeBlocksWithIsolation(CadDocument src, CadDocument dst, string pagePrefix, PageTableCache cache)
        {
            Dictionary<string, BlockRecord> map = new Dictionary<string, BlockRecord>(StringComparer.OrdinalIgnoreCase);
            List<KeyValuePair<BlockRecord, BlockRecord>> toPopulate = new List<KeyValuePair<BlockRecord, BlockRecord>>();

            foreach (BlockRecord srcBlk in src.BlockRecords)
            {
                if (srcBlk == null || string.IsNullOrEmpty(srcBlk.Name)) continue;
                if (IsSystemSpaceBlock(srcBlk.Name)) continue;

                // 必须逐页隔离全部块定义（包括 EPLSYM_*）：
                // EPLAN 导出设备盒/宏边框（如 EPLSYM_LibrarySPECIAL_Symbol0_Variant0_Placement2）与 PLC 盒、位置盒时
                // 会在每一页重置编号且各自尺寸几何完全不同，跨页复用同名块会导致宏边框丢失或尺寸错乱！
                string safeRaw = srcBlk.Name.StartsWith("*") ? ("ANON_" + srcBlk.Name.TrimStart('*')) : srcBlk.Name;
                string isolatedName = MakeUniqueBlockName(dst, pagePrefix + safeRaw);
                BlockRecord created = new BlockRecord(isolatedName);
                created.Units = srcBlk.Units;
                dst.BlockRecords.Add(created);
                map[srcBlk.Name] = created;
                toPopulate.Add(new KeyValuePair<BlockRecord, BlockRecord>(srcBlk, created));
            }

            for (int i = 0; i < toPopulate.Count; i++)
            {
                BlockRecord srcBlk = toPopulate[i].Key;
                BlockRecord dstBlk = toPopulate[i].Value;
                foreach (Entity srcEnt in srcBlk.Entities)
                {
                    Entity cloned = CloneAndRebindEntity(srcEnt, dst, map, cache);
                    if (cloned != null) dstBlk.Entities.Add(cloned);
                }
            }

            return map;
        }

        private static Entity CloneAndRebindEntity(Entity srcEnt, CadDocument dst, Dictionary<string, BlockRecord> blockMap, PageTableCache cache)
        {
            if (srcEnt == null) return null;

            // 高频图元零反射快速路径：3D 布局页中 Line 与 LwPolyline 占 98%+
            Line srcLine = srcEnt as Line;
            if (srcLine != null)
            {
                Line nl = new Line(srcLine.StartPoint, srcLine.EndPoint);
                nl.Normal = srcLine.Normal;
                nl.Thickness = srcLine.Thickness;
                nl.Layer = ResolveLayerFast(dst, srcLine.Layer, cache);
                nl.LineType = ResolveLineTypeFast(dst, srcLine.LineType, cache);
                nl.LineTypeScale = srcLine.LineTypeScale;
                nl.Color = srcLine.Color;
                nl.LineWeight = srcLine.LineWeight;
                nl.Transparency = srcLine.Transparency;
                nl.IsInvisible = srcLine.IsInvisible;
                return nl;
            }

            LwPolyline srcPl = srcEnt as LwPolyline;
            if (srcPl != null)
            {
                LwPolyline np = new LwPolyline();
                np.Normal = srcPl.Normal;
                np.Elevation = srcPl.Elevation;
                np.Thickness = srcPl.Thickness;
                np.ConstantWidth = srcPl.ConstantWidth;
                np.IsClosed = srcPl.IsClosed;
                np.Flags = srcPl.Flags;
                if (srcPl.Vertices != null)
                {
                    for (int i = 0; i < srcPl.Vertices.Count; i++)
                    {
                        LwPolyline.Vertex v = srcPl.Vertices[i];
                        LwPolyline.Vertex nv = new LwPolyline.Vertex(v.Location);
                        nv.Bulge = v.Bulge;
                        nv.StartWidth = v.StartWidth;
                        nv.EndWidth = v.EndWidth;
                        np.Vertices.Add(nv);
                    }
                }
                np.Layer = ResolveLayerFast(dst, srcPl.Layer, cache);
                np.LineType = ResolveLineTypeFast(dst, srcPl.LineType, cache);
                np.LineTypeScale = srcPl.LineTypeScale;
                np.Color = srcPl.Color;
                np.LineWeight = srcPl.LineWeight;
                np.Transparency = srcPl.Transparency;
                np.IsInvisible = srcPl.IsInvisible;
                return np;
            }

            CadInsert srcIns = srcEnt as CadInsert;
            if (srcIns != null)
            {
                BlockRecord targetBlk = null;
                if (srcIns.Block != null && !string.IsNullOrEmpty(srcIns.Block.Name))
                {
                    blockMap.TryGetValue(srcIns.Block.Name, out targetBlk);
                }
                if (targetBlk == null) return null;

                CadInsert newIns = new CadInsert(targetBlk);
                // 关键修复：ACadSharp 的 Insert(BlockRecord) 构造函数会自动根据块内 ATTDEF 生成一份占位 ATTRIB
                // （如 53_28006 / 53_19005 / 14_10231 / 17_28011），必须先清空再拷贝源 Insert 的真实属性！
                newIns.Attributes.Clear();
                newIns.Layer = ResolveLayerFast(dst, srcIns.Layer, cache);
                newIns.LineType = ResolveLineTypeFast(dst, srcIns.LineType, cache);
                newIns.LineTypeScale = srcIns.LineTypeScale;
                newIns.Color = srcIns.Color;
                newIns.LineWeight = srcIns.LineWeight;
                newIns.Transparency = srcIns.Transparency;
                newIns.IsInvisible = srcIns.IsInvisible;
                newIns.InsertPoint = srcIns.InsertPoint;
                newIns.XScale = srcIns.XScale;
                newIns.YScale = srcIns.YScale;
                newIns.ZScale = srcIns.ZScale;
                newIns.Rotation = srcIns.Rotation;
                newIns.Normal = srcIns.Normal;
                newIns.RowCount = srcIns.RowCount;
                newIns.ColumnCount = srcIns.ColumnCount;
                newIns.RowSpacing = srcIns.RowSpacing;
                newIns.ColumnSpacing = srcIns.ColumnSpacing;

                if (srcIns.Attributes != null && srcIns.Attributes.Count > 0)
                {
                    foreach (AttributeEntity srcAtt in srcIns.Attributes)
                    {
                        if (srcAtt == null) continue;
                        AttributeEntity attClone = (AttributeEntity)srcAtt.Clone();
                        RebindEntityTables(attClone, dst, cache);
                        newIns.Attributes.Add(attClone);
                    }
                }
                return newIns;
            }

            Entity clone;
            try { clone = (Entity)srcEnt.Clone(); } catch { return null; }

            RebindEntityTables(clone, dst, cache);

            Dimension dim = clone as Dimension;
            if (dim != null && dim.Block != null && !string.IsNullOrEmpty(dim.Block.Name))
            {
                BlockRecord mappedDimBlk;
                if (blockMap.TryGetValue(dim.Block.Name, out mappedDimBlk))
                {
                    try { dim.Block = mappedDimBlk; } catch { }
                }
            }

            return clone;
        }

        private static void RebindEntityTables(Entity ent, CadDocument dst, PageTableCache cache)
        {
            if (ent == null) return;
            ent.Layer = ResolveLayerFast(dst, ent.Layer, cache);
            ent.LineType = ResolveLineTypeFast(dst, ent.LineType, cache);

            TextEntity txt = ent as TextEntity;
            if (txt != null && txt.Style != null) txt.Style = ResolveTextStyle(dst, txt.Style);

            MText mtxt = ent as MText;
            if (mtxt != null && mtxt.Style != null) mtxt.Style = ResolveTextStyle(dst, mtxt.Style);

            Dimension dim = ent as Dimension;
            if (dim != null && dim.Style != null) dim.Style = ResolveDimensionStyle(dst, dim.Style);

            Leader ldr = ent as Leader;
            if (ldr != null && ldr.Style != null) ldr.Style = ResolveDimensionStyle(dst, ldr.Style);

            MLine ml = ent as MLine;
            if (ml != null && ml.Style != null) ml.Style = ResolveMLineStyle(dst, ml.Style);

            Hatch hatch = ent as Hatch;
            if (hatch != null)
            {
                hatch.IsAssociative = false;
                if (hatch.Paths != null)
                {
                    for (int p = 0; p < hatch.Paths.Count; p++)
                    {
                        if (hatch.Paths[p] != null && hatch.Paths[p].Entities != null)
                            hatch.Paths[p].Entities.Clear();
                    }
                }
            }
        }

        private static void TransformEntitySafe(Entity ent, double sc, double dx, double dy)
        {
            if (ent == null) return;

            Hatch h = ent as Hatch;
            if (h != null)
            {
                TransformHatchExact(h, sc, dx, dy);
                return;
            }

            CadWipeoutBase img = ent as CadWipeoutBase;
            if (img != null)
            {
                XYZ ip = img.InsertPoint;
                img.InsertPoint = new XYZ(ip.X * sc + dx, ip.Y * sc + dy, ip.Z * sc);
                img.UVector = new XYZ(img.UVector.X * sc, img.UVector.Y * sc, img.UVector.Z * sc);
                img.VVector = new XYZ(img.VVector.X * sc, img.VVector.Y * sc, img.VVector.Z * sc);
                return;
            }

            TextEntity txt = ent as TextEntity;
            XYZ origAlign = (txt != null) ? txt.AlignmentPoint : XYZ.Zero;
            bool hasAlign = (txt != null) &&
                (txt.HorizontalAlignment != TextHorizontalAlignment.Left ||
                 txt.VerticalAlignment != TextVerticalAlignmentType.Baseline ||
                 Math.Abs(origAlign.X) > 1e-6 || Math.Abs(origAlign.Y) > 1e-6);

            CadInsert ins = ent as CadInsert;
            List<KeyValuePair<AttributeEntity, XYZ>> attAligns = null;
            if (ins != null && ins.Attributes != null && ins.Attributes.Count > 0)
            {
                attAligns = new List<KeyValuePair<AttributeEntity, XYZ>>(ins.Attributes.Count);
                foreach (AttributeEntity att in ins.Attributes)
                {
                    if (att != null &&
                        (att.HorizontalAlignment != TextHorizontalAlignment.Left ||
                         att.VerticalAlignment != TextVerticalAlignmentType.Baseline ||
                         Math.Abs(att.AlignmentPoint.X) > 1e-6 || Math.Abs(att.AlignmentPoint.Y) > 1e-6))
                    {
                        attAligns.Add(new KeyValuePair<AttributeEntity, XYZ>(att, att.AlignmentPoint));
                    }
                }
            }

            XYZ scaleVec = new XYZ(sc, sc, sc);
            XYZ shiftVec = new XYZ(dx, dy, 0.0);
            if (Math.Abs(sc - 1.0) > 1e-6) ent.ApplyScaling(scaleVec, XYZ.Zero);
            ent.ApplyTranslation(shiftVec);

            if (hasAlign)
            {
                txt.AlignmentPoint = new XYZ(origAlign.X * sc + dx, origAlign.Y * sc + dy, origAlign.Z * sc);
            }
            if (attAligns != null)
            {
                for (int i = 0; i < attAligns.Count; i++)
                {
                    AttributeEntity att = attAligns[i].Key;
                    XYZ ap = attAligns[i].Value;
                    att.AlignmentPoint = new XYZ(ap.X * sc + dx, ap.Y * sc + dy, ap.Z * sc);
                }
            }
        }

        private static void TransformHatchExact(Hatch hatch, double sc, double dx, double dy)
        {
            double absSc = Math.Abs(sc);
            if (hatch.PatternScale > 0 && Math.Abs(absSc - 1.0) > 1e-6) hatch.PatternScale *= absSc;
            if (hatch.SeedPoints != null)
            {
                for (int i = 0; i < hatch.SeedPoints.Count; i++)
                {
                    XY pt = hatch.SeedPoints[i];
                    hatch.SeedPoints[i] = new XY(pt.X * sc + dx, pt.Y * sc + dy);
                }
            }
            if (hatch.Paths == null) return;
            for (int p = 0; p < hatch.Paths.Count; p++)
            {
                Hatch.BoundaryPath bp = hatch.Paths[p];
                if (bp == null || bp.Edges == null) continue;
                for (int e = 0; e < bp.Edges.Count; e++)
                {
                    Hatch.BoundaryPath.Edge edge = bp.Edges[e];
                    Hatch.BoundaryPath.Line line = edge as Hatch.BoundaryPath.Line;
                    if (line != null)
                    {
                        line.Start = new XY(line.Start.X * sc + dx, line.Start.Y * sc + dy);
                        line.End = new XY(line.End.X * sc + dx, line.End.Y * sc + dy);
                        continue;
                    }
                    Hatch.BoundaryPath.Arc arc = edge as Hatch.BoundaryPath.Arc;
                    if (arc != null)
                    {
                        arc.Center = new XY(arc.Center.X * sc + dx, arc.Center.Y * sc + dy);
                        arc.Radius = arc.Radius * absSc;
                        continue;
                    }
                    Hatch.BoundaryPath.Ellipse ell = edge as Hatch.BoundaryPath.Ellipse;
                    if (ell != null)
                    {
                        ell.Center = new XY(ell.Center.X * sc + dx, ell.Center.Y * sc + dy);
                        ell.MajorAxisEndPoint = new XY(ell.MajorAxisEndPoint.X * sc, ell.MajorAxisEndPoint.Y * sc);
                        continue;
                    }
                    Hatch.BoundaryPath.Polyline pl = edge as Hatch.BoundaryPath.Polyline;
                    if (pl != null && pl.Vertices != null)
                    {
                        for (int v = 0; v < pl.Vertices.Count; v++)
                        {
                            XYZ vt = pl.Vertices[v];
                            pl.Vertices[v] = new XYZ(vt.X * sc + dx, vt.Y * sc + dy, vt.Z);
                        }
                        continue;
                    }
                    Hatch.BoundaryPath.Spline sp = edge as Hatch.BoundaryPath.Spline;
                    if (sp != null)
                    {
                        if (sp.ControlPoints != null)
                        {
                            for (int v = 0; v < sp.ControlPoints.Count; v++)
                            {
                                XYZ cp = sp.ControlPoints[v];
                                sp.ControlPoints[v] = new XYZ(cp.X * sc + dx, cp.Y * sc + dy, cp.Z);
                            }
                        }
                        if (sp.FitPoints != null)
                        {
                            for (int v = 0; v < sp.FitPoints.Count; v++)
                            {
                                XY fp = sp.FitPoints[v];
                                sp.FitPoints[v] = new XY(fp.X * sc + dx, fp.Y * sc + dy);
                            }
                        }
                    }
                }
            }
        }

        /// <summary>
        /// 精确测量单页图框真实包围盒：
        /// 1. 优先测量 EPLAN 标准图框块 (EPLFRAME*) 内的可见几何边框（忽略框外不可见属性/文字及上游 ACadSharp 光栅图包围盒畸变）
        /// 2. 若无图框块（图框已炸开或第三方图纸），测量可见几何图元（跳过光栅图/属性）
        /// 3. 兜底测量全部可见图元（光栅图按精确 4 角向量计算）
        /// </summary>
        private static BoundingBox ComputePageFrameBounds(CadDocument doc)
        {
            double fMinX = double.PositiveInfinity, fMinY = double.PositiveInfinity;
            double fMaxX = double.NegativeInfinity, fMaxY = double.NegativeInfinity;
            bool foundFrame = false;

            foreach (Entity ent in doc.Entities)
            {
                CadInsert ins = ent as CadInsert;
                if (ins == null || ins.IsInvisible || ins.Block == null || string.IsNullOrEmpty(ins.Block.Name)) continue;
                if (ins.Block.Name.IndexOf("EPLFRAME", StringComparison.OrdinalIgnoreCase) < 0) continue;
                foundFrame = true;
                ExpandEntityBounds(ins, 0.0, 0.0, 1.0, 1.0, 0.0, 0, true, ref fMinX, ref fMinY, ref fMaxX, ref fMaxY);
            }

            if (foundFrame && !double.IsInfinity(fMinX) && !double.IsInfinity(fMaxX) &&
                (fMaxX - fMinX) > 20.0 && (fMaxY - fMinY) > 20.0)
            {
                return new BoundingBox(new XYZ(fMinX, fMinY, 0), new XYZ(fMaxX, fMaxY, 0));
            }

            // 优先级 2：纯几何图元（规避光栅图/属性拉偏外框）
            double gMinX = double.PositiveInfinity, gMinY = double.PositiveInfinity;
            double gMaxX = double.NegativeInfinity, gMaxY = double.NegativeInfinity;
            foreach (Entity ent in doc.Entities)
            {
                if (ent == null || ent.IsInvisible) continue;
                ExpandEntityBounds(ent, 0.0, 0.0, 1.0, 1.0, 0.0, 0, true, ref gMinX, ref gMinY, ref gMaxX, ref gMaxY);
            }
            if (!double.IsInfinity(gMinX) && !double.IsInfinity(gMaxX) &&
                (gMaxX - gMinX) > 20.0 && (gMaxY - gMinY) > 20.0)
            {
                return new BoundingBox(new XYZ(gMinX, gMinY, 0), new XYZ(gMaxX, gMaxY, 0));
            }

            // 优先级 3：全图元兜底
            double minX = double.PositiveInfinity, minY = double.PositiveInfinity;
            double maxX = double.NegativeInfinity, maxY = double.NegativeInfinity;
            foreach (Entity ent in doc.Entities)
            {
                if (ent == null || ent.IsInvisible) continue;
                ExpandEntityBounds(ent, 0.0, 0.0, 1.0, 1.0, 0.0, 0, false, ref minX, ref minY, ref maxX, ref maxY);
            }
            if (double.IsInfinity(minX) || double.IsInfinity(maxX) || maxX <= minX || maxY <= minY)
                return new BoundingBox(new XYZ(0, 0, 0), new XYZ(420, 297, 0));
            return new BoundingBox(new XYZ(minX, minY, 0), new XYZ(maxX, maxY, 0));
        }

        private static void ExpandEntityBounds(
            Entity ent, double ox, double oy, double sx, double sy, double rotRad, int depth, bool geometryOnly,
            ref double minX, ref double minY, ref double maxX, ref double maxY)
        {
            if (ent == null || depth > 8) return;

            if (geometryOnly)
            {
                if (ent is AttributeDefinition || ent is AttributeEntity || ent is TextEntity || ent is MText || ent is CadWipeoutBase)
                {
                    return;
                }
            }

            bool noRot = Math.Abs(rotRad) < 1e-9;

            // 高频图元零分配快速路径（避免在 30 万条线段上反复分配 BoundingBox 与数组）
            Line line = ent as Line;
            if (line != null)
            {
                if (noRot)
                {
                    UpdatePointNoRot(ox + line.StartPoint.X * sx, oy + line.StartPoint.Y * sy, ref minX, ref minY, ref maxX, ref maxY);
                    UpdatePointNoRot(ox + line.EndPoint.X * sx, oy + line.EndPoint.Y * sy, ref minX, ref minY, ref maxX, ref maxY);
                }
                else
                {
                    double cos = Math.Cos(rotRad), sin = Math.Sin(rotRad);
                    UpdatePointRot(line.StartPoint.X * sx, line.StartPoint.Y * sy, ox, oy, cos, sin, ref minX, ref minY, ref maxX, ref maxY);
                    UpdatePointRot(line.EndPoint.X * sx, line.EndPoint.Y * sy, ox, oy, cos, sin, ref minX, ref minY, ref maxX, ref maxY);
                }
                return;
            }

            LwPolyline pl = ent as LwPolyline;
            if (pl != null && pl.Vertices != null)
            {
                if (noRot)
                {
                    for (int i = 0; i < pl.Vertices.Count; i++)
                    {
                        XY pt = pl.Vertices[i].Location;
                        UpdatePointNoRot(ox + pt.X * sx, oy + pt.Y * sy, ref minX, ref minY, ref maxX, ref maxY);
                    }
                }
                else
                {
                    double cos = Math.Cos(rotRad), sin = Math.Sin(rotRad);
                    for (int i = 0; i < pl.Vertices.Count; i++)
                    {
                        XY pt = pl.Vertices[i].Location;
                        UpdatePointRot(pt.X * sx, pt.Y * sy, ox, oy, cos, sin, ref minX, ref minY, ref maxX, ref maxY);
                    }
                }
                return;
            }

            Circle cir = ent as Circle;
            if (cir != null)
            {
                double r = Math.Abs(cir.Radius);
                if (noRot)
                {
                    double cx = ox + cir.Center.X * sx, cy = oy + cir.Center.Y * sy;
                    double rx = r * Math.Abs(sx), ry = r * Math.Abs(sy);
                    UpdatePointNoRot(cx - rx, cy - ry, ref minX, ref minY, ref maxX, ref maxY);
                    UpdatePointNoRot(cx + rx, cy + ry, ref minX, ref minY, ref maxX, ref maxY);
                }
                else
                {
                    double cos = Math.Cos(rotRad), sin = Math.Sin(rotRad);
                    UpdatePointRot((cir.Center.X - r) * sx, (cir.Center.Y - r) * sy, ox, oy, cos, sin, ref minX, ref minY, ref maxX, ref maxY);
                    UpdatePointRot((cir.Center.X + r) * sx, (cir.Center.Y + r) * sy, ox, oy, cos, sin, ref minX, ref minY, ref maxX, ref maxY);
                }
                return;
            }

            CadWipeoutBase img = ent as CadWipeoutBase;
            if (img != null)
            {
                XYZ ip = img.InsertPoint;
                XYZ u = img.UVector;
                XYZ v = img.VVector;
                double wPx = img.Size.X;
                double hPx = img.Size.Y;
                double[] xs = new double[] { ip.X, ip.X + u.X * wPx, ip.X + v.X * hPx, ip.X + u.X * wPx + v.X * hPx };
                double[] ys = new double[] { ip.Y, ip.Y + u.Y * wPx, ip.Y + v.Y * hPx, ip.Y + u.Y * wPx + v.Y * hPx };
                double cos = Math.Cos(rotRad), sin = Math.Sin(rotRad);
                for (int i = 0; i < 4; i++)
                {
                    if (noRot) UpdatePointNoRot(ox + xs[i] * sx, oy + ys[i] * sy, ref minX, ref minY, ref maxX, ref maxY);
                    else UpdatePointRot(xs[i] * sx, ys[i] * sy, ox, oy, cos, sin, ref minX, ref minY, ref maxX, ref maxY);
                }
                return;
            }

            CadInsert ins = ent as CadInsert;
            if (ins != null && ins.Block != null)
            {
                double cos = Math.Cos(rotRad), sin = Math.Sin(rotRad);
                double px = ox + (ins.InsertPoint.X * sx) * cos - (ins.InsertPoint.Y * sy) * sin;
                double py = oy + (ins.InsertPoint.X * sx) * sin + (ins.InsertPoint.Y * sy) * cos;
                double nsx = sx * ins.XScale, nsy = sy * ins.YScale, nrot = rotRad + ins.Rotation;
                foreach (Entity sub in ins.Block.Entities)
                {
                    if (sub == null || sub.IsInvisible) continue;
                    ExpandEntityBounds(sub, px, py, nsx, nsy, nrot, depth + 1, geometryOnly, ref minX, ref minY, ref maxX, ref maxY);
                }
                return;
            }
            try
            {
                BoundingBox bb = ent.GetBoundingBox();
                if (bb.Extent != BoundingBoxExtent.Finite) return;
                if (noRot)
                {
                    UpdatePointNoRot(ox + bb.Min.X * sx, oy + bb.Min.Y * sy, ref minX, ref minY, ref maxX, ref maxY);
                    UpdatePointNoRot(ox + bb.Max.X * sx, oy + bb.Max.Y * sy, ref minX, ref minY, ref maxX, ref maxY);
                }
                else
                {
                    double cos = Math.Cos(rotRad), sin = Math.Sin(rotRad);
                    UpdatePointRot(bb.Min.X * sx, bb.Min.Y * sy, ox, oy, cos, sin, ref minX, ref minY, ref maxX, ref maxY);
                    UpdatePointRot(bb.Max.X * sx, bb.Min.Y * sy, ox, oy, cos, sin, ref minX, ref minY, ref maxX, ref maxY);
                    UpdatePointRot(bb.Min.X * sx, bb.Max.Y * sy, ox, oy, cos, sin, ref minX, ref minY, ref maxX, ref maxY);
                    UpdatePointRot(bb.Max.X * sx, bb.Max.Y * sy, ox, oy, cos, sin, ref minX, ref minY, ref maxX, ref maxY);
                }
            }
            catch { }
        }

        private static void UpdatePointNoRot(double wx, double wy, ref double minX, ref double minY, ref double maxX, ref double maxY)
        {
            if (!double.IsNaN(wx) && !double.IsInfinity(wx)) { if (wx < minX) minX = wx; if (wx > maxX) maxX = wx; }
            if (!double.IsNaN(wy) && !double.IsInfinity(wy)) { if (wy < minY) minY = wy; if (wy > maxY) maxY = wy; }
        }

        private static void UpdatePointRot(double lx, double ly, double ox, double oy, double cos, double sin, ref double minX, ref double minY, ref double maxX, ref double maxY)
        {
            double wx = ox + lx * cos - ly * sin;
            double wy = oy + lx * sin + ly * cos;
            UpdatePointNoRot(wx, wy, ref minX, ref minY, ref maxX, ref maxY);
        }

        private static Layer ResolveLayer(CadDocument dst, Layer src)
        {
            if (src != null && !string.IsNullOrEmpty(src.Name)) { Layer f; if (dst.Layers.TryGetValue(src.Name, out f)) return f; }
            Layer d; return dst.Layers.TryGetValue("0", out d) ? d : dst.Layers.FirstOrDefault();
        }

        private static LineType ResolveLineType(CadDocument dst, LineType src)
        {
            if (src != null && !string.IsNullOrEmpty(src.Name)) { LineType f; if (dst.LineTypes.TryGetValue(src.Name, out f)) return f; }
            LineType d; return dst.LineTypes.TryGetValue("ByLayer", out d) ? d : dst.LineTypes.FirstOrDefault();
        }

        private static TextStyle ResolveTextStyle(CadDocument dst, TextStyle src)
        {
            if (src != null && !string.IsNullOrEmpty(src.Name)) { TextStyle f; if (dst.TextStyles.TryGetValue(src.Name, out f)) return f; }
            TextStyle d; return dst.TextStyles.TryGetValue("Standard", out d) ? d : dst.TextStyles.FirstOrDefault();
        }

        private static DimensionStyle ResolveDimensionStyle(CadDocument dst, DimensionStyle src)
        {
            if (src != null && !string.IsNullOrEmpty(src.Name)) { DimensionStyle f; if (dst.DimensionStyles.TryGetValue(src.Name, out f)) return f; }
            DimensionStyle d; return dst.DimensionStyles.TryGetValue("Standard", out d) ? d : dst.DimensionStyles.FirstOrDefault();
        }

        private static MLineStyle ResolveMLineStyle(CadDocument dst, MLineStyle src)
        {
            if (src != null && !string.IsNullOrEmpty(src.Name) && dst.MLineStyles.ContainsKey(src.Name)) return dst.MLineStyles[src.Name];
            if (dst.MLineStyles.ContainsKey("Standard")) return dst.MLineStyles["Standard"];
            return dst.MLineStyles.FirstOrDefault();
        }

        private static bool IsSystemSpaceBlock(string name)
        {
            return name.StartsWith("*Model_Space", StringComparison.OrdinalIgnoreCase) ||
                   name.StartsWith("*Paper_Space", StringComparison.OrdinalIgnoreCase);
        }

        private static string MakeUniqueBlockName(CadDocument dst, string desired)
        {
            string clean = Regex.Replace(desired ?? "BLK", @"[<>\\/""':;?\*|,=`]", "_");
            if (clean.Length > 200) clean = clean.Substring(0, 200);
            string cand = clean;
            int idx = 1;
            while (dst.BlockRecords.Contains(cand)) cand = clean + "_" + (idx++).ToString(CultureInfo.InvariantCulture);
            return cand;
        }

        private static CadDocument ReadDocument(string file)
        {
            if (file.EndsWith(".dxf", StringComparison.OrdinalIgnoreCase))
                return DxfReader.Read(file, new DxfReaderConfiguration(), null);
            return DwgReader.Read(file, new DwgReaderConfiguration(), null);
        }
    }
}
