using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using Microsoft.Win32;

namespace EplanTools.EplAddin.ExportMergeDwgDxf
{
    // ========================================================================
    // 工具探测与自然排序
    // ========================================================================
    internal static class ToolDiscovery
    {
        public static string FindAcCoreConsole(string preferredPath)
        {
            if (!string.IsNullOrEmpty(preferredPath) && File.Exists(preferredPath)) return preferredPath;

            List<string> candidates = new List<string>();
            SearchRegistryForAcCore(RegistryHive.LocalMachine, RegistryView.Registry64, @"SOFTWARE\Autodesk\AutoCAD", candidates);
            SearchRegistryForAcCore(RegistryHive.LocalMachine, RegistryView.Registry64, @"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall", candidates);
            SearchRegistryForAcCore(RegistryHive.LocalMachine, RegistryView.Registry32, @"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall", candidates);

            string[] drives = new string[] { "C:\\", "D:\\", "E:\\", "F:\\", "G:\\" };
            for (int d = 0; d < drives.Length; d++)
            {
                if (!Directory.Exists(drives[d])) continue;
                ScanShallowForExe(Path.Combine(drives[d], "Program Files\\Autodesk"), "accoreconsole.exe", 2, candidates);
                ScanShallowForExe(drives[d], "accoreconsole.exe", 2, candidates);
            }

            string best = null;
            Version bestVer = new Version(0, 0);
            for (int i = 0; i < candidates.Count; i++)
            {
                string p = candidates[i];
                if (!File.Exists(p)) continue;
                try
                {
                    FileVersionInfo fvi = FileVersionInfo.GetVersionInfo(p);
                    Version v = new Version(Math.Max(0, fvi.ProductMajorPart), Math.Max(0, fvi.ProductMinorPart));
                    if (best == null || v > bestVer) { best = p; bestVer = v; }
                }
                catch { if (best == null) best = p; }
            }
            return best ?? "";
        }

        private static void SearchRegistryForAcCore(RegistryHive hive, RegistryView view, string rootKeyPath, List<string> candidates)
        {
            try
            {
                using (RegistryKey baseKey = RegistryKey.OpenBaseKey(hive, view))
                using (RegistryKey root = baseKey.OpenSubKey(rootKeyPath))
                {
                    if (root == null) return;
                    ScanRegistryRecursive(root, 0, 3, candidates);
                }
            }
            catch { }
        }

        private static void ScanRegistryRecursive(RegistryKey key, int depth, int maxDepth, List<string> candidates)
        {
            if (depth > maxDepth) return;
            try
            {
                string[] valNames = new string[] { "AcadLocation", "Location", "InstallLocation" };
                for (int i = 0; i < valNames.Length; i++)
                {
                    object val = key.GetValue(valNames[i]);
                    if (val != null)
                    {
                        string dir = val.ToString().Trim().Trim('"');
                        if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
                        {
                            string direct = Path.Combine(dir, "accoreconsole.exe");
                            if (File.Exists(direct)) AddUniquePath(candidates, direct);
                            else ScanShallowForExe(dir, "accoreconsole.exe", 1, candidates);
                        }
                    }
                }
                if (depth < maxDepth)
                {
                    string[] subNames = key.GetSubKeyNames();
                    for (int i = 0; i < subNames.Length; i++)
                    {
                        using (RegistryKey sub = key.OpenSubKey(subNames[i]))
                        {
                            if (sub != null) ScanRegistryRecursive(sub, depth + 1, maxDepth, candidates);
                        }
                    }
                }
            }
            catch { }
        }

        public static string FindOdaConverter(string preferredPath)
        {
            if (!string.IsNullOrEmpty(preferredPath) && File.Exists(preferredPath)) return preferredPath;
            List<string> candidates = new List<string>();
            string[] roots = new string[] { @"C:\Program Files\ODA", @"C:\Program Files (x86)\ODA", @"D:\Program Files\ODA", @"D:\ODA" };
            for (int i = 0; i < roots.Length; i++) ScanShallowForExe(roots[i], "ODAFileConverter.exe", 2, candidates);
            return candidates.Count > 0 ? candidates[0] : "";
        }

        private static void ScanShallowForExe(string dir, string exeName, int maxDepth, List<string> results)
        {
            if (maxDepth < 0 || string.IsNullOrEmpty(dir) || !Directory.Exists(dir)) return;
            try
            {
                string direct = Path.Combine(dir, exeName);
                if (File.Exists(direct)) AddUniquePath(results, direct);
                if (maxDepth == 0) return;
                string[] subDirs = Directory.GetDirectories(dir);
                for (int i = 0; i < subDirs.Length; i++)
                {
                    string name = Path.GetFileName(subDirs[i]);
                    if (dir.Length <= 3 &&
                        name.IndexOf("CAD", StringComparison.OrdinalIgnoreCase) < 0 &&
                        name.IndexOf("Autodesk", StringComparison.OrdinalIgnoreCase) < 0 &&
                        name.IndexOf("ODA", StringComparison.OrdinalIgnoreCase) < 0)
                    {
                        continue;
                    }
                    ScanShallowForExe(subDirs[i], exeName, maxDepth - 1, results);
                }
            }
            catch { }
        }

        private static void AddUniquePath(List<string> list, string path)
        {
            for (int i = 0; i < list.Count; i++)
            {
                if (string.Equals(list[i], path, StringComparison.OrdinalIgnoreCase)) return;
            }
            list.Add(path);
        }
    }

    internal class NaturalPathComparer : IComparer<string>
    {
        private static readonly Regex TokenRegex = new Regex(@"(\d+|\D+)", RegexOptions.Compiled);

        public int Compare(string x, string y)
        {
            if (ReferenceEquals(x, y)) return 0;
            if (x == null) return -1;
            if (y == null) return 1;

            MatchCollection mx = TokenRegex.Matches(x);
            MatchCollection my = TokenRegex.Matches(y);
            int minCount = Math.Min(mx.Count, my.Count);

            for (int i = 0; i < minCount; i++)
            {
                string sx = mx[i].Value;
                string sy = my[i].Value;
                long nx, ny;
                int cmp;
                if (long.TryParse(sx, out nx) && long.TryParse(sy, out ny))
                {
                    cmp = nx.CompareTo(ny);
                    if (cmp == 0) cmp = sx.Length.CompareTo(sy.Length);
                }
                else
                {
                    cmp = StringComparer.OrdinalIgnoreCase.Compare(sx, sy);
                }
                if (cmp != 0) return cmp;
            }
            return mx.Count.CompareTo(my.Count);
        }
    }

    // ========================================================================
    // 引擎 1：AutoCAD Core Console 原生高保真合并引擎
    // - 逐页块名自动隔离（彻底防止 EPLFRAME/EPLFORMHEADER/EPLFORMDATA 串页）
    // - 优先采用 EPLAN DataModel 精确页码/结构元数据，外部文件模式自动回退读取图框 4_25020
    // ========================================================================
    internal static class AutoCadMergeEngine
    {
        public static bool Merge(
            string acCorePath,
            List<ExportedPageFile> inputItems,
            string outputDwgPath,
            string outputDxfPath,
            MergeOptions opt,
            Action<string> log,
            Func<bool> isCancelled)
        {
            if (inputItems == null || inputItems.Count == 0)
            {
                log("错误：没有可合并的图纸文件。");
                return false;
            }
            if (string.IsNullOrEmpty(acCorePath) || !File.Exists(acCorePath))
            {
                log("错误：找不到 AutoCAD Core Console (accoreconsole.exe)。");
                return false;
            }

            Encoding scriptEncoding = DetectScriptEncoding(acCorePath);
            log(string.Format("使用 AutoCAD 引擎：{0}（共 {1} 页）", Path.GetFileName(acCorePath), inputItems.Count));

            if (!TryDeleteExisting(outputDwgPath, log) || !TryDeleteExisting(outputDxfPath, log))
            {
                return false;
            }

            string workDir = Path.Combine(Path.GetTempPath(), "EplanMergeAcCore_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(workDir);

            try
            {
                string lspPath = Path.Combine(workDir, "eplan_merge.lsp");
                string scrPath = Path.Combine(workDir, "eplan_merge.scr");

                string lspContent = BuildAutoLispScript(inputItems, outputDwgPath, outputDxfPath, opt);
                File.WriteAllText(lspPath, lspContent, scriptEncoding);

                Encoding scrEncoding = (scriptEncoding is UTF8Encoding) ? new UTF8Encoding(true) : scriptEncoding;
                string lspForLisp = EscapeLispString(lspPath.Replace('\\', '/'));
                string scrContent = string.Format("(load \"{0}\")\r\nEPLANMERGERUN\r\n", lspForLisp);
                File.WriteAllText(scrPath, scrContent, scrEncoding);

                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = acCorePath;
                psi.Arguments = string.Format("/s \"{0}\"", scrPath);
                psi.WorkingDirectory = workDir;
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.RedirectStandardInput = true;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
                psi.StandardOutputEncoding = Encoding.Unicode;
                psi.StandardErrorEncoding = Encoding.Unicode;

                bool sawDoneMarker = false;
                StringBuilder fullLog = new StringBuilder();
                object sync = new object();

                using (Process proc = new Process())
                {
                    proc.StartInfo = psi;
                    proc.OutputDataReceived += delegate(object s, DataReceivedEventArgs e)
                    {
                        if (string.IsNullOrEmpty(e.Data)) return;
                        string line = e.Data.Trim();
                        if (line.Length == 0) return;
                        lock (sync) { fullLog.AppendLine(line); }
                        if (line.IndexOf("[MERGE]", StringComparison.Ordinal) >= 0) log(line);
                        if (line.IndexOf("EPLAN_MERGE_ALL_DONE", StringComparison.Ordinal) >= 0) sawDoneMarker = true;
                    };
                    proc.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e)
                    {
                        if (string.IsNullOrEmpty(e.Data)) return;
                        lock (sync) { fullLog.AppendLine("[STDERR] " + e.Data); }
                    };

                    proc.Start();
                    proc.StandardInput.Close();
                    proc.BeginOutputReadLine();
                    proc.BeginErrorReadLine();

                    int timeoutMs = Math.Min(1800000, 90000 + inputItems.Count * 4000);
                    Stopwatch sw = Stopwatch.StartNew();

                    while (!proc.HasExited)
                    {
                        if (isCancelled != null && isCancelled())
                        {
                            try { proc.Kill(); } catch { }
                            log("用户已取消合并任务。");
                            return false;
                        }
                        if (sw.ElapsedMilliseconds > timeoutMs)
                        {
                            try { proc.Kill(); } catch { }
                            log("错误：AutoCAD Core Console 执行超时，已终止进程。");
                            return false;
                        }
                        Thread.Sleep(200);
                    }
                    proc.WaitForExit(3000);
                }

                bool dwgOk = string.IsNullOrEmpty(outputDwgPath) || (File.Exists(outputDwgPath) && new FileInfo(outputDwgPath).Length > 0);
                bool dxfOk = string.IsNullOrEmpty(outputDxfPath) || (File.Exists(outputDxfPath) && new FileInfo(outputDxfPath).Length > 0);

                if (!dwgOk || !dxfOk)
                {
                    log("错误：合并完成后未检测到目标文件，详细日志片段：");
                    string[] tail = fullLog.ToString().Split(new string[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
                    int start = Math.Max(0, tail.Length - 25);
                    for (int i = start; i < tail.Length; i++) log("  " + tail[i]);
                    return false;
                }

                if (!sawDoneMarker)
                {
                    log("提示：输出文件已生成（请打开确认内容完整）。");
                }
                return true;
            }
            finally
            {
                try { if (Directory.Exists(workDir)) Directory.Delete(workDir, true); } catch { }
            }
        }

        private static Encoding DetectScriptEncoding(string acCorePath)
        {
            try
            {
                FileVersionInfo fvi = FileVersionInfo.GetVersionInfo(acCorePath);
                if (fvi.ProductMajorPart >= 24) return new UTF8Encoding(false);
            }
            catch { }
            return Encoding.Default;
        }

        private static bool TryDeleteExisting(string filePath, Action<string> log)
        {
            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath)) return true;
            try
            {
                File.Delete(filePath);
                return true;
            }
            catch (Exception ex)
            {
                log(string.Format("错误：目标文件正被占用，无法覆盖 {0}（请先在 AutoCAD 中关闭该图纸：{1}）", filePath, ex.Message));
                return false;
            }
        }

        private static string EscapeLispString(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("\\", "\\\\").Replace("\"", "\\\"");
        }

        private static string SanitizeLayoutName(string raw, int index, HashSet<string> used)
        {
            string clean = Regex.Replace(raw ?? "", @"[<>\\/\"":;\?\*\|\,=]", "_").Trim();
            if (clean.Length == 0) clean = "Page_" + index.ToString(CultureInfo.InvariantCulture);
            if (clean.Length > 48) clean = clean.Substring(0, 48);
            string candidate = clean;
            int suffix = 1;
            while (used.Contains(candidate) || string.Equals(candidate, "Model", StringComparison.OrdinalIgnoreCase))
            {
                candidate = clean + "_" + suffix.ToString(CultureInfo.InvariantCulture);
                suffix++;
            }
            used.Add(candidate);
            return candidate;
        }

        private static string BuildAutoLispScript(
            List<ExportedPageFile> inputItems,
            string outputDwgPath,
            string outputDxfPath,
            MergeOptions opt)
        {
            StringBuilder sb = new StringBuilder();
            CultureInfo inv = CultureInfo.InvariantCulture;

            sb.AppendLine("; Auto-generated by EplanTools.EplAddin.ExportMergeDwgDxf v2.5 (Native API)");
            sb.AppendLine("(defun eplan-isolate-blocks (prefix / pair bn flg toRename newName)");
            sb.AppendLine("  (setq toRename nil)");
            sb.AppendLine("  (setq pair (tblnext \"BLOCK\" T))");
            sb.AppendLine("  (while pair");
            sb.AppendLine("    (setq bn (cdr (assoc 2 pair)))");
            sb.AppendLine("    (setq flg (if (cdr (assoc 70 pair)) (cdr (assoc 70 pair)) 0))");
            sb.AppendLine("    (if (and bn");
            sb.AppendLine("             (> (strlen bn) 0)");
            sb.AppendLine("             (/= (substr bn 1 1) \"*\")");
            sb.AppendLine("             (zerop (logand flg 20))");
            sb.AppendLine("             (not (wcmatch bn \"EPLSYM_*,EPLAN_PG_*,P[0-9][0-9][0-9][0-9]_*\")))");
            sb.AppendLine("      (setq toRename (cons bn toRename))");
            sb.AppendLine("    )");
            sb.AppendLine("    (setq pair (tblnext \"BLOCK\"))");
            sb.AppendLine("  )");
            sb.AppendLine("  (foreach bn toRename");
            sb.AppendLine("    (setq newName (strcat prefix bn))");
            sb.AppendLine("    (if (and (< (strlen newName) 250) (not (tblsearch \"BLOCK\" newName)))");
            sb.AppendLine("      (command \"_.-RENAME\" \"_B\" bn newName)");
            sb.AppendLine("    )");
            sb.AppendLine("  )");
            sb.AppendLine(")");
            sb.AppendLine();

            sb.AppendLine("(defun eplan-read-meta (blkName / tbl e ed a aed tag val pno fId lId dId found)");
            sb.AppendLine("  (setq pno 999999 fId \"\" lId \"\" dId \"\" found nil)");
            sb.AppendLine("  (setq tbl (tblsearch \"BLOCK\" blkName))");
            sb.AppendLine("  (if tbl");
            sb.AppendLine("    (progn");
            sb.AppendLine("      (setq e (cdr (assoc -2 tbl)))");
            sb.AppendLine("      (while (and e (not found))");
            sb.AppendLine("        (setq ed (entget e))");
            sb.AppendLine("        (if (and (= (cdr (assoc 0 ed)) \"INSERT\") (= (cdr (assoc 66 ed)) 1))");
            sb.AppendLine("          (progn");
            sb.AppendLine("            (setq a (entnext e))");
            sb.AppendLine("            (while (and a (/= (cdr (assoc 0 (entget a))) \"SEQEND\"))");
            sb.AppendLine("              (setq aed (entget a))");
            sb.AppendLine("              (setq tag (cdr (assoc 2 aed)))");
            sb.AppendLine("              (setq val (if (cdr (assoc 1 aed)) (cdr (assoc 1 aed)) \"\"))");
            sb.AppendLine("              (cond");
            sb.AppendLine("                ((= tag \"4_25020\") (if (> (atoi val) 0) (progn (setq pno (atoi val)) (setq found T))))");
            sb.AppendLine("                ((= tag \"4_20132_1003\") (setq fId val))");
            sb.AppendLine("                ((= tag \"4_20133_1003\") (setq lId (strcat lId val)))");
            sb.AppendLine("                ((= tag \"4_20134_1003\") (if (> (strlen val) 1) (setq lId (strcat lId val))))");
            sb.AppendLine("                ((= tag \"4_20136_1003\") (setq dId val))");
            sb.AppendLine("              )");
            sb.AppendLine("              (setq a (entnext a))");
            sb.AppendLine("            )");
            sb.AppendLine("          )");
            sb.AppendLine("        )");
            sb.AppendLine("        (setq e (entnext e))");
            sb.AppendLine("      )");
            sb.AppendLine("    )");
            sb.AppendLine("  )");
            sb.AppendLine("  (list pno fId lId dId)");
            sb.AppendLine(")");
            sb.AppendLine();

            // 合并 DataModel 预解析元数据与图框元数据回退
            sb.AppendLine("(defun eplan-measure-block (blkName prefix filePath idx total preSeq preF preL preD preBrk title preDesc / ent mn mx w h valid meta finalSeq finalF finalL finalD)");
            sb.AppendLine("  (princ (strcat \"\\n[MERGE] 正在载入并测量 (\" (itoa idx) \"/\" (itoa total) \"): \" filePath \"\\n\"))");
            sb.AppendLine("  (command \"_.-INSERT\" (strcat blkName \"=\" filePath) '(0.0 0.0 0.0) 1.0 1.0 0.0)");
            sb.AppendLine("  (setq ent (entlast))");
            sb.AppendLine("  (command \"_.ZOOM\" \"_E\")");
            sb.AppendLine("  (setq mn (getvar \"EXTMIN\"))");
            sb.AppendLine("  (setq mx (getvar \"EXTMAX\"))");
            sb.AppendLine("  (if ent (entdel ent))");
            sb.AppendLine("  (if (> preSeq 0)");
            sb.AppendLine("    (setq finalSeq preSeq finalF preF finalL preL finalD preD)");
            sb.AppendLine("    (progn");
            sb.AppendLine("      (setq meta (eplan-read-meta blkName))");
            sb.AppendLine("      (setq finalSeq (nth 0 meta) finalF (nth 1 meta) finalL (nth 2 meta) finalD (nth 3 meta))");
            sb.AppendLine("    )");
            sb.AppendLine("  )");
            sb.AppendLine("  (eplan-isolate-blocks prefix)");
            sb.AppendLine("  (setq w (- (car mx) (car mn)))");
            sb.AppendLine("  (setq h (- (cadr mx) (cadr mn)))");
            sb.AppendLine("  (setq valid (and (> w 0.001) (< w 1e12) (> h 0.001) (< h 1e12)))");
            sb.AppendLine("  (if (not valid)");
            sb.AppendLine("    (progn (setq mn '(0.0 0.0 0.0)) (setq mx '(420.0 297.0 0.0)) (setq w 420.0) (setq h 297.0))");
            sb.AppendLine("  )");
            // 0:blk 1:minX 2:minY 3:w 4:h 5:seqNo 6:idx 7:funcId 8:locId 9:docId 10:title 11:forceBreak 12:groupDesc
            sb.AppendLine("  (list blkName (car mn) (cadr mn) w h finalSeq idx finalF finalL finalD title preBrk preDesc)");
            sb.AppendLine(")");
            sb.AppendLine();

            sb.AppendLine("(defun eplan-add-label (txt x y h /)");
            sb.AppendLine("  (entmake (list '(0 . \"TEXT\") '(8 . \"EPLAN_MERGE_LABEL\") '(62 . 3)");
            sb.AppendLine("    (cons 10 (list x y 0.0)) (cons 40 h) (cons 1 txt)))");
            sb.AppendLine(")");
            sb.AppendLine();
            sb.AppendLine("(defun eplan-add-struct-label (txt desc x y h aciCol / body)");
            sb.AppendLine("  (setq body (if (and desc (> (strlen desc) 0))");
            sb.AppendLine("    (strcat \"{\\\\fMicrosoft YaHei|b1|i0|c134|p34;\" txt \"\\\\P{\\\\H0.65x;\" desc \"}}\")");
            sb.AppendLine("    (strcat \"{\\\\fMicrosoft YaHei|b1|i0|c134|p34;\" txt \"}\")))");
            sb.AppendLine("  (entmake (list '(0 . \"MTEXT\") '(100 . \"AcDbEntity\") '(8 . \"EPLAN_STRUCTURE_LABEL\") (cons 62 aciCol)");
            sb.AppendLine("    '(100 . \"AcDbMText\") (cons 10 (list x y 0.0)) (cons 40 h) '(41 . 0.0)");
            sb.AppendLine("    '(71 . 6) '(72 . 5) '(73 . 1) (cons 1 body)))");
            sb.AppendLine(")");
            sb.AppendLine();

            sb.AppendLine("(defun c:EPLANMERGERUN ( / ss items idx total item h cols gapX gapY col curTopY rowMaxH rowBuf");
            sb.AppendLine("                           ent doExplode doLabel doStructLabel layName scaleMode breakMode prevGroup curGroup");
            sb.AppendLine("                           lastLabeledGrp structIdx aciPalette itemBrk sc effH)");
            sb.AppendLine("  (setvar \"CMDECHO\" 0)");
            sb.AppendLine("  (setvar \"FILEDIA\" 0)");
            sb.AppendLine("  (setvar \"CMDDIA\" 0)");
            sb.AppendLine("  (setvar \"ATTREQ\" 0)");
            sb.AppendLine("  (setvar \"ATTDIA\" 0)");
            sb.AppendLine("  (setvar \"INSUNITS\" 0)");
            sb.AppendLine("  (setvar \"EXPERT\" 5)");
            sb.AppendLine();

            sb.AppendLine("  (setq doExplode " + (opt.ExplodePageBlocks ? "T" : "nil") + ")");
            sb.AppendLine("  (setq doLabel " + (opt.AddPageLabels ? "T" : "nil") + ")");
            sb.AppendLine("  (setq doStructLabel " + (opt.AddStructureLabels ? "T" : "nil") + ")");
            sb.AppendLine("  (setq aciPalette '(150 92 30 192 132 240 152 42))");
            sb.AppendLine("  (setq lastLabeledGrp nil structIdx -1)");
            sb.AppendLine("  (setq gapX " + opt.GapX.ToString("0.###", inv) + ")");
            sb.AppendLine("  (setq gapY " + opt.GapY.ToString("0.###", inv) + ")");
            sb.AppendLine("  (setq scaleMode " + ((int)opt.ScaleMode).ToString(inv) + ")");
            sb.AppendLine("  (setq breakMode " + ((int)opt.BreakRule).ToString(inv) + ")");
            sb.AppendLine("  (setq total " + inputItems.Count.ToString(inv) + ")");

            bool isMultiTabs = (opt.BreakRule == RowBreakRule.MultiLayoutTabs || opt.Layout == LayoutMode.MultiLayoutTabs);
            if (isMultiTabs)
            {
                sb.AppendLine("  (princ \"\\n[MERGE] 排布模式：多布局选项卡（每页独立 Layout）\\n\")");
                HashSet<string> usedLayouts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                string firstLayoutName = "";

                for (int i = 0; i < inputItems.Count; i++)
                {
                    ExportedPageFile it = inputItems[i];
                    string title = string.IsNullOrEmpty(it.DisplayTitle) ? Path.GetFileNameWithoutExtension(it.FilePath) : it.DisplayTitle;
                    string blkName = "EPLAN_PG_" + (i + 1).ToString("D4", inv);
                    string blkPrefix = "P" + (i + 1).ToString("D4", inv) + "_";
                    string layoutName = SanitizeLayoutName(title, i + 1, usedLayouts);
                    if (i == 0) firstLayoutName = layoutName;

                    sb.AppendLine(string.Format("  (princ \"\\n[MERGE] 正在写入布局 ({0}/{1}): {2}\\n\")", i + 1, inputItems.Count, EscapeLispString(layoutName)));
                    sb.AppendLine(string.Format("  (command \"_.-LAYOUT\" \"_N\" \"{0}\")", EscapeLispString(layoutName)));
                    sb.AppendLine(string.Format("  (setvar \"CTAB\" \"{0}\")", EscapeLispString(layoutName)));
                    sb.AppendLine(string.Format("  (setq ss (ssget \"_X\" (list (cons 410 \"{0}\"))))", EscapeLispString(layoutName)));
                    sb.AppendLine("  (if ss (command \"_.ERASE\" ss \"\"))");
                    sb.AppendLine(string.Format("  (command \"_.-INSERT\" \"{0}={1}\" '(0.0 0.0 0.0) 1.0 1.0 0.0)", blkName, EscapeLispString(it.FilePath.Replace('\\', '/'))));
                    sb.AppendLine("  (setq ent (entlast))");
                    sb.AppendLine("  (if (and doExplode ent) (command \"_.EXPLODE\" ent))");
                    sb.AppendLine(string.Format("  (eplan-isolate-blocks \"{0}\")", blkPrefix));
                    sb.AppendLine("  (command \"_.ZOOM\" \"_E\")");
                }

                sb.AppendLine("  (foreach pair (dictsearch (namedobjdict) \"ACAD_LAYOUT\")");
                sb.AppendLine("    (if (= (car pair) 3)");
                sb.AppendLine("      (progn");
                sb.AppendLine("        (setq layName (cdr pair))");
                sb.AppendLine("        (if (or (= layName \"Layout1\") (= layName \"Layout2\") (= layName \"布局1\") (= layName \"布局2\"))");
                sb.AppendLine("          (command \"_.-LAYOUT\" \"_D\" layName)");
                sb.AppendLine("        )");
                sb.AppendLine("      )");
                sb.AppendLine("    )");
                sb.AppendLine("  )");
                if (!string.IsNullOrEmpty(firstLayoutName))
                {
                    sb.AppendLine(string.Format("  (setvar \"CTAB\" \"{0}\")", EscapeLispString(firstLayoutName)));
                }
            }
            else
            {
                sb.AppendLine("  (command \"_.-LAYOUT\" \"_N\" \"_EPLAN_TMP_MEASURE_\")");
                sb.AppendLine("  (setvar \"CTAB\" \"_EPLAN_TMP_MEASURE_\")");
                sb.AppendLine("  (setq ss (ssget \"_X\" (list (cons 410 \"_EPLAN_TMP_MEASURE_\"))))");
                sb.AppendLine("  (if ss (command \"_.ERASE\" ss \"\"))");
                sb.AppendLine("  (setq items nil)");

                for (int i = 0; i < inputItems.Count; i++)
                {
                    ExportedPageFile it = inputItems[i];
                    string title = string.IsNullOrEmpty(it.DisplayTitle) ? Path.GetFileNameWithoutExtension(it.FilePath) : it.DisplayTitle;
                    string blkName = "EPLAN_PG_" + (i + 1).ToString("D4", inv);
                    string blkPrefix = "P" + (i + 1).ToString("D4", inv) + "_";
                    sb.AppendLine(string.Format(
                        "  (setq items (cons (eplan-measure-block \"{0}\" \"{1}\" \"{2}\" {3} total {4} \"{5}\" \"{6}\" \"{7}\" {8} \"{9}\" \"{10}\") items))",
                        blkName,
                        blkPrefix,
                        EscapeLispString(it.FilePath.Replace('\\', '/')),
                        i + 1,
                        it.SeqNo.ToString(inv),
                        EscapeLispString(it.FunctionId ?? ""),
                        EscapeLispString(it.LocationId ?? ""),
                        EscapeLispString(it.DocTypeId ?? ""),
                        it.ForceRowBreak ? "T" : "nil",
                        EscapeLispString(title),
                        EscapeLispString(it.GroupDescription ?? "")));
                }

                sb.AppendLine("  (setq items (reverse items))");
                if (opt.BreakRule == RowBreakRule.PageNumberDescending)
                {
                    sb.AppendLine("  (princ \"\\n[MERGE] 正在按 EPLAN 连续页码降序排列...\\n\")");
                    sb.AppendLine("  (setq items (vl-sort items (function (lambda (a b)");
                    sb.AppendLine("    (if (/= (nth 5 a) (nth 5 b)) (> (nth 5 a) (nth 5 b)) (< (nth 6 a) (nth 6 b)))");
                    sb.AppendLine("  ))))");
                }
                else if (opt.BreakRule != RowBreakRule.PickedOrder && opt.Sort == SortMode.EplanPageNumber)
                {
                    sb.AppendLine("  (princ \"\\n[MERGE] 正在按 EPLAN 连续页码顺序校验排序...\\n\")");
                    sb.AppendLine("  (setq items (vl-sort items (function (lambda (a b)");
                    sb.AppendLine("    (if (/= (nth 5 a) (nth 5 b)) (< (nth 5 a) (nth 5 b)) (< (nth 6 a) (nth 6 b)))");
                    sb.AppendLine("  ))))");
                }

                sb.AppendLine("  (setvar \"CTAB\" \"Model\")");
                sb.AppendLine("  (command \"_.-LAYOUT\" \"_D\" \"_EPLAN_TMP_MEASURE_\")");
                sb.AppendLine();

                int cols = (opt.BreakRule == RowBreakRule.HorizontalSingle || opt.Layout == LayoutMode.HorizontalRow)
                    ? Math.Max(1, inputItems.Count)
                    : ((opt.BreakRule == RowBreakRule.VerticalSingle || opt.Layout == LayoutMode.VerticalColumn) ? 1 : Math.Max(1, opt.GridColumns));

                sb.AppendLine("  (defun calc-scale (w h / )");
                sb.AppendLine("    (cond");
                sb.AppendLine("      ((= scaleMode 0) (if (> h 0.001) (/ 297.0 h) 1.0))");
                sb.AppendLine("      ((= scaleMode 1) (if (> w 0.001) (/ 420.0 w) 1.0))");
                sb.AppendLine("      (T 1.0)");
                sb.AppendLine("    )");
                sb.AppendLine("  )");
                sb.AppendLine();

                sb.AppendLine("  (defun calc-group (it / f l d)");
                sb.AppendLine("    (setq f (nth 7 it) l (nth 8 it) d (nth 9 it))");
                sb.AppendLine("    (cond");
                sb.AppendLine("      ((= breakMode 0) (strcat f \"|\" l))");
                sb.AppendLine("      ((= breakMode 1) f)");
                sb.AppendLine("      ((= breakMode 2) (strcat f \"|\" l \"|\" d))");
                sb.AppendLine("      (T \"\")");
                sb.AppendLine("    )");
                sb.AppendLine("  )");
                sb.AppendLine();
                sb.AppendLine("  (defun calc-group-label (it / f l d)");
                sb.AppendLine("    (setq f (nth 7 it) l (nth 8 it) d (nth 9 it))");
                sb.AppendLine("    (cond");
                sb.AppendLine("      ((= breakMode 0) (strcat f l))");
                sb.AppendLine("      ((= breakMode 1) f)");
                sb.AppendLine("      ((= breakMode 2) (strcat f l d))");
                sb.AppendLine("      (T \"\")");
                sb.AppendLine("    )");
                sb.AppendLine("  )");
                sb.AppendLine();

                sb.AppendLine("  (setq cols " + cols.ToString(inv) + ")");
                sb.AppendLine("  (setq curTopY 0.0 col 0 rowMaxH 0.0 rowBuf nil prevGroup nil)");
                sb.AppendLine("  (princ \"\\n[MERGE] 正在模型空间按预览规则精确排版...\\n\")");
                sb.AppendLine();
                sb.AppendLine("  (defun flush-row ( / rList xPos rItem rBlk rMinX rMinY rW rH rTitle rSc sW sH targetBottomY insPt lblH");
                sb.AppendLine("                       headItem rowGrp rowLbl rowDesc refH stH stX stY stCol slotW)");
                sb.AppendLine("    (setq rList (reverse rowBuf))");
                sb.AppendLine("    (setq targetBottomY (- curTopY rowMaxH))");
                sb.AppendLine("    (setq xPos 0.0)");
                sb.AppendLine("    (foreach rItem rList");
                sb.AppendLine("      (setq rBlk (nth 0 rItem) rMinX (nth 1 rItem) rMinY (nth 2 rItem)");
                sb.AppendLine("            rW (nth 3 rItem) rH (nth 4 rItem) rTitle (nth 10 rItem))");
                sb.AppendLine("      (setq rSc (calc-scale rW rH))");
                sb.AppendLine("      (setq sW (* rW rSc) sH (* rH rSc))");
                sb.AppendLine("      (setq slotW (if (and (= scaleMode 0) (<= (abs (- sW 420.0)) 3.0)) 420.0 sW))");
                sb.AppendLine("      (setq insPt (list (- xPos (* rMinX rSc)) (- (- curTopY sH) (* rMinY rSc)) 0.0))");
                sb.AppendLine("      (command \"_.-INSERT\" rBlk insPt rSc rSc 0.0)");
                sb.AppendLine("      (setq ent (entlast))");
                sb.AppendLine("      (if (and doExplode ent) (command \"_.EXPLODE\" ent))");
                sb.AppendLine("      (if doLabel");
                sb.AppendLine("        (progn");
                sb.AppendLine("          (setq lblH (max 4.0 (* sH 0.025)))");
                sb.AppendLine("          (eplan-add-label rTitle xPos (+ curTopY (* lblH 0.4)) lblH)");
                sb.AppendLine("        )");
                sb.AppendLine("      )");
                sb.AppendLine("      (setq xPos (+ xPos slotW gapX))");
                sb.AppendLine("    )");
                sb.AppendLine("    (if (and doStructLabel rList (or (= breakMode 0) (= breakMode 1) (= breakMode 2)))");
                sb.AppendLine("      (progn");
                sb.AppendLine("        (setq headItem (car rList))");
                sb.AppendLine("        (setq rowGrp (calc-group headItem))");
                sb.AppendLine("        (if (or (null lastLabeledGrp) (/= rowGrp lastLabeledGrp))");
                sb.AppendLine("          (progn");
                sb.AppendLine("            (setq lastLabeledGrp rowGrp)");
                sb.AppendLine("            (setq rowLbl (calc-group-label headItem))");
                sb.AppendLine("            (setq rowDesc (nth 12 headItem))");
                sb.AppendLine("            (if (and rowLbl (> (strlen rowLbl) 0))");
                sb.AppendLine("              (progn");
                sb.AppendLine("                (setq structIdx (1+ structIdx))");
                sb.AppendLine("                (setq refH (if (> rowMaxH 1.0) rowMaxH 297.0))");
                sb.AppendLine("                (setq stH (if (and rowDesc (> (strlen rowDesc) 0)) (max 14.0 (* refH 0.24)) (max 15.0 (* refH 0.28))))");
                sb.AppendLine("                (setq stX (- (max 30.0 (max (* gapX 2.0) (* refH 0.14)))))");
                sb.AppendLine("                (setq stY (- curTopY (* refH 0.5)))");
                sb.AppendLine("                (setq stCol (nth (rem structIdx 8) aciPalette))");
                sb.AppendLine("                (eplan-add-struct-label rowLbl rowDesc stX stY stH stCol)");
                sb.AppendLine("              )");
                sb.AppendLine("            )");
                sb.AppendLine("          )");
                sb.AppendLine("        )");
                sb.AppendLine("      )");
                sb.AppendLine("    )");
                sb.AppendLine("    (setq curTopY (- targetBottomY gapY))");
                sb.AppendLine("    (setq rowBuf nil rowMaxH 0.0 col 0)");
                sb.AppendLine("  )");
                sb.AppendLine();

                sb.AppendLine("  (foreach item items");
                sb.AppendLine("    (setq curGroup (calc-group item))");
                sb.AppendLine("    (setq itemBrk (nth 11 item))");
                sb.AppendLine("    (if (and rowBuf");
                sb.AppendLine("             (or (and (or (= breakMode 0) (= breakMode 1) (= breakMode 2))");
                sb.AppendLine("                      prevGroup (/= curGroup prevGroup))");
                sb.AppendLine("                 itemBrk))");
                sb.AppendLine("      (flush-row)");
                sb.AppendLine("    )");
                sb.AppendLine("    (setq prevGroup curGroup)");
                sb.AppendLine("    (setq sc (calc-scale (nth 3 item) (nth 4 item)))");
                sb.AppendLine("    (setq effH (* (nth 4 item) sc))");
                sb.AppendLine("    (if (> effH rowMaxH) (setq rowMaxH effH))");
                sb.AppendLine("    (setq rowBuf (cons item rowBuf))");
                sb.AppendLine("    (setq col (1+ col))");
                sb.AppendLine("    (if (>= col cols) (flush-row))");
                sb.AppendLine("  )");
                sb.AppendLine("  (if rowBuf (flush-row))");
            }

            if (opt.PurgeAndZoom)
            {
                sb.AppendLine("  (princ \"\\n[MERGE] 正在清理冗余对象并全图缩放...\\n\")");
                sb.AppendLine("  (command \"_.-PURGE\" \"_A\" \"*\" \"_N\")");
                sb.AppendLine("  (command \"_.ZOOM\" \"_E\")");
            }

            string verCode = NormalizeCadVersion(opt.TargetCadVersion);
            if (!string.IsNullOrEmpty(outputDwgPath))
            {
                sb.AppendLine(string.Format("  (princ \"\\n[MERGE] 正在保存 DWG ({0}): {1}\\n\")", verCode, EscapeLispString(outputDwgPath.Replace('\\', '/'))));
                sb.AppendLine(string.Format("  (command \"_.SAVEAS\" \"{0}\" \"{1}\")", verCode, EscapeLispString(outputDwgPath.Replace('\\', '/'))));
            }
            if (!string.IsNullOrEmpty(outputDxfPath))
            {
                sb.AppendLine(string.Format("  (princ \"\\n[MERGE] 正在导出 DXF ({0}): {1}\\n\")", verCode, EscapeLispString(outputDxfPath.Replace('\\', '/'))));
                sb.AppendLine(string.Format("  (command \"_.DXFOUT\" \"{0}\" \"_V\" \"{1}\" \"16\")", EscapeLispString(outputDxfPath.Replace('\\', '/')), verCode));
            }

            sb.AppendLine("  (princ \"\\n[MERGE] EPLAN_MERGE_ALL_DONE\\n\")");
            sb.AppendLine("  (princ)");
            sb.AppendLine(")");
            return sb.ToString();
        }

        private static string NormalizeCadVersion(string v)
        {
            switch ((v ?? "").Trim())
            {
                case "2000":
                case "2004":
                case "2007":
                case "2010":
                case "2013":
                case "2018":
                    return v.Trim();
                default:
                    return "2018";
            }
        }
    }

    // ========================================================================
    // 引擎 2：内置纯 C# ASCII DXF 合并引擎（零依赖免 AutoCAD，可选 ODA 转 DWG）
    // ========================================================================
    internal static class PureDxfMergeEngine
    {
        private struct DxfPair
        {
            public int Code;
            public string Value;
            public DxfPair(int code, string value) { Code = code; Value = value; }
        }

        private class BBox
        {
            public double MinX = double.PositiveInfinity, MinY = double.PositiveInfinity;
            public double MaxX = double.NegativeInfinity, MaxY = double.NegativeInfinity;
            public bool IsValid { get { return !double.IsInfinity(MinX) && !double.IsInfinity(MaxX) && !double.IsInfinity(MinY) && !double.IsInfinity(MaxY) && MaxX >= MinX && MaxY >= MinY; } }
            public double Width { get { return IsValid ? Math.Max(1.0, MaxX - MinX) : 420.0; } }
            public double Height { get { return IsValid ? Math.Max(1.0, MaxY - MinY) : 297.0; } }
            public void Expand(double x, double y)
            {
                if (double.IsNaN(x) || double.IsNaN(y) || double.IsInfinity(x) || double.IsInfinity(y)) return;
                if (x < MinX) MinX = x; if (x > MaxX) MaxX = x;
                if (y < MinY) MinY = y; if (y > MaxY) MaxY = y;
            }
        }

        private class ParsedDxf
        {
            public string FilePath, Title;
            public string GroupKey = "";
            public string GroupLabel = "";
            public string GroupDesc = "";
            public bool ForceRowBreak = false;
            public Encoding EncodingUsed;
            public List<DxfPair> Header = new List<DxfPair>();
            public List<DxfPair> Classes = new List<DxfPair>();
            public Dictionary<string, List<List<DxfPair>>> Tables = new Dictionary<string, List<List<DxfPair>>>(StringComparer.OrdinalIgnoreCase);
            public List<string> TableOrder = new List<string>();
            public Dictionary<string, List<DxfPair>> TableHeaders = new Dictionary<string, List<DxfPair>>(StringComparer.OrdinalIgnoreCase);
            public List<List<DxfPair>> Blocks = new List<List<DxfPair>>();
            public List<List<DxfPair>> Entities = new List<List<DxfPair>>();
            public List<DxfPair> Objects = new List<DxfPair>();
            public BBox Bounds = new BBox();
            public string ModelSpaceHandle = "1F";
            public bool IsLegacyR12 = false;
        }

        public static bool Merge(
            List<ExportedPageFile> inputItems,
            string outputDwgPath,
            string outputDxfPath,
            MergeOptions opt,
            Action<string> log,
            Func<bool> isCancelled)
        {
            if (inputItems == null || inputItems.Count == 0) { log("错误：没有可合并的图纸文件。"); return false; }
            List<string> inputFiles = inputItems.Select(delegate(ExportedPageFile x) { return x.FilePath; }).ToList();
            string odaPath = ToolDiscovery.FindOdaConverter(opt.OdaConverterPath);
            string tempWorkDir = Path.Combine(Path.GetTempPath(), "EplanPureDxf_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempWorkDir);

            try
            {
                List<string> dxfInputs = new List<string>();
                bool hasDwg = inputFiles.Any(delegate(string f) { return string.Equals(Path.GetExtension(f), ".dwg", StringComparison.OrdinalIgnoreCase); });

                if (hasDwg)
                {
                    if (string.IsNullOrEmpty(odaPath))
                    {
                        log("错误：纯代码引擎仅直接读取 DXF；合并 DWG 请使用 AutoCAD 引擎或配置 ODA File Converter。");
                        return false;
                    }
                    string odaIn = Path.Combine(tempWorkDir, "oda_in");
                    string odaOut = Path.Combine(tempWorkDir, "oda_out");
                    Directory.CreateDirectory(odaIn); Directory.CreateDirectory(odaOut);
                    for (int i = 0; i < inputFiles.Count; i++)
                    {
                        string dst = Path.Combine(odaIn, string.Format("P{0:D4}_{1}{2}", i + 1, Regex.Replace(Path.GetFileNameWithoutExtension(inputFiles[i]), @"[^\w\-]", "_"), Path.GetExtension(inputFiles[i])));
                        File.Copy(inputFiles[i], dst, true);
                    }
                    if (!RunOdaConvert(odaPath, odaIn, odaOut, "ACAD2018", "DXF", log)) return false;
                    string[] converted = Directory.GetFiles(odaOut, "*.dxf", SearchOption.TopDirectoryOnly);
                    Array.Sort(converted, new NaturalPathComparer());
                    dxfInputs.AddRange(converted);
                }
                else
                {
                    dxfInputs.AddRange(inputFiles);
                }

                List<ParsedDxf> docs = new List<ParsedDxf>();
                for (int i = 0; i < dxfInputs.Count; i++)
                {
                    if (isCancelled != null && isCancelled()) return false;
                    log(string.Format("[纯代码引擎] 正在解析 ({0}/{1}): {2}", i + 1, dxfInputs.Count, Path.GetFileName(dxfInputs[i])));
                    ParsedDxf pd = ParseDxf(dxfInputs[i]);
                    if (i < inputItems.Count)
                    {
                        ExportedPageFile meta = inputItems[i];
                        pd.ForceRowBreak = meta.ForceRowBreak;
                        pd.GroupDesc = meta.GroupDescription ?? "";
                        if (opt.BreakRule == RowBreakRule.ByFunction)
                        {
                            pd.GroupKey = meta.FunctionId ?? "";
                            pd.GroupLabel = (meta.FunctionId ?? "").Trim();
                        }
                        else if (opt.BreakRule == RowBreakRule.ByLocation)
                        {
                            pd.GroupKey = (meta.FunctionId ?? "") + "|" + (meta.LocationId ?? "");
                            pd.GroupLabel = ((meta.FunctionId ?? "") + (meta.LocationId ?? "")).Trim();
                        }
                        else if (opt.BreakRule == RowBreakRule.ByDocumentType)
                        {
                            pd.GroupKey = (meta.FunctionId ?? "") + "|" + (meta.LocationId ?? "") + "|" + (meta.DocTypeId ?? "");
                            pd.GroupLabel = ((meta.FunctionId ?? "") + (meta.LocationId ?? "") + (meta.DocTypeId ?? "")).Trim();
                        }
                    }
                    docs.Add(pd);
                }

                string mergedDxfTarget = !string.IsNullOrEmpty(outputDxfPath) ? outputDxfPath : Path.Combine(tempWorkDir, "merged_tmp.dxf");
                MergeParsedDocs(docs, mergedDxfTarget, opt, log);

                if (!string.IsNullOrEmpty(outputDwgPath))
                {
                    if (string.IsNullOrEmpty(odaPath))
                    {
                        log("提示：已生成合并 DXF（未检测到 AutoCAD / ODA，跳过 DWG 转换）。");
                        return !string.IsNullOrEmpty(outputDxfPath);
                    }
                    string convIn = Path.Combine(tempWorkDir, "conv_in");
                    string convOut = Path.Combine(tempWorkDir, "conv_out");
                    Directory.CreateDirectory(convIn); Directory.CreateDirectory(convOut);
                    File.Copy(mergedDxfTarget, Path.Combine(convIn, Path.GetFileNameWithoutExtension(outputDwgPath) + ".dxf"), true);
                    if (!RunOdaConvert(odaPath, convIn, convOut, MapOdaVersion(opt.TargetCadVersion), "DWG", log)) return false;
                    string[] anyDwgs = Directory.GetFiles(convOut, "*.dwg");
                    if (anyDwgs.Length == 0) { log("错误：ODA 未能生成 DWG。"); return false; }
                    string outDir = Path.GetDirectoryName(outputDwgPath);
                    if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir)) Directory.CreateDirectory(outDir);
                    File.Copy(anyDwgs[0], outputDwgPath, true);
                }
                return true;
            }
            finally
            {
                try { if (Directory.Exists(tempWorkDir)) Directory.Delete(tempWorkDir, true); } catch { }
            }
        }

        private static string MapOdaVersion(string v)
        {
            switch ((v ?? "").Trim())
            {
                case "2000": return "ACAD2000"; case "2004": return "ACAD2004"; case "2007": return "ACAD2007";
                case "2010": return "ACAD2010"; case "2013": return "ACAD2013"; default: return "ACAD2018";
            }
        }

        private static bool RunOdaConvert(string odaExe, string inDir, string outDir, string version, string outFmt, Action<string> log)
        {
            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = odaExe;
            psi.Arguments = string.Format("\"{0}\" \"{1}\" \"{2}\" \"{3}\" \"0\" \"1\"", inDir, outDir, version, outFmt);
            psi.UseShellExecute = false; psi.CreateNoWindow = true;
            using (Process p = Process.Start(psi))
            {
                p.WaitForExit(300000);
                if (!p.HasExited) { try { p.Kill(); } catch { } log("错误：ODA 转换超时。"); return false; }
                return p.ExitCode == 0;
            }
        }

        private static Encoding DetectDxfEncoding(string path)
        {
            byte[] head = new byte[Math.Min(4096, (int)new FileInfo(path).Length)];
            using (FileStream fs = File.OpenRead(path)) fs.Read(head, 0, head.Length);
            string ascii = Encoding.ASCII.GetString(head);
            if (ascii.IndexOf("AC1021", StringComparison.Ordinal) >= 0 || ascii.IndexOf("AC1024", StringComparison.Ordinal) >= 0 ||
                ascii.IndexOf("AC1027", StringComparison.Ordinal) >= 0 || ascii.IndexOf("AC1032", StringComparison.Ordinal) >= 0)
                return new UTF8Encoding(false);
            return Encoding.Default;
        }

        private static ParsedDxf ParseDxf(string path)
        {
            ParsedDxf doc = new ParsedDxf();
            doc.FilePath = path;
            doc.Title = Path.GetFileNameWithoutExtension(path);
            doc.EncodingUsed = DetectDxfEncoding(path);

            string[] lines = File.ReadAllLines(path, doc.EncodingUsed);
            List<DxfPair> all = new List<DxfPair>(lines.Length / 2);
            for (int i = 0; i + 1 < lines.Length; i += 2)
            {
                int code;
                if (int.TryParse(lines[i].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out code))
                    all.Add(new DxfPair(code, lines[i + 1]));
            }

            int idx = 0;
            while (idx < all.Count)
            {
                if (all[idx].Code == 0 && all[idx].Value.Trim() == "SECTION" && idx + 1 < all.Count && all[idx + 1].Code == 2)
                {
                    string secName = all[idx + 1].Value.Trim().ToUpperInvariant();
                    idx += 2;
                    List<DxfPair> secBody = new List<DxfPair>();
                    while (idx < all.Count && !(all[idx].Code == 0 && all[idx].Value.Trim() == "ENDSEC")) { secBody.Add(all[idx]); idx++; }
                    if (idx < all.Count) idx++;
                    if (secName == "HEADER") doc.Header = secBody;
                    else if (secName == "CLASSES") doc.Classes = secBody;
                    else if (secName == "TABLES") ParseTablesSection(secBody, doc);
                    else if (secName == "BLOCKS") ParseBlocksSection(secBody, doc);
                    else if (secName == "ENTITIES") ParseEntitiesSection(secBody, doc);
                    else if (secName == "OBJECTS") doc.Objects = secBody;
                }
                else idx++;
            }

            for (int i = 0; i + 1 < doc.Header.Count; i++)
            {
                if (doc.Header[i].Code == 9 && doc.Header[i].Value.Trim() == "$ACADVER")
                {
                    string ver = doc.Header[i + 1].Value.Trim().ToUpperInvariant();
                    doc.IsLegacyR12 = (ver == "AC1009" || ver == "AC1006" || ver == "AC1004");
                    break;
                }
            }

            List<List<DxfPair>> blkRecords;
            if (doc.Tables.TryGetValue("BLOCK_RECORD", out blkRecords))
            {
                for (int i = 0; i < blkRecords.Count; i++)
                {
                    if (string.Equals(GetFirstValue(blkRecords[i], 2), "*Model_Space", StringComparison.OrdinalIgnoreCase))
                    {
                        string h = GetFirstValue(blkRecords[i], 5);
                        if (!string.IsNullOrEmpty(h)) doc.ModelSpaceHandle = h.Trim();
                        break;
                    }
                }
            }

            Dictionary<string, BBox> blockBounds = new Dictionary<string, BBox>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < doc.Blocks.Count; i++)
            {
                string bName = GetFirstValue(doc.Blocks[i], 2);
                if (string.IsNullOrEmpty(bName)) continue;
                BBox bb = new BBox();
                List<List<DxfPair>> blkEnts = ExtractBlockEntities(doc.Blocks[i]);
                for (int e = 0; e < blkEnts.Count; e++) ExpandEntityBounds(blkEnts[e], bb, null);
                blockBounds[bName] = bb;
            }
            for (int i = 0; i < doc.Entities.Count; i++) ExpandEntityBounds(doc.Entities[i], doc.Bounds, blockBounds);
            if (!doc.Bounds.IsValid) { doc.Bounds.Expand(0.0, 0.0); doc.Bounds.Expand(420.0, 297.0); }
            return doc;
        }

        private static void ParseTablesSection(List<DxfPair> body, ParsedDxf doc)
        {
            int i = 0;
            while (i < body.Count)
            {
                if (body[i].Code == 0 && body[i].Value.Trim() == "TABLE")
                {
                    List<DxfPair> header = new List<DxfPair>(); header.Add(body[i]); i++;
                    string tableName = "";
                    while (i < body.Count && body[i].Code != 0)
                    {
                        if (body[i].Code == 2 && string.IsNullOrEmpty(tableName)) tableName = body[i].Value.Trim().ToUpperInvariant();
                        header.Add(body[i]); i++;
                    }
                    List<List<DxfPair>> entries = new List<List<DxfPair>>();
                    while (i < body.Count && !(body[i].Code == 0 && body[i].Value.Trim() == "ENDTAB"))
                    {
                        if (body[i].Code == 0)
                        {
                            List<DxfPair> entry = new List<DxfPair>(); entry.Add(body[i]); i++;
                            while (i < body.Count && body[i].Code != 0) { entry.Add(body[i]); i++; }
                            entries.Add(entry);
                        }
                        else i++;
                    }
                    if (i < body.Count) i++;
                    if (!string.IsNullOrEmpty(tableName) && !doc.Tables.ContainsKey(tableName))
                    {
                        doc.TableOrder.Add(tableName); doc.TableHeaders[tableName] = header; doc.Tables[tableName] = entries;
                    }
                }
                else i++;
            }
        }

        private static void ParseBlocksSection(List<DxfPair> body, ParsedDxf doc)
        {
            int i = 0;
            while (i < body.Count)
            {
                if (body[i].Code == 0 && body[i].Value.Trim() == "BLOCK")
                {
                    List<DxfPair> blk = new List<DxfPair>(); blk.Add(body[i]); i++;
                    while (i < body.Count)
                    {
                        blk.Add(body[i]);
                        if (body[i].Code == 0 && body[i].Value.Trim() == "ENDBLK")
                        {
                            i++;
                            while (i < body.Count && body[i].Code != 0) { blk.Add(body[i]); i++; }
                            break;
                        }
                        i++;
                    }
                    doc.Blocks.Add(blk);
                }
                else i++;
            }
        }

        private static void ParseEntitiesSection(List<DxfPair> body, ParsedDxf doc)
        {
            int i = 0;
            while (i < body.Count)
            {
                if (body[i].Code == 0)
                {
                    List<DxfPair> ent = new List<DxfPair>();
                    string type = body[i].Value.Trim().ToUpperInvariant();
                    ent.Add(body[i]); i++;
                    while (i < body.Count && body[i].Code != 0) { ent.Add(body[i]); i++; }
                    if (type == "POLYLINE" || (type == "INSERT" && GetFirstValue(ent, 66).Trim() == "1"))
                    {
                        while (i < body.Count)
                        {
                            string sub = body[i].Value.Trim().ToUpperInvariant();
                            ent.Add(body[i]); i++;
                            while (i < body.Count && body[i].Code != 0) { ent.Add(body[i]); i++; }
                            if (sub == "SEQEND") break;
                        }
                    }
                    doc.Entities.Add(ent);
                }
                else i++;
            }
        }

        private static List<List<DxfPair>> ExtractBlockEntities(List<DxfPair> blk)
        {
            List<List<DxfPair>> ents = new List<List<DxfPair>>();
            int i = 1;
            while (i < blk.Count && blk[i].Code != 0) i++;
            while (i < blk.Count)
            {
                if (blk[i].Code == 0)
                {
                    if (blk[i].Value.Trim().ToUpperInvariant() == "ENDBLK") break;
                    List<DxfPair> ent = new List<DxfPair>(); ent.Add(blk[i]); i++;
                    while (i < blk.Count && blk[i].Code != 0) { ent.Add(blk[i]); i++; }
                    ents.Add(ent);
                }
                else i++;
            }
            return ents;
        }

        private static void ExpandEntityBounds(List<DxfPair> ent, BBox bb, Dictionary<string, BBox> blockBounds)
        {
            if (ent == null || ent.Count == 0) return;
            string type = ent[0].Value.Trim().ToUpperInvariant();
            if (type == "INSERT")
            {
                double ix = GetDouble(ent, 10, 0.0), iy = GetDouble(ent, 20, 0.0);
                double sx = GetDouble(ent, 41, 1.0), sy = GetDouble(ent, 42, 1.0);
                double rot = GetDouble(ent, 50, 0.0) * Math.PI / 180.0;
                string bName = GetFirstValue(ent, 2);
                BBox blkBb;
                if (blockBounds != null && !string.IsNullOrEmpty(bName) && blockBounds.TryGetValue(bName, out blkBb) && blkBb.IsValid)
                {
                    double cos = Math.Cos(rot), sin = Math.Sin(rot);
                    double[] cx = new double[] { blkBb.MinX, blkBb.MaxX, blkBb.MinX, blkBb.MaxX };
                    double[] cy = new double[] { blkBb.MinY, blkBb.MinY, blkBb.MaxY, blkBb.MaxY };
                    for (int k = 0; k < 4; k++)
                    {
                        double lx = cx[k] * sx, ly = cy[k] * sy;
                        bb.Expand(ix + lx * cos - ly * sin, iy + lx * sin + ly * cos);
                    }
                }
                else bb.Expand(ix, iy);
                return;
            }
            if (type == "CIRCLE" || type == "ARC")
            {
                double cx = GetDouble(ent, 10, double.NaN), cy = GetDouble(ent, 20, double.NaN), r = Math.Abs(GetDouble(ent, 40, 0.0));
                if (!double.IsNaN(cx) && !double.IsNaN(cy)) { bb.Expand(cx - r, cy - r); bb.Expand(cx + r, cy + r); }
                return;
            }
            double? p10 = null, p11 = null, p12 = null, p13 = null;
            string cur = type;
            for (int i = 0; i < ent.Count; i++)
            {
                int c = ent[i].Code;
                if (c == 0) { cur = ent[i].Value.Trim().ToUpperInvariant(); p10 = p11 = p12 = p13 = null; continue; }
                if (cur == "POLYLINE" || cur == "SEQEND") continue;
                double v;
                if (!TryParseDouble(ent[i].Value, out v)) continue;
                if (c == 10) p10 = v;
                else if (c == 20 && p10.HasValue) { bb.Expand(p10.Value, v); p10 = null; }
                else if (c == 11 && cur != "ELLIPSE" && cur != "SPLINE" && cur != "HATCH") p11 = v;
                else if (c == 21 && p11.HasValue) { bb.Expand(p11.Value, v); p11 = null; }
                else if (c == 12 && (cur == "SOLID" || cur == "TRACE" || cur == "3DFACE")) p12 = v;
                else if (c == 22 && p12.HasValue) { bb.Expand(p12.Value, v); p12 = null; }
                else if (c == 13 && (cur == "SOLID" || cur == "TRACE" || cur == "3DFACE" || cur == "DIMENSION")) p13 = v;
                else if (c == 23 && p13.HasValue) { bb.Expand(p13.Value, v); p13 = null; }
            }
        }

        private static void MergeParsedDocs(List<ParsedDxf> docs, string outputPath, MergeOptions opt, Action<string> log)
        {
            ParsedDxf master = docs[0];
            long nextHandle = FindMaxHandle(master) + 0x100;
            if (nextHandle < 0x1000) nextHandle = 0x1000;

            string[] mergeableTables = new string[] { "LTYPE", "LAYER", "STYLE", "DIMSTYLE", "APPID" };
            for (int t = 0; t < mergeableTables.Length; t++)
            {
                List<List<DxfPair>> masterEntries;
                if (!master.Tables.TryGetValue(mergeableTables[t], out masterEntries)) continue;
                string ownerHandle = GetFirstValue(master.TableHeaders[mergeableTables[t]], 5);
                HashSet<string> existing = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                for (int e = 0; e < masterEntries.Count; e++) { string n = GetFirstValue(masterEntries[e], 2); if (!string.IsNullOrEmpty(n)) existing.Add(n); }
                for (int d = 1; d < docs.Count; d++)
                {
                    List<List<DxfPair>> src;
                    if (!docs[d].Tables.TryGetValue(mergeableTables[t], out src)) continue;
                    for (int e = 0; e < src.Count; e++)
                    {
                        string n = GetFirstValue(src[e], 2);
                        if (string.IsNullOrEmpty(n) || existing.Contains(n)) continue;
                        existing.Add(n);
                        masterEntries.Add(CloneAndRehandleEntry(src[e], ref nextHandle, ownerHandle));
                    }
                }
            }

            string blockRecordOwner = master.TableHeaders.ContainsKey("BLOCK_RECORD") ? GetFirstValue(master.TableHeaders["BLOCK_RECORD"], 5) : "";
            List<List<DxfPair>> masterBlockRecords;
            master.Tables.TryGetValue("BLOCK_RECORD", out masterBlockRecords);

            List<List<DxfPair>> mergedBlocks = new List<List<DxfPair>>();
            List<Dictionary<string, string>> renameMaps = new List<Dictionary<string, string>>();
            for (int d = 0; d < docs.Count; d++)
            {
                Dictionary<string, string> rmap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                renameMaps.Add(rmap);
                for (int b = 0; b < docs[d].Blocks.Count; b++)
                {
                    string bName = GetFirstValue(docs[d].Blocks[b], 2);
                    if (d == 0) mergedBlocks.Add(docs[d].Blocks[b]);
                    else if (!IsSystemSpaceBlock(bName)) rmap[bName] = string.Format("P{0}_{1}", d + 1, bName);
                }
                if (d > 0)
                {
                    for (int b = 0; b < docs[d].Blocks.Count; b++)
                    {
                        string bName = GetFirstValue(docs[d].Blocks[b], 2);
                        if (IsSystemSpaceBlock(bName)) continue;
                        string newName = rmap[bName];
                        string recH = (nextHandle++).ToString("X", CultureInfo.InvariantCulture);
                        if (masterBlockRecords != null)
                        {
                            List<DxfPair> rec = new List<DxfPair>();
                            rec.Add(new DxfPair(0, "BLOCK_RECORD"));
                            rec.Add(new DxfPair(5, recH));
                            if (!string.IsNullOrEmpty(blockRecordOwner)) rec.Add(new DxfPair(330, blockRecordOwner));
                            rec.Add(new DxfPair(100, "AcDbSymbolTableRecord"));
                            rec.Add(new DxfPair(100, "AcDbBlockTableRecord"));
                            rec.Add(new DxfPair(2, newName));
                            masterBlockRecords.Add(rec);
                        }
                        mergedBlocks.Add(CloneBlockWithRename(docs[d].Blocks[b], newName, rmap, ref nextHandle, recH));
                    }
                }
            }

            int cols = (opt.BreakRule == RowBreakRule.HorizontalSingle || opt.Layout == LayoutMode.HorizontalRow)
                ? Math.Max(1, docs.Count)
                : ((opt.BreakRule == RowBreakRule.VerticalSingle || opt.Layout == LayoutMode.VerticalColumn) ? 1 : Math.Max(1, opt.GridColumns));
            bool useStructBreak = (opt.BreakRule == RowBreakRule.ByLocation ||
                                   opt.BreakRule == RowBreakRule.ByFunction ||
                                   opt.BreakRule == RowBreakRule.ByDocumentType);

            List<List<int>> rows = new List<List<int>>();
            List<int> curRow = new List<int>();
            string prevGrp = null;
            for (int i = 0; i < docs.Count; i++)
            {
                bool structChanged = useStructBreak && prevGrp != null &&
                                     !string.Equals(docs[i].GroupKey, prevGrp, StringComparison.OrdinalIgnoreCase);
                if (curRow.Count > 0 && (structChanged || docs[i].ForceRowBreak || curRow.Count >= cols))
                {
                    rows.Add(curRow);
                    curRow = new List<int>();
                }
                curRow.Add(i);
                prevGrp = docs[i].GroupKey;
            }
            if (curRow.Count > 0) rows.Add(curRow);

            double[] offsetX = new double[docs.Count];
            double[] offsetY = new double[docs.Count];
            double curTopY = 0.0;
            BBox totalBounds = new BBox();
            List<List<DxfPair>> structLabelEntities = new List<List<DxfPair>>();
            string lastLabeledGrp = null;
            int structGroupIdx = -1;
            int[] aciPalette = new int[] { 150, 92, 30, 192, 132, 240, 152, 42 };

            int maxColCount = 0;
            for (int r = 0; r < rows.Count; r++) if (rows[r].Count > maxColCount) maxColCount = rows[r].Count;
            double[] colSlotW = new double[maxColCount];
            for (int r = 0; r < rows.Count; r++)
            {
                for (int c = 0; c < rows[r].Count; c++)
                {
                    double w = docs[rows[r][c]].Bounds.Width;
                    if (w > colSlotW[c]) colSlotW[c] = w;
                }
            }
            double[] colX = new double[maxColCount];
            double accX = 0.0;
            for (int c = 0; c < maxColCount; c++)
            {
                colX[c] = accX;
                accX += (colSlotW[c] > 1.0 ? colSlotW[c] : 420.0) + opt.GapX;
            }

            for (int r = 0; r < rows.Count; r++)
            {
                List<int> rowIdxList = rows[r];
                double rowMaxH = 0.0;
                for (int k = 0; k < rowIdxList.Count; k++)
                {
                    int idx = rowIdxList[k];
                    if (docs[idx].Bounds.Height > rowMaxH) rowMaxH = docs[idx].Bounds.Height;
                }
                for (int k = 0; k < rowIdxList.Count; k++)
                {
                    int idx = rowIdxList[k];
                    double tx = colX[k], ty = curTopY - docs[idx].Bounds.Height;
                    offsetX[idx] = tx - docs[idx].Bounds.MinX;
                    offsetY[idx] = ty - docs[idx].Bounds.MinY;
                    totalBounds.Expand(tx, ty);
                    totalBounds.Expand(tx + docs[idx].Bounds.Width, ty + docs[idx].Bounds.Height);
                }

                if (opt.AddStructureLabels && useStructBreak && rowIdxList.Count > 0)
                {
                    ParsedDxf headDoc = docs[rowIdxList[0]];
                    bool isNewGrp = (lastLabeledGrp == null || !string.Equals(headDoc.GroupKey, lastLabeledGrp, StringComparison.OrdinalIgnoreCase));
                    if (isNewGrp)
                    {
                        lastLabeledGrp = headDoc.GroupKey;
                        if (!string.IsNullOrEmpty(headDoc.GroupLabel))
                        {
                            structGroupIdx++;
                            string gDesc = (headDoc.GroupDesc ?? "").Trim();
                            double refH = rowMaxH > 1.0 ? rowMaxH : 297.0;
                            double textH = string.IsNullOrEmpty(gDesc) ? Math.Max(15.0, refH * 0.28) : Math.Max(14.0, refH * 0.24);
                            double anchorX = -Math.Max(30.0, Math.Max(opt.GapX * 2.0, refH * 0.14));
                            double anchorY = curTopY - refH * 0.5;
                            int aci = aciPalette[structGroupIdx % aciPalette.Length];
                            structLabelEntities.Add(CreateStructureLabelEntity(
                                headDoc.GroupLabel, gDesc, anchorX, anchorY, textH, aci, ref nextHandle, master.ModelSpaceHandle, master.IsLegacyR12));
                            double estW = Math.Max(headDoc.GroupLabel.Length * textH * 0.78, gDesc.Length * (textH * 0.65) * 1.15);
                            totalBounds.Expand(anchorX - estW, anchorY);
                        }
                    }
                }

                curTopY -= (rowMaxH + opt.GapY);
            }

            List<List<DxfPair>> mergedEntities = new List<List<DxfPair>>();
            for (int d = 0; d < docs.Count; d++)
            {
                for (int e = 0; e < docs[d].Entities.Count; e++)
                    mergedEntities.Add(CloneTranslateEntity(docs[d].Entities[e], offsetX[d], offsetY[d], renameMaps[d], ref nextHandle, master.ModelSpaceHandle));
                if (opt.AddPageLabels)
                {
                    double lx = docs[d].Bounds.MinX + offsetX[d];
                    double ly = docs[d].Bounds.MaxY + offsetY[d] + Math.Max(4.0, docs[d].Bounds.Height * 0.015);
                    double lh = Math.Max(5.0, docs[d].Bounds.Height * 0.025);
                    mergedEntities.Add(CreateTextEntity(docs[d].Title, lx, ly, lh, ref nextHandle, master.ModelSpaceHandle, master.IsLegacyR12));
                }
            }
            for (int s = 0; s < structLabelEntities.Count; s++) mergedEntities.Add(structLabelEntities[s]);

            UpdateHeaderVariable(master.Header, "$HANDSEED", 5, (nextHandle + 0x100).ToString("X", CultureInfo.InvariantCulture));
            if (totalBounds.IsValid)
            {
                UpdateHeaderPoint(master.Header, "$EXTMIN", totalBounds.MinX, totalBounds.MinY, 0.0);
                UpdateHeaderPoint(master.Header, "$EXTMAX", totalBounds.MaxX, totalBounds.MaxY, 0.0);
            }

            string outDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir)) Directory.CreateDirectory(outDir);

            log(string.Format("[纯代码引擎] 正在写出合并 DXF ({0} 个实体): {1}", mergedEntities.Count, outputPath));
            using (StreamWriter sw = new StreamWriter(outputPath, false, master.EncodingUsed))
            {
                WriteSection(sw, "HEADER", master.Header);
                if (master.Classes.Count > 0) WriteSection(sw, "CLASSES", master.Classes);
                if (master.TableOrder.Count > 0)
                {
                    WritePair(sw, 0, "SECTION"); WritePair(sw, 2, "TABLES");
                    for (int t = 0; t < master.TableOrder.Count; t++)
                    {
                        string tblName = master.TableOrder[t];
                        List<DxfPair> hdr = master.TableHeaders[tblName];
                        List<List<DxfPair>> entries = master.Tables[tblName];
                        for (int h = 0; h < hdr.Count; h++)
                            WritePair(sw, hdr[h].Code, hdr[h].Code == 70 ? entries.Count.ToString(CultureInfo.InvariantCulture) : hdr[h].Value);
                        for (int e = 0; e < entries.Count; e++) WritePairs(sw, entries[e]);
                        WritePair(sw, 0, "ENDTAB");
                    }
                    WritePair(sw, 0, "ENDSEC");
                }
                if (mergedBlocks.Count > 0)
                {
                    WritePair(sw, 0, "SECTION"); WritePair(sw, 2, "BLOCKS");
                    for (int b = 0; b < mergedBlocks.Count; b++) WritePairs(sw, mergedBlocks[b]);
                    WritePair(sw, 0, "ENDSEC");
                }
                WritePair(sw, 0, "SECTION"); WritePair(sw, 2, "ENTITIES");
                for (int e = 0; e < mergedEntities.Count; e++) WritePairs(sw, mergedEntities[e]);
                WritePair(sw, 0, "ENDSEC");
                if (master.Objects.Count > 0) WriteSection(sw, "OBJECTS", master.Objects);
                WritePair(sw, 0, "EOF");
            }
        }

        private static bool IsSystemSpaceBlock(string n)
        {
            return !string.IsNullOrEmpty(n) && (n.StartsWith("*Model_Space", StringComparison.OrdinalIgnoreCase) || n.StartsWith("*Paper_Space", StringComparison.OrdinalIgnoreCase));
        }

        private static List<DxfPair> CreateTextEntity(string text, double x, double y, double height, ref long nextHandle, string ownerHandle, bool isR12)
        {
            CultureInfo inv = CultureInfo.InvariantCulture;
            List<DxfPair> ent = new List<DxfPair>();
            ent.Add(new DxfPair(0, "TEXT"));
            if (!isR12) { ent.Add(new DxfPair(5, (nextHandle++).ToString("X", inv))); ent.Add(new DxfPair(330, ownerHandle)); ent.Add(new DxfPair(100, "AcDbEntity")); }
            ent.Add(new DxfPair(8, "EPLAN_MERGE_LABEL")); ent.Add(new DxfPair(62, "3"));
            if (!isR12) ent.Add(new DxfPair(100, "AcDbText"));
            ent.Add(new DxfPair(10, x.ToString("0.######", inv))); ent.Add(new DxfPair(20, y.ToString("0.######", inv))); ent.Add(new DxfPair(30, "0.0"));
            ent.Add(new DxfPair(40, height.ToString("0.######", inv))); ent.Add(new DxfPair(1, text));
            if (!isR12) ent.Add(new DxfPair(100, "AcDbText"));
            return ent;
        }

        private static List<DxfPair> CreateStructureLabelEntity(string codeText, string descText, double x, double y, double height, int aciColor, ref long nextHandle, string ownerHandle, bool isR12)
        {
            CultureInfo inv = CultureInfo.InvariantCulture;
            List<DxfPair> ent = new List<DxfPair>();
            if (isR12)
            {
                string oneLine = string.IsNullOrWhiteSpace(descText) ? codeText : (codeText + " (" + descText.Trim() + ")");
                ent.Add(new DxfPair(0, "TEXT"));
                ent.Add(new DxfPair(8, "EPLAN_STRUCTURE_LABEL")); ent.Add(new DxfPair(62, aciColor.ToString(inv)));
                ent.Add(new DxfPair(10, (x - Math.Max(1.0, oneLine.Length) * height * 0.65).ToString("0.######", inv)));
                ent.Add(new DxfPair(20, (y - height * 0.5).ToString("0.######", inv))); ent.Add(new DxfPair(30, "0.0"));
                ent.Add(new DxfPair(40, height.ToString("0.######", inv))); ent.Add(new DxfPair(1, oneLine));
                ent.Add(new DxfPair(72, "2"));
                ent.Add(new DxfPair(11, x.ToString("0.######", inv))); ent.Add(new DxfPair(21, y.ToString("0.######", inv))); ent.Add(new DxfPair(31, "0.0"));
                ent.Add(new DxfPair(73, "2"));
                return ent;
            }
            string safeCode = (codeText ?? "").Replace(@"\", @"\\").Replace("{", @"\{").Replace("}", @"\}");
            string safeDesc = string.IsNullOrWhiteSpace(descText) ? "" : descText.Trim().Replace(@"\", @"\\").Replace("{", @"\{").Replace("}", @"\}");
            string mtextBody = string.IsNullOrEmpty(safeDesc)
                ? (@"{\fMicrosoft YaHei|b1|i0|c134|p34;" + safeCode + "}")
                : (@"{\fMicrosoft YaHei|b1|i0|c134|p34;" + safeCode + @"\P{\H0.65x;" + safeDesc + "}}");
            ent.Add(new DxfPair(0, "MTEXT"));
            ent.Add(new DxfPair(5, (nextHandle++).ToString("X", inv)));
            ent.Add(new DxfPair(330, ownerHandle));
            ent.Add(new DxfPair(100, "AcDbEntity"));
            ent.Add(new DxfPair(8, "EPLAN_STRUCTURE_LABEL"));
            ent.Add(new DxfPair(62, aciColor.ToString(inv)));
            ent.Add(new DxfPair(100, "AcDbMText"));
            ent.Add(new DxfPair(10, x.ToString("0.######", inv)));
            ent.Add(new DxfPair(20, y.ToString("0.######", inv)));
            ent.Add(new DxfPair(30, "0.0"));
            ent.Add(new DxfPair(40, height.ToString("0.######", inv)));
            ent.Add(new DxfPair(41, "0.0"));
            ent.Add(new DxfPair(71, "6"));
            ent.Add(new DxfPair(72, "5"));
            ent.Add(new DxfPair(1, mtextBody));
            ent.Add(new DxfPair(73, "1"));
            ent.Add(new DxfPair(44, "1.0"));
            return ent;
        }

        private static List<DxfPair> CloneAndRehandleEntry(List<DxfPair> src, ref long nextHandle, string ownerHandle)
        {
            List<DxfPair> dst = new List<DxfPair>(src.Count);
            for (int i = 0; i < src.Count; i++)
            {
                DxfPair p = src[i];
                if (p.Code == 5 || p.Code == 105) dst.Add(new DxfPair(p.Code, (nextHandle++).ToString("X", CultureInfo.InvariantCulture)));
                else if (p.Code == 330 && !string.IsNullOrEmpty(ownerHandle)) dst.Add(new DxfPair(330, ownerHandle));
                else dst.Add(p);
            }
            return dst;
        }

        private static List<DxfPair> CloneBlockWithRename(List<DxfPair> src, string newName, Dictionary<string, string> rmap, ref long nextHandle, string ownerHandle)
        {
            List<DxfPair> dst = new List<DxfPair>(src.Count);
            string curSub = "";
            for (int i = 0; i < src.Count; i++)
            {
                DxfPair p = src[i];
                if (p.Code == 0) curSub = p.Value.Trim().ToUpperInvariant();
                if (p.Code == 5) dst.Add(new DxfPair(5, (nextHandle++).ToString("X", CultureInfo.InvariantCulture)));
                else if (p.Code == 330 && !string.IsNullOrEmpty(ownerHandle)) dst.Add(new DxfPair(330, ownerHandle));
                else if ((p.Code == 2 || p.Code == 3) && curSub == "BLOCK") dst.Add(new DxfPair(p.Code, newName));
                else if (p.Code == 2 && curSub == "INSERT" && rmap.ContainsKey(p.Value.Trim())) dst.Add(new DxfPair(2, rmap[p.Value.Trim()]));
                else dst.Add(p);
            }
            return dst;
        }

        private static List<DxfPair> CloneTranslateEntity(List<DxfPair> src, double dx, double dy, Dictionary<string, string> rmap, ref long nextHandle, string modelSpaceHandle)
        {
            CultureInfo inv = CultureInfo.InvariantCulture;
            List<DxfPair> dst = new List<DxfPair>(src.Count);
            string curSub = "";
            bool inHatchEdge = false, hatchPastElev = false;
            int hatchEdgeType = 0;

            for (int i = 0; i < src.Count; i++)
            {
                DxfPair p = src[i];
                if (p.Code == 0) { curSub = p.Value.Trim().ToUpperInvariant(); inHatchEdge = false; hatchPastElev = false; hatchEdgeType = 0; dst.Add(p); continue; }
                if (p.Code == 5) { dst.Add(new DxfPair(5, (nextHandle++).ToString("X", inv))); continue; }
                if (p.Code == 330) { dst.Add(new DxfPair(330, modelSpaceHandle)); continue; }
                if (p.Code == 2 && curSub == "INSERT" && rmap != null && rmap.ContainsKey(p.Value.Trim())) { dst.Add(new DxfPair(2, rmap[p.Value.Trim()])); continue; }

                if (curSub == "HATCH")
                {
                    if (p.Code == 91 || p.Code == 98) { hatchPastElev = true; inHatchEdge = false; hatchEdgeType = 0; }
                    else if (p.Code == 72 && hatchPastElev) { int et; if (int.TryParse(p.Value.Trim(), out et)) { inHatchEdge = true; hatchEdgeType = et; } }
                    else if (p.Code == 97 || p.Code == 75) { inHatchEdge = false; hatchEdgeType = 0; }
                }

                double val;
                if (ShouldTranslate(curSub, p.Code, true, inHatchEdge, hatchEdgeType, hatchPastElev) && TryParseDouble(p.Value, out val))
                    dst.Add(new DxfPair(p.Code, (val + dx).ToString("0.######", inv)));
                else if (ShouldTranslate(curSub, p.Code, false, inHatchEdge, hatchEdgeType, hatchPastElev) && TryParseDouble(p.Value, out val))
                    dst.Add(new DxfPair(p.Code, (val + dy).ToString("0.######", inv)));
                else
                    dst.Add(p);
            }
            return dst;
        }

        private static bool ShouldTranslate(string entType, int code, bool isX, bool inHatchEdge, int hatchEdgeType, bool hatchPastElev)
        {
            if (entType == "POLYLINE" || entType == "SEQEND") return false;
            int baseC = isX ? 10 : 20;
            if (entType == "HATCH")
            {
                if (!hatchPastElev) return false;
                if (code == baseC) return true;
                if (code == baseC + 1 && inHatchEdge && hatchEdgeType == 1) return true;
                return false;
            }
            if (code == baseC) return true;
            if (code == baseC + 1) return entType == "LINE" || entType == "TEXT" || entType == "ATTRIB" || entType == "ATTDEF" || entType == "SOLID" || entType == "TRACE" || entType == "3DFACE" || entType == "SPLINE" || entType == "DIMENSION" || entType == "MLINE" || entType == "XLINE";
            if (code == baseC + 2) return entType == "SOLID" || entType == "TRACE" || entType == "3DFACE";
            if (code == baseC + 3) return entType == "SOLID" || entType == "TRACE" || entType == "3DFACE" || entType == "DIMENSION";
            if (code >= baseC + 4 && code <= baseC + 6) return entType == "DIMENSION";
            return false;
        }

        private static long FindMaxHandle(ParsedDxf doc)
        {
            long maxH = 0x100;
            Action<List<DxfPair>> scan = delegate(List<DxfPair> list)
            {
                for (int i = 0; i < list.Count; i++)
                {
                    if (list[i].Code == 5 || list[i].Code == 105)
                    {
                        long v;
                        if (long.TryParse(list[i].Value.Trim(), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out v) && v > maxH) maxH = v;
                    }
                }
            };
            scan(doc.Header); scan(doc.Objects);
            foreach (KeyValuePair<string, List<List<DxfPair>>> kv in doc.Tables) { scan(doc.TableHeaders[kv.Key]); for (int i = 0; i < kv.Value.Count; i++) scan(kv.Value[i]); }
            for (int i = 0; i < doc.Blocks.Count; i++) scan(doc.Blocks[i]);
            for (int i = 0; i < doc.Entities.Count; i++) scan(doc.Entities[i]);
            return maxH;
        }

        private static void UpdateHeaderVariable(List<DxfPair> header, string varName, int valCode, string newVal)
        {
            for (int i = 0; i + 1 < header.Count; i++) if (header[i].Code == 9 && header[i].Value.Trim() == varName) { header[i + 1] = new DxfPair(valCode, newVal); return; }
        }

        private static void UpdateHeaderPoint(List<DxfPair> header, string varName, double x, double y, double z)
        {
            CultureInfo inv = CultureInfo.InvariantCulture;
            for (int i = 0; i < header.Count; i++)
            {
                if (header[i].Code == 9 && header[i].Value.Trim() == varName)
                {
                    for (int j = i + 1; j < header.Count && header[j].Code != 9; j++)
                    {
                        if (header[j].Code == 10) header[j] = new DxfPair(10, x.ToString("0.######", inv));
                        else if (header[j].Code == 20) header[j] = new DxfPair(20, y.ToString("0.######", inv));
                        else if (header[j].Code == 30) header[j] = new DxfPair(30, z.ToString("0.######", inv));
                    }
                    return;
                }
            }
        }

        private static string GetFirstValue(List<DxfPair> pairs, int code) { for (int i = 0; i < pairs.Count; i++) if (pairs[i].Code == code) return pairs[i].Value.Trim(); return ""; }
        private static double GetDouble(List<DxfPair> pairs, int code, double fb) { for (int i = 0; i < pairs.Count; i++) { double v; if (pairs[i].Code == code && TryParseDouble(pairs[i].Value, out v)) return v; } return fb; }
        private static bool TryParseDouble(string s, out double value) { return double.TryParse((s ?? "").Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out value); }
        private static void WriteSection(StreamWriter sw, string name, List<DxfPair> body) { WritePair(sw, 0, "SECTION"); WritePair(sw, 2, name); WritePairs(sw, body); WritePair(sw, 0, "ENDSEC"); }
        private static void WritePairs(StreamWriter sw, List<DxfPair> pairs) { for (int i = 0; i < pairs.Count; i++) WritePair(sw, pairs[i].Code, pairs[i].Value); }
        private static void WritePair(StreamWriter sw, int code, string value) { sw.WriteLine(code.ToString(CultureInfo.InvariantCulture).PadLeft(3)); sw.WriteLine(value ?? ""); }
    }

    // ========================================================================
    // 合并任务调度器（带 DataModel -> 导出文件 精确映射）
    // ========================================================================
    internal static class MergeOrchestrator
    {
        public static bool ExecuteMergeStage(
            string inputRootDir,
            MergeOptions opt,
            EngineMode resolvedEngine,
            string resolvedAcCore,
            Action<string> log,
            Action<int> progress,
            Func<bool> isCancelled)
        {
            if (!Directory.Exists(inputRootDir)) { log("错误：输入目录不存在：" + inputRootDir); return false; }
            if (!Directory.Exists(opt.OutputDirectory)) Directory.CreateDirectory(opt.OutputDirectory);

            Dictionary<string, List<ExportedPageFile>> groups = CollectGroups(inputRootDir, opt);
            if (groups.Count == 0) { log("错误：目录中未找到可合并的 DWG/DXF 文件：" + inputRootDir); return false; }

            int gIdx = 0, okCount = 0;
            foreach (KeyValuePair<string, List<ExportedPageFile>> kv in groups)
            {
                if (isCancelled != null && isCancelled()) return false;
                gIdx++;
                List<ExportedPageFile> items = kv.Value;
                SortExportedItems(items, opt);

                string baseName = string.IsNullOrEmpty(kv.Key) ? opt.OutputBaseName : (opt.OutputBaseName + "_" + kv.Key);
                string outDwg = (opt.OutputFormat == OutputFormatMode.DwgOnly || opt.OutputFormat == OutputFormatMode.BothDwgAndDxf) ? Path.Combine(opt.OutputDirectory, baseName + ".dwg") : "";
                string outDxf = (opt.OutputFormat == OutputFormatMode.DxfOnly || opt.OutputFormat == OutputFormatMode.BothDwgAndDxf) ? Path.Combine(opt.OutputDirectory, baseName + ".dxf") : "";

                log(string.Format("开始合并组 [{0}/{1}]：共 {2} 页 -> {3}", gIdx, groups.Count, items.Count, baseName));

                bool ok;
                if (resolvedEngine == EngineMode.AcadSharpInMemory)
                {
                    ok = RunAcadSharpEngineSafe(items, outDwg, outDxf, opt, log, isCancelled);
                }
                else if (resolvedEngine == EngineMode.AutoCadCoreConsole)
                {
                    ok = AutoCadMergeEngine.Merge(resolvedAcCore, items, outDwg, outDxf, opt, log, isCancelled);
                }
                else
                {
                    ok = PureDxfMergeEngine.Merge(items, outDwg, outDxf, opt, log, isCancelled);
                }

                if (ok)
                {
                    okCount++;
                    if (!string.IsNullOrEmpty(outDwg) && File.Exists(outDwg)) log("已生成 DWG：" + outDwg);
                    if (!string.IsNullOrEmpty(outDxf) && File.Exists(outDxf)) log("已生成 DXF：" + outDxf);
                }
                if (progress != null) progress(Math.Min(100, 20 + (int)(80.0 * gIdx / Math.Max(1, groups.Count))));
            }
            return okCount == groups.Count && okCount > 0;
        }

        // 独立方法包装，延迟 JIT 加载 ACadSharp 程序集，确保缺少 ACadSharp.dll 时其它引擎仍可正常使用
        private static bool RunAcadSharpEngineSafe(
            List<ExportedPageFile> items,
            string outDwg,
            string outDxf,
            MergeOptions opt,
            Action<string> log,
            Func<bool> isCancelled)
        {
            return AcadSharpMergeEngine.Merge(items, outDwg, outDxf, opt, log, isCancelled);
        }

        private static Dictionary<string, List<ExportedPageFile>> CollectGroups(string rootDir, MergeOptions opt)
        {
            Dictionary<string, List<ExportedPageFile>> groups = new Dictionary<string, List<ExportedPageFile>>(StringComparer.OrdinalIgnoreCase);
            List<ExportedPageFile> mapped = new List<ExportedPageFile>();

            // 建立 DataModel 页面索引，便于把导出的 DWG/DXF 文件精确绑定回 EPLAN 顺序与换行标记
            Dictionary<string, PageItem> pageByKey = new Dictionary<string, PageItem>(StringComparer.OrdinalIgnoreCase);
            if (opt.OrderedPages != null)
            {
                for (int i = 0; i < opt.OrderedPages.Count; i++)
                {
                    PageItem pi = opt.OrderedPages[i];
                    if (!pi.IsChecked) continue;
                    string k = EplanDataModelService.NormalizePageKey(pi.FullName);
                    if (!string.IsNullOrEmpty(k) && !pageByKey.ContainsKey(k)) pageByKey[k] = pi;
                }
            }

            if (opt.Source == SourceMode.ExistingFolder && opt.OrderedPages != null && opt.OrderedPages.Count > 0)
            {
                for (int i = 0; i < opt.OrderedPages.Count; i++)
                {
                    PageItem pi = opt.OrderedPages[i];
                    if (pi.IsChecked && !string.IsNullOrEmpty(pi.FilePath) && File.Exists(pi.FilePath))
                    {
                        mapped.Add(new ExportedPageFile
                        {
                            FilePath = pi.FilePath,
                            SeqNo = 0,
                            PickOrderIndex = pi.PickOrderIndex,
                            FullName = pi.FullName,
                            FunctionId = pi.FunctionId,
                            LocationId = pi.LocationId,
                            DocTypeId = pi.DocTypeId,
                            GroupDescription = pi.GroupDescriptionFor(opt.BreakRule),
                            PreviewWidthMm = pi.PreviewWidthMm,
                            PreviewHeightMm = pi.PreviewHeightMm,
                            ForceRowBreak = pi.ForceRowBreak,
                            DisplayTitle = Path.GetFileNameWithoutExtension(pi.FilePath)
                        });
                    }
                }
            }
            else
            {
                string[] allFiles = Directory.GetFiles(rootDir, "*.*", SearchOption.AllDirectories);
                for (int i = 0; i < allFiles.Length; i++)
                {
                    string ext = Path.GetExtension(allFiles[i]).ToLowerInvariant();
                    if (ext != ".dwg" && ext != ".dxf") continue;

                    string fn = Path.GetFileNameWithoutExtension(allFiles[i]);
                    string key = EplanDataModelService.NormalizePageKey(fn);
                    PageItem matched = null;
                    if (!pageByKey.TryGetValue(key, out matched))
                    {
                        // 尝试用子路径拼接匹配（针对按结构建子目录导出的方案）
                        string rel = allFiles[i].Length > rootDir.Length ? allFiles[i].Substring(rootDir.Length).TrimStart('\\', '/') : fn;
                        string relNoExt = Path.ChangeExtension(rel, null);
                        string relKey = EplanDataModelService.NormalizePageKey(relNoExt);
                        foreach (KeyValuePair<string, PageItem> kv in pageByKey)
                        {
                            if (relKey.EndsWith(kv.Key, StringComparison.OrdinalIgnoreCase))
                            {
                                matched = kv.Value;
                                break;
                            }
                        }
                    }

                    ExportedPageFile epf = new ExportedPageFile();
                    epf.FilePath = allFiles[i];
                    epf.DisplayTitle = matched != null ? matched.FullName : fn;
                    if (matched != null)
                    {
                        epf.SeqNo = matched.SeqNo;
                        epf.PickOrderIndex = matched.PickOrderIndex;
                        epf.FullName = matched.FullName;
                        epf.FunctionId = matched.FunctionId;
                        epf.LocationId = matched.LocationId;
                        epf.DocTypeId = matched.DocTypeId;
                        epf.GroupDescription = matched.GroupDescriptionFor(opt.BreakRule);
                        epf.PreviewWidthMm = matched.PreviewWidthMm;
                        epf.PreviewHeightMm = matched.PreviewHeightMm;
                        epf.ForceRowBreak = matched.ForceRowBreak;
                    }
                    mapped.Add(epf);
                }
            }

            if (mapped.Count == 0) return groups;

            if (!opt.GroupBySubfolder)
            {
                groups[""] = mapped;
            }
            else
            {
                string normRoot = Path.GetFullPath(rootDir).TrimEnd('\\', '/');
                for (int i = 0; i < mapped.Count; i++)
                {
                    string dir = Path.GetFullPath(Path.GetDirectoryName(mapped[i].FilePath)).TrimEnd('\\', '/');
                    string rel = "";
                    if (dir.Length > normRoot.Length && dir.StartsWith(normRoot, StringComparison.OrdinalIgnoreCase))
                    {
                        rel = Regex.Replace(dir.Substring(normRoot.Length).TrimStart('\\', '/'), @"[\\/:*?""<>|]", "_");
                    }
                    if (string.IsNullOrEmpty(rel)) rel = "根目录";
                    List<ExportedPageFile> list;
                    if (!groups.TryGetValue(rel, out list)) { list = new List<ExportedPageFile>(); groups[rel] = list; }
                    list.Add(mapped[i]);
                }
            }
            return groups;
        }

        private static void SortExportedItems(List<ExportedPageFile> items, MergeOptions opt)
        {
            NaturalPathComparer nat = new NaturalPathComparer();
            if (opt.BreakRule == RowBreakRule.PickedOrder)
            {
                items.Sort(delegate(ExportedPageFile a, ExportedPageFile b)
                {
                    int c = a.PickOrderIndex.CompareTo(b.PickOrderIndex);
                    if (c != 0) return c;
                    if (a.SeqNo > 0 && b.SeqNo > 0 && a.SeqNo != b.SeqNo) return a.SeqNo.CompareTo(b.SeqNo);
                    return nat.Compare(a.FilePath, b.FilePath);
                });
                return;
            }
            if (opt.BreakRule == RowBreakRule.PageNumberDescending)
            {
                items.Sort(delegate(ExportedPageFile a, ExportedPageFile b)
                {
                    if (a.SeqNo > 0 && b.SeqNo > 0 && a.SeqNo != b.SeqNo) return b.SeqNo.CompareTo(a.SeqNo);
                    return nat.Compare(b.FilePath, a.FilePath);
                });
                return;
            }
            SortMode sort = opt.Sort;
            if (sort == SortMode.EplanPageNumber)
            {
                items.Sort(delegate(ExportedPageFile a, ExportedPageFile b)
                {
                    bool ha = a.SeqNo > 0, hb = b.SeqNo > 0;
                    if (ha && hb && a.SeqNo != b.SeqNo) return a.SeqNo.CompareTo(b.SeqNo);
                    return nat.Compare(a.FilePath, b.FilePath);
                });
            }
            else if (sort == SortMode.NaturalName)
            {
                items.Sort(delegate(ExportedPageFile a, ExportedPageFile b) { return nat.Compare(a.FilePath, b.FilePath); });
            }
            else if (sort == SortMode.OrdinalName)
            {
                items.Sort(delegate(ExportedPageFile a, ExportedPageFile b) { return StringComparer.OrdinalIgnoreCase.Compare(a.FilePath, b.FilePath); });
            }
            else if (sort == SortMode.LastWriteTime)
            {
                items.Sort(delegate(ExportedPageFile a, ExportedPageFile b) { return File.GetLastWriteTimeUtc(a.FilePath).CompareTo(File.GetLastWriteTimeUtc(b.FilePath)); });
            }
        }
    }
}
