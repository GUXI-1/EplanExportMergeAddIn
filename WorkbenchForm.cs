using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Eplan.EplApi.DataModel;

namespace EplanTools.EplAddin.ExportMergeDwgDxf
{
    /// <summary>
    /// EPLAN 2025 原生 API 导出合并工作台主窗体（高分屏 150% DPI 自适应、原生结构树图标+中文结构描述、无阻塞缩略图流式预览）
    /// </summary>
    internal class ExportMergeWorkbenchForm : Form
    {
        private readonly EplanDataModelService _dm = new EplanDataModelService();
        private MergeOptions _opt;
        private float _dpiScale = 1.0f;
        private volatile bool _cancelRequested = false;
        private volatile bool _closeAfterCancel = false;
        private bool _isRunning = false;
        private bool _updatingTreeChecks = false;
        private bool _isOverrideOutDir = false;

        private string _currentProjectPath = "";
        private string _projectDisplayName = "";
        private List<string> _availableSchemes = new List<string>();
        private List<PageItem> _allPages = new List<PageItem>();
        private StringBuilder _logBuffer = new StringBuilder();
        private string _thumbCacheDir = "";
        private System.Windows.Forms.Timer _thumbTimer;
        private Queue<PageItem> _thumbQueue = new Queue<PageItem>();
        private HashSet<string> _thumbAttempted = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private bool _thumbTickBusy = false;
        private int _pickOrderCounter = 0;
        private ImageList _treeIcons;
        private System.Windows.Forms.Timer _countdownTimer;
        private Stopwatch _runStopwatch;
        private double _estimatedTotalSec = 0.0;
        private string _runPhaseText = "";
        private int _runNormalTotal = 0;
        private int _runHeavyTotal = 0;
        private int _runNormalDone = 0;
        private int _runHeavyDone = 0;
        private double _runNormalElapsed = 0.0;
        private double _runHeavyElapsed = 0.0;
        private ExportProgressHud _hud;

        // 顶部工具栏
        private TextBox _txtSearch;
        private Button _btnFilter;
        private Button _btnSelectAll;
        private Button _btnInvertSel;
        private Button _btnClearSel;
        private CheckBox _chkUpdateReports;
        private CheckBox _chkPreviewThumbs;
        private CheckBox _chkKeepAsBlock;
        private ComboBox _cbFormat;
        private Button _btnExportMerge;
        private Button _btnExclude3D;
        private Button _btnSettings;

        // 左侧树工具栏与页面结构树
        private Button _btnExpandAll;
        private Button _btnCollapseAll;
        private Button _btnRowBreak;
        private Button _btnSyncEplanSel;
        private Button _btnImportFolder;
        private TreeView _treePages;

        // 右侧排版栏与画布
        private NumericUpDown _numCols;
        private NumericUpDown _numGapX;
        private NumericUpDown _numGapY;
        private ComboBox _cbBreakRule;
        private ComboBox _cbScaleMode;
        private Button _btnRefresh;
        private CheckBox _chkStructLabels;
        private LayoutPreviewCanvas _canvas;

        // 底部状态栏与折叠日志
        private TextBox _txtLog;
        private ProgressBar _progress;
        private Label _lblCounts;
        private Button _btnFitView;
        private Button _btnZoomIn;
        private Button _btnZoomOut;
        private Button _btnToggleLog;
        private Button _btnAbout;
        private Button _btnCloseOrCancel;
        private IntPtr _customIconHandle = IntPtr.Zero;

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool DestroyIcon(IntPtr hIcon);

        public ExportMergeWorkbenchForm()
            : this("", "", "", "", "")
        {
        }

        public ExportMergeWorkbenchForm(string initialFilter, string initialSelect, string overrideOutDir, string overrideOutName, string overrideEngine)
        {
            _opt = MergeOptions.Load();
            if (!string.IsNullOrEmpty(overrideEngine))
            {
                string eng = overrideEngine.Trim().ToLowerInvariant();
                if (eng == "acadsharp") _opt.Engine = EngineMode.AcadSharpInMemory;
                else if (eng == "autocad") _opt.Engine = EngineMode.AutoCadCoreConsole;
                else if (eng == "dxf") _opt.Engine = EngineMode.PureDxfEngine;
                else if (eng == "auto") _opt.Engine = EngineMode.Auto;
            }
            using (Graphics g = this.CreateGraphics())
            {
                _dpiScale = Math.Max(1.0f, g.DpiX / 96.0f);
            }
            InitializeUi();
            ApplyOptionsToUi();
            LoadInitialData();

            if (!string.IsNullOrEmpty(overrideOutDir))
            {
                _opt.OutputDirectory = overrideOutDir.Trim();
                _isOverrideOutDir = true;
            }
            if (!string.IsNullOrEmpty(overrideOutName)) _opt.OutputBaseName = overrideOutName.Trim();

            if (!string.IsNullOrEmpty(initialFilter))
            {
                _txtSearch.Text = initialFilter.Trim();
                RebuildTree(_txtSearch.Text.Trim());
            }

            if (!string.IsNullOrEmpty(initialSelect))
            {
                string[] tokens = initialSelect.Split(new char[] { ',', ';', '|' }, StringSplitOptions.RemoveEmptyEntries);
                int hitCount = 0;
                for (int i = 0; i < _allPages.Count; i++)
                {
                    bool matched = false;
                    for (int t = 0; t < tokens.Length; t++)
                    {
                        string tk = tokens[t].Trim();
                        if (tk.Length > 0 && MatchesKeyword(_allPages[i], tk)) { matched = true; break; }
                    }
                    _allPages[i].IsChecked = matched;
                    if (matched)
                    {
                        _allPages[i].PickOrderIndex = ++_pickOrderCounter;
                        hitCount++;
                    }
                }
                RebuildTree(_txtSearch.Text.Trim());
                RefreshCanvasPreview();
                _canvas.FitToView();
                if (hitCount > 0 && _chkPreviewThumbs.Checked) LoadMissingThumbnailsForChecked(false);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_thumbTimer != null)
                {
                    try { _thumbTimer.Stop(); _thumbTimer.Dispose(); } catch { }
                    _thumbTimer = null;
                }
                if (_treeIcons != null)
                {
                    try { _treeIcons.Dispose(); } catch { }
                    _treeIcons = null;
                }
                if (_customIconHandle != IntPtr.Zero)
                {
                    try { DestroyIcon(_customIconHandle); } catch { }
                    _customIconHandle = IntPtr.Zero;
                }
                DisposeThumbnails();
                if (!string.IsNullOrEmpty(_thumbCacheDir) && Directory.Exists(_thumbCacheDir))
                {
                    try { Directory.Delete(_thumbCacheDir, true); } catch { }
                }
            }
            base.Dispose(disposing);
        }

        private void DisposeThumbnails()
        {
            for (int i = 0; i < _allPages.Count; i++)
            {
                if (_allPages[i].Thumbnail != null)
                {
                    try { _allPages[i].Thumbnail.Dispose(); } catch { }
                    _allPages[i].Thumbnail = null;
                }
            }
        }

        private int S(int px) { return (int)Math.Round(px * _dpiScale); }

        private Button MakeToolBtn(string text, bool primary)
        {
            Button btn = new Button();
            btn.Text = text;
            btn.AutoSize = true;
            btn.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            btn.Padding = new Padding(S(8), S(2), S(8), S(2));
            btn.Margin = new Padding(S(2), S(3), S(2), S(3));
            btn.FlatStyle = FlatStyle.Flat;
            if (primary)
            {
                btn.BackColor = Color.FromArgb(0, 120, 212);
                btn.ForeColor = Color.White;
                btn.FlatAppearance.BorderSize = 0;
                btn.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold);
            }
            else
            {
                btn.BackColor = Color.White;
                btn.ForeColor = Color.FromArgb(40, 48, 60);
                btn.FlatAppearance.BorderColor = Color.FromArgb(205, 212, 222);
                btn.FlatAppearance.BorderSize = 1;
            }
            return btn;
        }

        private Panel MakeStepNumeric(string labelText, out NumericUpDown numCtrl, int min, int max, int val)
        {
            FlowLayoutPanel p = new FlowLayoutPanel();
            p.AutoSize = true;
            p.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            p.WrapContents = false;
            p.Margin = new Padding(S(2), S(1), S(4), S(1));
            p.Padding = new Padding(0);

            Label lbl = new Label { Text = labelText, AutoSize = true, Margin = new Padding(0, S(6), S(2), 0) };
            NumericUpDown num = new NumericUpDown
            {
                Minimum = min,
                Maximum = max,
                Value = Math.Max(min, Math.Min(max, val)),
                Width = S(46),
                Margin = new Padding(0, S(3), S(2), S(2))
            };
            Button btnPlus = new Button
            {
                Text = "+",
                Width = S(22),
                Height = S(23),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                Margin = new Padding(0, S(2), S(1), S(2))
            };
            btnPlus.FlatAppearance.BorderColor = Color.FromArgb(205, 212, 222);
            Button btnMinus = new Button
            {
                Text = "-",
                Width = S(22),
                Height = S(23),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                Margin = new Padding(0, S(2), 0, S(2))
            };
            btnMinus.FlatAppearance.BorderColor = Color.FromArgb(205, 212, 222);

            btnPlus.Click += delegate { if (num.Value < num.Maximum) num.Value += 1; };
            btnMinus.Click += delegate { if (num.Value > num.Minimum) num.Value -= 1; };

            p.Controls.AddRange(new Control[] { lbl, num, btnPlus, btnMinus });
            numCtrl = num;
            return p;
        }

        private ImageList BuildTreeIcons()
        {
            int sz = S(16);
            ImageList il = new ImageList();
            il.ColorDepth = ColorDepth.Depth32Bit;
            il.ImageSize = new Size(sz, sz);

            // 0: 项目根节点（深蓝项目图标）
            il.Images.Add(DrawFolderIcon(sz, Color.FromArgb(26, 108, 186), Color.FromArgb(215, 234, 252)));
            // 1: 高层代号 =（暖橙）
            il.Images.Add(DrawFolderIcon(sz, Color.FromArgb(210, 128, 22), Color.FromArgb(255, 238, 206)));
            // 2: 安装地点/位置代号 ++/+（青蓝电柜）
            il.Images.Add(DrawFolderIcon(sz, Color.FromArgb(28, 134, 154), Color.FromArgb(214, 242, 246)));
            // 3: 文档类型 &（琥珀色文档夹）
            il.Images.Add(DrawFolderIcon(sz, Color.FromArgb(196, 112, 24), Color.FromArgb(253, 232, 204)));
            // 4: 原理图页（白底蓝线）
            il.Images.Add(DrawPageIcon(sz, Color.FromArgb(0, 120, 212), false));
            // 5: 报表页（白底绿表）
            il.Images.Add(DrawPageIcon(sz, Color.FromArgb(24, 138, 72), true));
            return il;
        }

        private static Bitmap DrawFolderIcon(int sz, Color stroke, Color fill)
        {
            Bitmap bmp = new Bitmap(sz, sz);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);
                float pad = sz * 0.12f;
                float w = sz - pad * 2;
                float h = sz - pad * 2.4f;
                using (Brush b = new SolidBrush(fill))
                using (Pen p = new Pen(stroke, Math.Max(1f, sz / 14f)))
                {
                    g.FillRectangle(b, pad, pad + h * 0.18f, w, h * 0.82f);
                    g.FillRectangle(b, pad, pad, w * 0.48f, h * 0.25f);
                    g.DrawRectangle(p, pad, pad + h * 0.18f, w, h * 0.82f);
                    g.DrawLine(p, pad, pad, pad + w * 0.45f, pad);
                }
            }
            return bmp;
        }

        private static Bitmap DrawPageIcon(int sz, Color accent, bool isReport)
        {
            Bitmap bmp = new Bitmap(sz, sz);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);
                float x = sz * 0.16f;
                float y = sz * 0.08f;
                float w = sz * 0.68f;
                float h = sz * 0.84f;
                using (Pen border = new Pen(Color.FromArgb(120, 135, 152), Math.Max(1f, sz / 15f)))
                using (Pen line = new Pen(accent, Math.Max(1f, sz / 14f)))
                {
                    g.FillRectangle(Brushes.White, x, y, w, h);
                    g.DrawRectangle(border, x, y, w, h);
                    if (isReport)
                    {
                        g.DrawLine(line, x + w * 0.18f, y + h * 0.28f, x + w * 0.82f, y + h * 0.28f);
                        g.DrawLine(line, x + w * 0.18f, y + h * 0.50f, x + w * 0.82f, y + h * 0.50f);
                        g.DrawLine(line, x + w * 0.18f, y + h * 0.72f, x + w * 0.82f, y + h * 0.72f);
                    }
                    else
                    {
                        g.DrawLine(line, x + w * 0.22f, y + h * 0.28f, x + w * 0.78f, y + h * 0.28f);
                        g.DrawLine(line, x + w * 0.35f, y + h * 0.28f, x + w * 0.35f, y + h * 0.74f);
                        g.DrawLine(line, x + w * 0.65f, y + h * 0.28f, x + w * 0.65f, y + h * 0.74f);
                    }
                }
            }
            return bmp;
        }

        private void InitializeUi()
        {
            this.SuspendLayout();
            this.Text = "导出合并 DWG / DXF 工作台（EPLAN 2025 原生 API 插件版）";
            this.AutoScaleMode = AutoScaleMode.None;
            this.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular);
            this.BackColor = Color.FromArgb(245, 247, 250);
            this.StartPosition = FormStartPosition.CenterScreen;
            TryAssignWindowLogo();

            Rectangle wa = Screen.PrimaryScreen.WorkingArea;
            this.ClientSize = new Size(Math.Min(S(1160), (int)(wa.Width * 0.90)), Math.Min(S(740), (int)(wa.Height * 0.88)));
            this.MinimumSize = new Size(Math.Min(S(940), wa.Width - S(40)), Math.Min(S(580), wa.Height - S(40)));

            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 4;
            root.Padding = new Padding(S(6), S(4), S(6), S(4));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, S(42)));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, S(38)));
            this.Controls.Add(root);

            // ---------------- 1. 顶部主工具栏 ----------------
            TableLayoutPanel topBar = new TableLayoutPanel();
            topBar.Dock = DockStyle.Fill;
            topBar.AutoSize = true;
            topBar.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            topBar.ColumnCount = 2;
            topBar.RowCount = 1;
            topBar.BackColor = Color.FromArgb(250, 251, 253);
            topBar.Padding = new Padding(S(4), S(2), S(4), S(2));
            topBar.Margin = new Padding(0, 0, 0, S(4));
            topBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            topBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            topBar.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            FlowLayoutPanel topLeft = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = false, WrapContents = false, Margin = new Padding(0) };
            Label lblSearch = new Label { Text = "搜索", AutoSize = true, Margin = new Padding(S(2), S(7), S(4), 0) };
            _txtSearch = new TextBox { Width = S(116), Margin = new Padding(0, S(4), S(4), S(3)) };
            _txtSearch.KeyDown += delegate(object s, KeyEventArgs e) { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; RebuildTree(_txtSearch.Text.Trim()); } };

            _btnFilter = MakeToolBtn("筛选", false);
            _btnSelectAll = MakeToolBtn("全选", false);
            _btnInvertSel = MakeToolBtn("反选", false);
            _btnClearSel = MakeToolBtn("清空", false);

            _chkUpdateReports = new CheckBox { Text = "更新报表", AutoSize = true, Margin = new Padding(S(8), S(6), S(4), 0) };
            _chkPreviewThumbs = new CheckBox { Text = "预览图纸", AutoSize = true, Checked = true, Margin = new Padding(S(4), S(6), S(4), 0) };
            _chkKeepAsBlock = new CheckBox { Text = "图纸成块", AutoSize = true, Checked = true, Margin = new Padding(S(4), S(6), S(4), 0) };

            Label lblFmt = new Label { Text = "格式", AutoSize = true, Margin = new Padding(S(6), S(7), S(3), 0) };
            _cbFormat = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = S(88), Margin = new Padding(0, S(4), S(6), S(3)) };
            _cbFormat.Items.AddRange(new object[] { "DWG", "DXF", "DWG + DXF" });
            _cbFormat.SelectedIndex = 0;

            _btnExportMerge = MakeToolBtn("导出合并 DWG", true);
            _btnExclude3D = MakeToolBtn("去3D布局", false);
            _btnExclude3D.Padding = new Padding(S(6), S(2), S(6), S(2));
            _cbFormat.SelectedIndexChanged += delegate
            {
                _btnExportMerge.Text = _cbFormat.SelectedIndex == 1 ? "导出合并 DXF"
                    : (_cbFormat.SelectedIndex == 2 ? "导出合并 DWG+DXF" : "导出合并 DWG");
            };

            topLeft.Controls.AddRange(new Control[]
            {
                lblSearch, _txtSearch, _btnFilter, _btnSelectAll, _btnInvertSel, _btnClearSel,
                _chkUpdateReports, _chkPreviewThumbs, _chkKeepAsBlock, lblFmt, _cbFormat, _btnExportMerge, _btnExclude3D
            });

            FlowLayoutPanel topRight = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, Margin = new Padding(0) };
            _btnSettings = MakeToolBtn("高级设置", false);
            Label lblBadge = new Label
            {
                Text = "API 原生免费版",
                AutoSize = true,
                ForeColor = Color.FromArgb(16, 137, 62),
                Font = new Font("Microsoft YaHei UI", 8.5F, FontStyle.Bold),
                Margin = new Padding(S(6), S(7), S(4), 0)
            };
            topRight.Controls.Add(_btnSettings);
            topRight.Controls.Add(lblBadge);

            topBar.Controls.Add(topLeft, 0, 0);
            topBar.Controls.Add(topRight, 1, 0);
            root.Controls.Add(topBar, 0, 0);

            // ---------------- 2. 中部左右分栏（SplitContainer） ----------------
            SplitContainer split = new SplitContainer();
            split.Size = new Size(Math.Max(S(920), this.ClientSize.Width - S(16)), S(520));
            split.Dock = DockStyle.Fill;
            split.Orientation = Orientation.Vertical;
            split.SplitterWidth = S(5);
            split.Panel1MinSize = S(240);
            split.Panel2MinSize = S(420);
            split.SplitterDistance = S(340);
            root.Controls.Add(split, 0, 1);

            // 左侧：工具按钮 + 项目页面树（含中文结构描述与图标）
            TableLayoutPanel leftPane = new TableLayoutPanel();
            leftPane.Dock = DockStyle.Fill;
            leftPane.ColumnCount = 1;
            leftPane.RowCount = 2;
            leftPane.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            leftPane.RowStyles.Add(new RowStyle(SizeType.Absolute, S(36)));
            leftPane.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            split.Panel1.Controls.Add(leftPane);

            FlowLayoutPanel leftToolBar = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = false, WrapContents = false, Margin = new Padding(0, 0, 0, S(2)) };
            _btnExpandAll = MakeToolBtn("展开页", false);
            _btnCollapseAll = MakeToolBtn("折叠页", false);
            _btnRowBreak = MakeToolBtn("换行标记", false);
            _btnSyncEplanSel = MakeToolBtn("同步选中", false);
            _btnImportFolder = MakeToolBtn("文件夹", false);
            Button[] lBtns = new Button[] { _btnExpandAll, _btnCollapseAll, _btnRowBreak, _btnSyncEplanSel, _btnImportFolder };
            for (int i = 0; i < lBtns.Length; i++) lBtns[i].Padding = new Padding(S(4), S(2), S(4), S(2));
            leftToolBar.Controls.AddRange(lBtns);
            leftPane.Controls.Add(leftToolBar, 0, 0);

            _treeIcons = BuildTreeIcons();
            _treePages = new TreeView();
            _treePages.Dock = DockStyle.Fill;
            _treePages.CheckBoxes = true;
            _treePages.HideSelection = false;
            _treePages.ShowLines = true;
            _treePages.BorderStyle = BorderStyle.FixedSingle;
            _treePages.BackColor = Color.White;
            _treePages.ImageList = _treeIcons;
            _treePages.ItemHeight = S(22);

            ContextMenuStrip treeMenu = new ContextMenuStrip();
            treeMenu.Items.Add("仅勾选当前分支", null, OnCheckOnlySelectedBranch);
            treeMenu.Items.Add("取消勾选 3D 布局/模型视图页（加速导出）", null, OnExclude3DLayoutPages);
            treeMenu.Items.Add("切换当前页手动换行标记", null, OnToggleRowBreakClicked);
            treeMenu.Items.Add("同步 EPLAN 页导航器选中页", null, OnSyncEplanSelectionClicked);
            _treePages.ContextMenuStrip = treeMenu;
            _treePages.NodeMouseClick += delegate(object s, TreeNodeMouseClickEventArgs ev)
            {
                if (ev.Button == MouseButtons.Right && ev.Node != null) _treePages.SelectedNode = ev.Node;
            };
            leftPane.Controls.Add(_treePages, 0, 1);

            // 右侧：排版参数栏 + 实时预览画布
            TableLayoutPanel rightPane = new TableLayoutPanel();
            rightPane.Dock = DockStyle.Fill;
            rightPane.ColumnCount = 1;
            rightPane.RowCount = 2;
            rightPane.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            rightPane.RowStyles.Add(new RowStyle(SizeType.Absolute, S(36)));
            rightPane.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            split.Panel2.Controls.Add(rightPane);

            FlowLayoutPanel rightToolBar = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = false, WrapContents = false, Margin = new Padding(0, 0, 0, S(2)) };
            Panel pCols = MakeStepNumeric("列数", out _numCols, 1, 200, 10);
            Panel pGapX = MakeStepNumeric("列距", out _numGapX, 0, 5000, 10);
            Panel pGapY = MakeStepNumeric("行距", out _numGapY, 0, 5000, 10);

            Label lblSort = new Label { Text = "排序", AutoSize = true, Margin = new Padding(S(2), S(7), S(2), 0) };
            _cbBreakRule = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = S(104), Margin = new Padding(0, S(4), S(3), S(2)) };
            _cbBreakRule.Items.AddRange(new object[]
            {
                "位置代号分行",
                "高层代号分行",
                "文档类型分行",
                "连续网格排列",
                "勾选先后排序",
                "按页码降序",
                "横向单行排列",
                "纵向单列排列",
                "多布局选项卡"
            });

            Label lblMode = new Label { Text = "模式", AutoSize = true, Margin = new Padding(S(2), S(7), S(2), 0) };
            _cbScaleMode = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = S(78), Margin = new Padding(0, S(4), S(3), S(2)) };
            _cbScaleMode.Items.AddRange(new object[] { "A3 等高", "A3 等宽", "保持原尺寸" });

            _btnRefresh = MakeToolBtn("刷新", false);
            _btnRefresh.Padding = new Padding(S(5), S(2), S(5), S(2));
            _chkStructLabels = new CheckBox
            {
                Text = "左侧标结构",
                AutoSize = true,
                Checked = true,
                Margin = new Padding(S(4), S(6), S(2), 0)
            };
            ToolTip tipStruct = new ToolTip();
            tipStruct.SetToolTip(_chkStructLabels, "在预览区及导出的 CAD 图纸左侧标注结构标识符（如 =LCD++MP1），独立图层 EPLAN_STRUCTURE_LABEL 可一键开关");
            rightToolBar.Controls.AddRange(new Control[] { pCols, pGapX, pGapY, lblSort, _cbBreakRule, lblMode, _cbScaleMode, _btnRefresh, _chkStructLabels });
            rightPane.Controls.Add(rightToolBar, 0, 0);

            Panel canvasFrame = new Panel { Dock = DockStyle.Fill, BorderStyle = BorderStyle.FixedSingle, Padding = new Padding(0) };
            _canvas = new LayoutPreviewCanvas { Dock = DockStyle.Fill };
            canvasFrame.Controls.Add(_canvas);
            rightPane.Controls.Add(canvasFrame, 0, 1);

            // ---------------- 3. 折叠式运行日志与进度条 ----------------
            TableLayoutPanel logZone = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1, RowCount = 2, Margin = new Padding(0, S(2), 0, S(2)) };
            logZone.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            logZone.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            logZone.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            _progress = new ProgressBar { Dock = DockStyle.Fill, Height = S(10), Visible = false, Margin = new Padding(0, 0, 0, S(3)) };
            _txtLog = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                Height = S(110),
                Font = new Font("Consolas", 8.5F),
                BackColor = Color.White,
                Visible = false
            };
            logZone.Controls.Add(_progress, 0, 0);
            logZone.Controls.Add(_txtLog, 0, 1);
            root.Controls.Add(logZone, 0, 2);

            // ---------------- 4. 底部状态栏 ----------------
            TableLayoutPanel statusBar = new TableLayoutPanel();
            statusBar.Dock = DockStyle.Fill;
            statusBar.AutoSize = true;
            statusBar.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            statusBar.ColumnCount = 3;
            statusBar.RowCount = 1;
            statusBar.Margin = new Padding(0, S(2), 0, 0);
            statusBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            statusBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            statusBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            statusBar.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _lblCounts = new Label
            {
                Text = "共 0 个页面   已选 0 个",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(S(2), S(7), S(12), S(2))
            };
            Label lblHint = new Label
            {
                Text = "列数(个) 列距/行距(mm) | 滚轮滚动 / Ctrl+滚轮缩放 / 拖拽平移",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                ForeColor = Color.FromArgb(115, 125, 140),
                Margin = new Padding(S(4), S(7), S(4), S(2))
            };

            FlowLayoutPanel statusBtns = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0) };
            _btnFitView = MakeToolBtn("全屏", false);
            _btnZoomIn = MakeToolBtn("放大", false);
            _btnZoomOut = MakeToolBtn("缩小", false);
            _btnToggleLog = MakeToolBtn("日志", false);
            _btnAbout = MakeToolBtn("关于", false);
            _btnCloseOrCancel = MakeToolBtn("关闭", false);
            statusBtns.Controls.AddRange(new Control[] { _btnFitView, _btnZoomIn, _btnZoomOut, _btnToggleLog, _btnAbout, _btnCloseOrCancel });

            statusBar.Controls.Add(_lblCounts, 0, 0);
            statusBar.Controls.Add(lblHint, 1, 0);
            statusBar.Controls.Add(statusBtns, 2, 0);
            root.Controls.Add(statusBar, 0, 3);

            // 事件绑定
            _btnFilter.Click += delegate { RebuildTree(_txtSearch.Text.Trim()); };
            _btnSelectAll.Click += delegate { SetAllPagesChecked(true); };
            _btnInvertSel.Click += delegate { InvertPagesChecked(); };
            _btnClearSel.Click += delegate { SetAllPagesChecked(false); };
            _btnExpandAll.Click += delegate { _treePages.ExpandAll(); };
            _btnCollapseAll.Click += delegate
            {
                _treePages.CollapseAll();
                if (_treePages.Nodes.Count > 0) _treePages.Nodes[0].Expand();
            };
            _btnRowBreak.Click += OnToggleRowBreakClicked;
            _btnSyncEplanSel.Click += OnSyncEplanSelectionClicked;
            _btnImportFolder.Click += OnImportFolderClicked;
            _btnSettings.Click += OnOpenSettingsClicked;
            _btnRefresh.Click += delegate { LoadInitialData(); };
            _btnExportMerge.Click += OnExportMergeClicked;
            _btnExclude3D.Click += OnExclude3DLayoutPages;
            _canvas.ViewportChanged += delegate
            {
                if (_chkPreviewThumbs.Checked && !_isRunning) LoadMissingThumbnailsForChecked(false);
            };

            _treePages.AfterCheck += OnTreeAfterCheck;
            _treePages.AfterSelect += delegate(object s, TreeViewEventArgs ev)
            {
                PageItem pi = ev.Node != null ? (ev.Node.Tag as PageItem) : null;
                if (pi != null && pi.IsChecked) _canvas.SelectAndFocusPage(pi);
            };
            _numCols.ValueChanged += delegate { RefreshCanvasPreview(); };
            _numGapX.ValueChanged += delegate { RefreshCanvasPreview(); };
            _numGapY.ValueChanged += delegate { RefreshCanvasPreview(); };
            _cbBreakRule.SelectedIndexChanged += delegate { RefreshCanvasPreview(); };
            _cbScaleMode.SelectedIndexChanged += delegate { RefreshCanvasPreview(); };
            _chkPreviewThumbs.CheckedChanged += OnThumbnailsToggled;
            _chkStructLabels.CheckedChanged += delegate
            {
                _opt.AddStructureLabels = _chkStructLabels.Checked;
                _canvas.ShowStructureLabels = _chkStructLabels.Checked;
                RefreshCanvasPreview();
                _canvas.FitToView();
            };

            _btnFitView.Click += delegate { _canvas.FitToView(); };
            _btnZoomIn.Click += delegate { _canvas.ZoomBy(1.25f); };
            _btnZoomOut.Click += delegate { _canvas.ZoomBy(0.8f); };
            _btnToggleLog.Click += delegate { _txtLog.Visible = !_txtLog.Visible; };
            _btnAbout.Click += delegate { ShowAboutTutorialDialog(); };
            _btnCloseOrCancel.Click += delegate
            {
                if (_isRunning)
                {
                    _cancelRequested = true;
                    _btnCloseOrCancel.Enabled = false;
                    _btnCloseOrCancel.Text = "正在取消...";
                    _runPhaseText = "正在取消（等待当前批完成）";
                    RefreshRunningCountdownLabel();
                    AppendLog("正在取消当前导出合并任务（当前批完成后立即停止）...");
                }
                else
                {
                    this.Close();
                }
            };

            this.FormClosing += delegate(object s, FormClosingEventArgs ev)
            {
                if (_isRunning)
                {
                    if (_closeAfterCancel)
                    {
                        ev.Cancel = true;
                        return;
                    }
                    DialogResult dr = MessageBox.Show(
                        this,
                        "当前正在执行导出合并任务，确定要取消任务并关闭窗口吗？\r\n\r\n" +
                        "• 点“是(Y)”：取消任务并在当前批完成后自动关闭窗口\r\n" +
                        "• 点“否(N)”：最小化窗口到后台继续导出\r\n" +
                        "• 点“取消”：留在此界面继续查看",
                        "确认关闭",
                        MessageBoxButtons.YesNoCancel,
                        MessageBoxIcon.Question);
                    if (dr == DialogResult.Yes)
                    {
                        _cancelRequested = true;
                        _closeAfterCancel = true;
                        _btnCloseOrCancel.Enabled = false;
                        _btnCloseOrCancel.Text = "正在取消...";
                        _runPhaseText = "正在取消并准备关闭...";
                        RefreshRunningCountdownLabel();
                        AppendLog("用户确认关闭：正在取消任务，当前批完成后将自动关闭窗口...");
                        ev.Cancel = true;
                    }
                    else if (dr == DialogResult.No)
                    {
                        ev.Cancel = true;
                        this.WindowState = FormWindowState.Minimized;
                    }
                    else
                    {
                        ev.Cancel = true;
                    }
                }
            };

            this.Resize += delegate
            {
                if (_hud != null)
                {
                    _hud.SetVisible(this.WindowState != FormWindowState.Minimized);
                }
            };

            _thumbTimer = new System.Windows.Forms.Timer();
            _thumbTimer.Interval = 35;
            _thumbTimer.Tick += OnThumbTimerTick;

            _countdownTimer = new System.Windows.Forms.Timer();
            _countdownTimer.Interval = 1000;
            _countdownTimer.Tick += delegate { RefreshRunningCountdownLabel(); };

            this.ResumeLayout(true);
        }

        private void TryAssignWindowLogo()
        {
            try
            {
                using (Bitmap bmp = new Bitmap(32, 32))
                using (Graphics g = Graphics.FromImage(bmp))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.Clear(Color.Transparent);
                    using (LinearGradientBrush bg = new LinearGradientBrush(
                        new Rectangle(2, 2, 28, 28),
                        Color.FromArgb(15, 108, 189),
                        Color.FromArgb(0, 139, 139),
                        45f))
                    using (GraphicsPath path = new GraphicsPath())
                    {
                        int r = 6;
                        path.AddArc(2, 2, r * 2, r * 2, 180, 90);
                        path.AddArc(30 - r * 2, 2, r * 2, r * 2, 270, 90);
                        path.AddArc(30 - r * 2, 30 - r * 2, r * 2, r * 2, 0, 90);
                        path.AddArc(2, 30 - r * 2, r * 2, r * 2, 90, 90);
                        path.CloseFigure();
                        g.FillPath(bg, path);
                    }
                    using (Brush wBr = new SolidBrush(Color.FromArgb(245, 255, 255, 255)))
                    using (Brush bBr = new SolidBrush(Color.FromArgb(189, 224, 254)))
                    using (Brush yBr = new SolidBrush(Color.FromArgb(255, 183, 3)))
                    using (Pen arrPen = new Pen(Color.FromArgb(11, 37, 69), 1.8f))
                    {
                        g.FillRectangle(wBr, 6, 6, 9, 7);
                        g.FillRectangle(bBr, 17, 6, 9, 7);
                        g.FillRectangle(bBr, 6, 15, 9, 7);
                        g.FillRectangle(wBr, 17, 15, 9, 7);
                        g.FillRectangle(yBr, 6, 24, 20, 4);
                        g.DrawLine(arrPen, 12, 26, 21, 26);
                    }
                    _customIconHandle = bmp.GetHicon();
                    this.Icon = (Icon)Icon.FromHandle(_customIconHandle).Clone();
                }
            }
            catch { }
        }

        private void ShowAboutTutorialDialog()
        {
            using (Form dlg = new Form())
            {
                dlg.Text = "关于 & 使用教程 — 导出合并 DWG / DXF 工作台";
                dlg.AutoScaleMode = AutoScaleMode.None;
                dlg.Font = new Font("Microsoft YaHei UI", 9F);
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                dlg.MaximizeBox = false;
                dlg.MinimizeBox = false;
                dlg.BackColor = Color.FromArgb(248, 250, 252);
                dlg.ClientSize = new Size(S(680), S(560));
                if (this.Icon != null) dlg.Icon = this.Icon;

                TableLayoutPanel layout = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    ColumnCount = 1,
                    RowCount = 3,
                    Padding = new Padding(S(14))
                };
                layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
                layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
                layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                dlg.Controls.Add(layout);

                Panel header = new Panel
                {
                    Dock = DockStyle.Fill,
                    Height = S(62),
                    BackColor = Color.FromArgb(236, 244, 252),
                    Margin = new Padding(0, 0, 0, S(10)),
                    Padding = new Padding(S(12), S(8), S(12), S(8))
                };
                Label lblTitle = new Label
                {
                    Text = "导出合并 DWG / DXF 工作台（EPLAN 2025 原生 API 免费版）",
                    AutoSize = true,
                    Location = new Point(S(12), S(8)),
                    Font = new Font("Microsoft YaHei UI", 11F, FontStyle.Bold),
                    ForeColor = Color.FromArgb(15, 108, 189)
                };
                Label lblContact = new Label
                {
                    Text = "技术支持与定制联系：QQ 419784385   |   手机 18898342660",
                    AutoSize = true,
                    Location = new Point(S(12), S(34)),
                    Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold),
                    ForeColor = Color.FromArgb(180, 56, 24)
                };
                header.Controls.Add(lblTitle);
                header.Controls.Add(lblContact);
                layout.Controls.Add(header, 0, 0);

                TextBox txtGuide = new TextBox
                {
                    Dock = DockStyle.Fill,
                    Multiline = true,
                    ReadOnly = true,
                    ScrollBars = ScrollBars.Vertical,
                    BackColor = Color.White,
                    BorderStyle = BorderStyle.FixedSingle,
                    Font = new Font("Microsoft YaHei UI", 9.2F),
                    Text =
                        "一、打开插件\r\n" +
                        "  1. 功能区：顶部【自定义工具】→【图纸导出合并】→【导出合并 DWG/DXF】。\r\n" +
                        "  2. 右键菜单：在左侧【页导航器】任意项目/分支/页面上右键 →【导出合并DWG/DXF】。\r\n\r\n" +
                        "二、页面筛选与勾选\r\n" +
                        "  1. 搜索/筛选：输入页号、页面描述或结构代号关键字后回车或点【筛选】。\r\n" +
                        "  2. 批量勾选：【全选】/【反选】/【清空】；也可先在 EPLAN 页导航器选好页面，再点【同步选中】。\r\n" +
                        "  3. 极速导出提示：【去3D布局】可一键取消勾选耗时极高的 3D 模型视图页（普通原理图与报表不受影响，导出速度可提升数倍）。\r\n" +
                        "  4. 文件夹模式：点【文件夹】可直接选择已导出的散页 DWG/DXF 目录进行离线合并。\r\n\r\n" +
                        "三、排版参数与实时预览\r\n" +
                        "  1. 列数 / 列距 / 行距：控制每行排布页数及图纸间水平/垂直间距（单位 mm）。\r\n" +
                        "  2. 排序与分行：支持按位置代号、高层代号、文档类型自动分行，或连续网格、页码降序、横向单行、纵向单列、多布局选项卡。\r\n" +
                        "  3. 缩放模式：支持【A3 等高】、【A3 等宽】、【保持原尺寸】，合并时按真实图框尺寸对齐，保证纵向列与横向行整齐对齐。\r\n" +
                        "  4. 换行标记：在左侧树选中节点后点【换行标记】（或右键菜单），可强制该页起另起一行。\r\n" +
                        "  5. 左侧标结构：勾选后会在预览区及导出 CAD 左侧标注结构标识符与中文结构描述（独立图层 EPLAN_STRUCTURE_LABEL，可在 CAD 中一键开关）。\r\n" +
                        "  6. 图纸成块：勾选后每页封装为独立块（EPLAN_PG_####），100% 几何保真、不串页；取消勾选则合并为散图。\r\n" +
                        "  7. 画布操作：Ctrl+滚轮缩放、内容超屏时滚轮上下滚动与拖拽平移、双击单页居中放大、双击空白处【全屏】复位。\r\n\r\n" +
                        "四、导出合并与高级设置\r\n" +
                        "  1. 格式支持：可选 DWG、DXF 或 DWG + DXF 双格式同时输出；勾选【更新报表】可在导出前自动刷新项目报表。\r\n" +
                        "  2. 高级设置：可配置输出目录、输出文件名、EPLAN 导出方案、导出语言、目标 CAD 版本（2000~2018）、合并引擎（默认 ACadSharp 免 CAD 极速引擎 / AutoCAD Core Console / 纯代码 DXF）及导出前临时托管方案参数。\r\n" +
                        "  3. 倒计时与取消：状态栏与独立浮动进度窗实时显示预计剩余时间与已用时间；随时可点【取消任务】中断，或点右上角 × 选择取消关闭或最小化到后台继续导出。\r\n\r\n" +
                        "五、联系方式\r\n" +
                        "  • QQ：419784385\r\n" +
                        "  • 手机：18898342660"
                };
                txtGuide.SelectionStart = 0;
                txtGuide.SelectionLength = 0;
                layout.Controls.Add(txtGuide, 0, 1);

                FlowLayoutPanel footer = new FlowLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    FlowDirection = FlowDirection.RightToLeft,
                    AutoSize = true,
                    Margin = new Padding(0, S(10), 0, 0)
                };
                Button btnOk = MakeToolBtn("关闭", true);
                btnOk.Click += delegate { dlg.Close(); };
                Button btnCopy = MakeToolBtn("复制联系方式", false);
                btnCopy.Click += delegate
                {
                    try
                    {
                        Clipboard.SetText("QQ:419784385  手机:18898342660");
                        MessageBox.Show(dlg, "已复制联系方式：QQ:419784385  手机:18898342660", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch { }
                };
                footer.Controls.Add(btnOk);
                footer.Controls.Add(btnCopy);
                layout.Controls.Add(footer, 0, 2);

                dlg.ShowDialog(this);
            }
        }

        private void ApplyOptionsToUi()
        {
            _cbFormat.SelectedIndex = Math.Max(0, Math.Min(2, (int)_opt.OutputFormat));
            _chkUpdateReports.Checked = _opt.UpdateReportsBeforeExport;
            _chkPreviewThumbs.Checked = _opt.EnableThumbnails;
            _chkKeepAsBlock.Checked = !_opt.ExplodePageBlocks;
            _chkStructLabels.Checked = _opt.AddStructureLabels;
            _canvas.ShowStructureLabels = _opt.AddStructureLabels;
            _numCols.Value = Math.Max(1, Math.Min(200, _opt.GridColumns));
            _numGapX.Value = (decimal)Math.Max(0, Math.Min(5000, _opt.GapX));
            _numGapY.Value = (decimal)Math.Max(0, Math.Min(5000, _opt.GapY));
            _cbBreakRule.SelectedIndex = Math.Max(0, Math.Min(8, (int)_opt.BreakRule));
            _cbScaleMode.SelectedIndex = Math.Max(0, Math.Min(2, (int)_opt.ScaleMode));

            bool hasAcadSharp = AddInModule.IsAcadSharpAvailable();
            string foundAc = ToolDiscovery.FindAcCoreConsole(_opt.AcCoreConsolePath);
            if (!string.IsNullOrEmpty(foundAc)) _opt.AcCoreConsolePath = foundAc;

            if (hasAcadSharp && !string.IsNullOrEmpty(foundAc))
            {
                AppendLog("引擎就绪：ACadSharp 免 CAD 内存直合引擎（默认极速） + AutoCAD Core Console（" + foundAc + "）+ 纯代码 DXF。");
            }
            else if (hasAcadSharp)
            {
                AppendLog("引擎就绪：ACadSharp 免 AutoCAD 内存直合引擎（无需安装 AutoCAD 即可直出 DWG/DXF）。");
            }
            else if (!string.IsNullOrEmpty(foundAc))
            {
                AppendLog("已自动检测到 AutoCAD Core Console：" + foundAc);
            }
            else
            {
                AppendLog("未检测到 ACadSharp / AutoCAD，将使用内置纯代码 DXF 合并引擎。");
            }
        }

        private static string GetProjectDocDirectory(string projectPath)
        {
            if (!string.IsNullOrEmpty(projectPath))
            {
                string edbDir = Path.ChangeExtension(projectPath, ".edb");
                if (!string.IsNullOrEmpty(edbDir) && Directory.Exists(edbDir))
                {
                    return Path.Combine(edbDir, "DOC");
                }
                string pd = Path.GetDirectoryName(projectPath);
                if (!string.IsNullOrEmpty(pd))
                {
                    return Path.Combine(pd, "DOC");
                }
            }
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "EPLAN_Merged");
        }

        private static bool IsProjectAutoOutputDir(string dir)
        {
            if (string.IsNullOrWhiteSpace(dir)) return true;
            if (MergeOptions.IsTemporaryOrScratchPath(dir)) return true;
            string trimmed = dir.TrimEnd('\\', '/');
            return trimmed.EndsWith("\\DWG_DXF_Merged", StringComparison.OrdinalIgnoreCase)
                || trimmed.EndsWith("/DWG_DXF_Merged", StringComparison.OrdinalIgnoreCase)
                || trimmed.EndsWith("\\DOC", StringComparison.OrdinalIgnoreCase)
                || trimmed.EndsWith("/DOC", StringComparison.OrdinalIgnoreCase);
        }

        private void LoadInitialData()
        {
            if (_thumbTimer != null) _thumbTimer.Stop();
            _thumbQueue.Clear();
            _thumbAttempted.Clear();
            DisposeThumbnails();
            _allPages.Clear();

            _availableSchemes = _dm.DiscoverExportSchemes();
            Project prj = _dm.RefreshActiveProject();

            if (prj != null)
            {
                _opt.Source = SourceMode.CurrentProject;
                _currentProjectPath = prj.ProjectLinkFilePath ?? "";
                _projectDisplayName = string.IsNullOrEmpty(prj.ProjectName)
                    ? Path.GetFileNameWithoutExtension(_currentProjectPath)
                    : prj.ProjectName;

                if (!_isOverrideOutDir && IsProjectAutoOutputDir(_opt.OutputDirectory))
                {
                    _opt.OutputDirectory = GetProjectDocDirectory(_currentProjectPath);
                }
                _opt.OutputBaseName = _projectDisplayName + "_合并";

                _allPages = _dm.LoadProjectPages(AppendLog);
                // 默认不勾选，打开毫秒级呈现；勾选任意分支或点“全选”按可视区域渲染真实图纸缩略图
                int heavyCount = 0;
                for (int i = 0; i < _allPages.Count; i++)
                {
                    _allPages[i].IsChecked = false;
                    if (_allPages[i].IsHeavyModelView) heavyCount++;
                }
                if (heavyCount > 0)
                {
                    AppendLog(string.Format("提示：检测到 {0} 页 3D 布局/模型视图页（图元量大，EPLAN 单页导出通常需 1~3 分钟）；如仅需导出原理图与报表，全选后点击“去3D布局”可将导出提速数倍。", heavyCount));
                }
            }
            else if (!string.IsNullOrEmpty(_opt.ExistingFolder) && Directory.Exists(_opt.ExistingFolder))
            {
                LoadPagesFromFolder(_opt.ExistingFolder);
            }
            else
            {
                _currentProjectPath = "";
                _projectDisplayName = "未打开 EPLAN 项目（可点击“文件夹”）";
                if (string.IsNullOrEmpty(_opt.OutputDirectory))
                {
                    _opt.OutputDirectory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "EPLAN_Merged");
                }
                if (string.IsNullOrEmpty(_opt.OutputBaseName)) _opt.OutputBaseName = "图纸_合并";
            }

            RebuildTree(_txtSearch.Text.Trim());
            RefreshCanvasPreview();
            _canvas.FitToView();
        }

        private void LoadPagesFromFolder(string folder)
        {
            DisposeThumbnails();
            _allPages.Clear();
            _opt.Source = SourceMode.ExistingFolder;
            _opt.ExistingFolder = folder;
            _projectDisplayName = Path.GetFileName(folder.TrimEnd('\\', '/'));
            _opt.OutputBaseName = _projectDisplayName + "_合并";
            if (string.IsNullOrEmpty(_opt.OutputDirectory))
            {
                _opt.OutputDirectory = Path.Combine(folder, "Merged");
            }

            string[] files = Directory.GetFiles(folder, "*.*", SearchOption.AllDirectories)
                .Where(delegate(string f)
                {
                    string ext = Path.GetExtension(f).ToLowerInvariant();
                    return ext == ".dwg" || ext == ".dxf";
                }).ToArray();
            Array.Sort(files, new NaturalPathComparer());

            for (int i = 0; i < files.Length; i++)
            {
                string fn = Path.GetFileNameWithoutExtension(files[i]);
                PageItem pi = PageItem.ParseFromFullName(fn, "", i + 1, "", null);
                pi.FilePath = files[i];
                pi.IsChecked = true;
                _allPages.Add(pi);
            }
            AppendLog(string.Format("已从文件夹载入 {0} 个 DWG/DXF 图纸：{1}", _allPages.Count, folder));
        }

        private void RebuildTree(string keyword)
        {
            _updatingTreeChecks = true;
            _treePages.BeginUpdate();
            _treePages.Nodes.Clear();

            string kw = (keyword ?? "").Trim();
            TreeNode rootNode = new TreeNode(string.IsNullOrEmpty(_projectDisplayName) ? "当前项目" : _projectDisplayName, 0, 0);
            rootNode.Tag = null;
            _treePages.Nodes.Add(rootNode);

            Dictionary<string, TreeNode> groupNodes = new Dictionary<string, TreeNode>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < _allPages.Count; i++)
            {
                PageItem p = _allPages[i];
                if (kw.Length > 0 && !MatchesKeyword(p, kw)) continue;

                TreeNode parent = rootNode;
                string pathKey = "";
                for (int s = 0; s < p.Segments.Count; s++)
                {
                    StructureSegmentInfo seg = p.Segments[s];
                    pathKey = pathKey + "/" + seg.FullToken;
                    int iconIdx = seg.Prefix == "=" || seg.Prefix == "==" ? 1 : (seg.Prefix == "&" ? 3 : 2);
                    parent = EnsureGroupNode(parent, groupNodes, pathKey, seg.DisplayText, iconIdx);
                }

                string nodeText = p.DisplayLabel + (p.ForceRowBreak ? "  [↵换行]" : "");
                int leafIcon = p.IsReportPage ? 5 : 4;
                TreeNode leaf = new TreeNode(nodeText, leafIcon, leafIcon);
                leaf.Tag = p;
                leaf.Checked = p.IsChecked;
                if (p.ForceRowBreak) leaf.ForeColor = Color.FromArgb(200, 75, 25);
                parent.Nodes.Add(leaf);
            }

            SyncParentChecksRecursive(rootNode);
            rootNode.Expand();
            if (rootNode.Nodes.Count <= 3)
            {
                for (int i = 0; i < rootNode.Nodes.Count; i++) rootNode.Nodes[i].Expand();
            }

            _treePages.EndUpdate();
            _updatingTreeChecks = false;
            UpdateCountsLabel();
        }

        private static TreeNode EnsureGroupNode(TreeNode parent, Dictionary<string, TreeNode> map, string key, string label, int iconIdx)
        {
            TreeNode existing;
            if (map.TryGetValue(key, out existing)) return existing;
            TreeNode node = new TreeNode(label, iconIdx, iconIdx);
            node.Tag = null;
            parent.Nodes.Add(node);
            map[key] = node;
            return node;
        }

        private bool SyncParentChecksRecursive(TreeNode node)
        {
            if (node.Tag is PageItem) return node.Checked;
            if (node.Nodes.Count == 0) return false;
            bool allChecked = true;
            for (int i = 0; i < node.Nodes.Count; i++)
            {
                if (!SyncParentChecksRecursive(node.Nodes[i])) allChecked = false;
            }
            node.Checked = allChecked;
            return allChecked;
        }

        private void OnTreeAfterCheck(object sender, TreeViewEventArgs e)
        {
            if (_updatingTreeChecks) return;
            _updatingTreeChecks = true;
            try
            {
                PropagateCheckDown(e.Node, e.Node.Checked);
                TreeNode p = e.Node.Parent;
                while (p != null)
                {
                    bool all = true;
                    for (int i = 0; i < p.Nodes.Count; i++) if (!p.Nodes[i].Checked) { all = false; break; }
                    p.Checked = all;
                    p = p.Parent;
                }
            }
            finally
            {
                _updatingTreeChecks = false;
            }
            UpdateCountsLabel();
            RefreshCanvasPreview();
            _canvas.FitToView();
            if (_chkPreviewThumbs.Checked) LoadMissingThumbnailsForChecked(false);
        }

        private void PropagateCheckDown(TreeNode node, bool isChecked)
        {
            PageItem pi = node.Tag as PageItem;
            if (pi != null)
            {
                pi.IsChecked = isChecked;
                if (isChecked) pi.PickOrderIndex = ++_pickOrderCounter;
            }
            for (int i = 0; i < node.Nodes.Count; i++)
            {
                node.Nodes[i].Checked = isChecked;
                PropagateCheckDown(node.Nodes[i], isChecked);
            }
        }

        private void OnCheckOnlySelectedBranch(object sender, EventArgs e)
        {
            TreeNode sel = _treePages.SelectedNode;
            if (sel == null) return;
            _updatingTreeChecks = true;
            try
            {
                for (int i = 0; i < _allPages.Count; i++) _allPages[i].IsChecked = false;
                if (_treePages.Nodes.Count > 0) PropagateCheckDown(_treePages.Nodes[0], false);
                sel.Checked = true;
                PropagateCheckDown(sel, true);
                if (_treePages.Nodes.Count > 0) SyncParentChecksRecursive(_treePages.Nodes[0]);
            }
            finally
            {
                _updatingTreeChecks = false;
            }
            UpdateCountsLabel();
            RefreshCanvasPreview();
            _canvas.FitToView();
            if (_chkPreviewThumbs.Checked) LoadMissingThumbnailsForChecked(false);
        }

        private void OnSyncEplanSelectionClicked(object sender, EventArgs e)
        {
            HashSet<string> selNames = _dm.GetCurrentlySelectedPageNames();
            if (selNames.Count == 0)
            {
                MessageBox.Show("当前 EPLAN 页导航器中未选中任何页面。", "同步选中", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            int matched = 0;
            for (int i = 0; i < _allPages.Count; i++)
            {
                bool hit = selNames.Contains(_allPages[i].FullName);
                _allPages[i].IsChecked = hit;
                if (hit) matched++;
            }
            RebuildTree(_txtSearch.Text.Trim());
            RefreshCanvasPreview();
            _canvas.FitToView();
            if (matched > 0 && _chkPreviewThumbs.Checked) LoadMissingThumbnailsForChecked(false);
            AppendLog(string.Format("已从 EPLAN 页导航器同步勾选 {0} 页。", matched));
        }

        private void OnExclude3DLayoutPages(object sender, EventArgs e)
        {
            int uncheckedCount = 0;
            int totalCheckedBefore = 0;
            for (int i = 0; i < _allPages.Count; i++)
            {
                if (_allPages[i].IsChecked) totalCheckedBefore++;
            }

            // 如果当前尚未勾选任何页，点击“去3D布局”直接勾选全部非 3D 原理图/报表页
            if (totalCheckedBefore == 0)
            {
                int selectedNormal = 0;
                for (int i = 0; i < _allPages.Count; i++)
                {
                    if (!_allPages[i].IsHeavyModelView)
                    {
                        _allPages[i].IsChecked = true;
                        selectedNormal++;
                    }
                    else
                    {
                        _allPages[i].IsChecked = false;
                        uncheckedCount++;
                    }
                }
                RebuildTree(_txtSearch.Text.Trim());
                RefreshCanvasPreview();
                _canvas.FitToView();
                if (_chkPreviewThumbs.Checked) LoadMissingThumbnailsForChecked(false);
                AppendLog(string.Format("已勾选全部 {0} 页原理图/报表，自动排除 {1} 页 3D 布局/模型视图页。", selectedNormal, uncheckedCount));
                return;
            }

            for (int i = 0; i < _allPages.Count; i++)
            {
                if (_allPages[i].IsChecked && _allPages[i].IsHeavyModelView)
                {
                    _allPages[i].IsChecked = false;
                    uncheckedCount++;
                }
            }

            if (uncheckedCount == 0)
            {
                AppendLog("当前勾选的页面中不含 3D 布局/模型视图页。");
                return;
            }

            RebuildTree(_txtSearch.Text.Trim());
            RefreshCanvasPreview();
            _canvas.FitToView();
            if (_chkPreviewThumbs.Checked) LoadMissingThumbnailsForChecked(false);
            AppendLog(string.Format("已从勾选列表排除 {0} 页 3D 布局/模型视图页（剩余 {1} 页）。", uncheckedCount, totalCheckedBefore - uncheckedCount));
        }

        private void SetAllPagesChecked(bool value)
        {
            string kw = (_txtSearch.Text ?? "").Trim();
            for (int i = 0; i < _allPages.Count; i++)
            {
                if (kw.Length == 0 || MatchesKeyword(_allPages[i], kw))
                {
                    _allPages[i].IsChecked = value;
                }
            }
            RebuildTree(kw);
            RefreshCanvasPreview();
            _canvas.FitToView();
            if (value && _chkPreviewThumbs.Checked) LoadMissingThumbnailsForChecked(false);
        }

        private void InvertPagesChecked()
        {
            string kw = (_txtSearch.Text ?? "").Trim();
            for (int i = 0; i < _allPages.Count; i++)
            {
                if (kw.Length == 0 || MatchesKeyword(_allPages[i], kw))
                {
                    _allPages[i].IsChecked = !_allPages[i].IsChecked;
                }
            }
            RebuildTree(kw);
            RefreshCanvasPreview();
            _canvas.FitToView();
            if (_chkPreviewThumbs.Checked) LoadMissingThumbnailsForChecked(false);
        }

        private static bool MatchesKeyword(PageItem p, string kw)
        {
            if (p.FullName.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0) return true;
            if (p.Description.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0) return true;
            for (int i = 0; i < p.Segments.Count; i++)
            {
                if (p.Segments[i].DisplayText.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0) return true;
            }
            return false;
        }

        private void OnToggleRowBreakClicked(object sender, EventArgs e)
        {
            TreeNode sel = _treePages.SelectedNode;
            if (sel == null)
            {
                MessageBox.Show("请先在左侧页面树中选中某个页面或结构分组节点，再点击“换行标记”以强制另起一行。", "换行标记", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            TreeNode targetLeaf = (sel.Tag is PageItem) ? sel : FindFirstLeafNode(sel);
            PageItem pi = targetLeaf != null ? (targetLeaf.Tag as PageItem) : null;
            if (pi == null)
            {
                MessageBox.Show("当前选中节点下不包含页面。", "换行标记", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            pi.ForceRowBreak = !pi.ForceRowBreak;
            targetLeaf.Text = pi.DisplayLabel + (pi.ForceRowBreak ? "  [↵换行]" : "");
            targetLeaf.ForeColor = pi.ForceRowBreak ? Color.FromArgb(200, 75, 25) : _treePages.ForeColor;
            RefreshCanvasPreview();
        }

        private static TreeNode FindFirstLeafNode(TreeNode node)
        {
            if (node == null) return null;
            if (node.Tag is PageItem) return node;
            for (int i = 0; i < node.Nodes.Count; i++)
            {
                TreeNode found = FindFirstLeafNode(node.Nodes[i]);
                if (found != null) return found;
            }
            return null;
        }

        private void OnImportFolderClicked(object sender, EventArgs e)
        {
            using (FolderBrowserDialog fbd = new FolderBrowserDialog())
            {
                fbd.Description = "选择包含已导出 DWG / DXF 图纸的文件夹";
                if (Directory.Exists(_opt.ExistingFolder))
                {
                    fbd.SelectedPath = _opt.ExistingFolder;
                }
                else if (!string.IsNullOrEmpty(_currentProjectPath))
                {
                    string docDir = GetProjectDocDirectory(_currentProjectPath);
                    if (Directory.Exists(docDir))
                    {
                        fbd.SelectedPath = docDir;
                    }
                    else
                    {
                        string edbDir = Path.ChangeExtension(_currentProjectPath, ".edb");
                        fbd.SelectedPath = (!string.IsNullOrEmpty(edbDir) && Directory.Exists(edbDir))
                            ? edbDir
                            : (Path.GetDirectoryName(_currentProjectPath) ?? "");
                    }
                }
                if (fbd.ShowDialog() == DialogResult.OK)
                {
                    LoadPagesFromFolder(fbd.SelectedPath);
                    RebuildTree(_txtSearch.Text.Trim());
                    RefreshCanvasPreview();
                    _canvas.FitToView();
                }
            }
        }

        private void OnOpenSettingsClicked(object sender, EventArgs e)
        {
            CollectUiIntoOptions();
            using (AdvancedSettingsDialog dlg = new AdvancedSettingsDialog(_opt, _availableSchemes, _dpiScale))
            {
                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    if (_chkStructLabels.Checked != _opt.AddStructureLabels)
                    {
                        _chkStructLabels.Checked = _opt.AddStructureLabels;
                    }
                }
            }
        }

        private void OnThumbnailsToggled(object sender, EventArgs e)
        {
            _canvas.ShowThumbnails = _chkPreviewThumbs.Checked;
            if (!_chkPreviewThumbs.Checked)
            {
                if (_thumbTimer != null) _thumbTimer.Stop();
                _thumbQueue.Clear();
                _canvas.Invalidate();
                return;
            }
            _canvas.Invalidate();
            LoadMissingThumbnailsForChecked(true);
        }

        private void LoadMissingThumbnailsForChecked(bool fromToggle)
        {
            if (_isRunning) return;
            if (_opt.Source == SourceMode.ExistingFolder || _dm.ActiveProject == null)
            {
                if (fromToggle) AppendLog("提示：文件夹模式下使用示意卡片预览；EPLAN 打开项目时自动调用 HEServices.Export 生成真实图纸缩略图。");
                return;
            }

            if (string.IsNullOrEmpty(_thumbCacheDir))
            {
                _thumbCacheDir = Path.Combine(Path.GetTempPath(), "EplanApiThumbs_" + Guid.NewGuid().ToString("N"));
            }

            _thumbQueue.Clear();
            List<PageItem> visibleNeeded = _canvas.GetVisiblePagesNeedingThumbnails(true);
            for (int i = 0; i < visibleNeeded.Count; i++)
            {
                PageItem p = visibleNeeded[i];
                if (p.IsChecked && p.Thumbnail == null && !_thumbAttempted.Contains(p.FullName))
                {
                    _thumbQueue.Enqueue(p);
                }
            }

            if (_thumbQueue.Count > 0 && _thumbTimer != null && !_thumbTimer.Enabled)
            {
                _thumbTimer.Start();
            }
        }

        private void OnThumbTimerTick(object sender, EventArgs e)
        {
            if (_thumbTickBusy || _isRunning || !_chkPreviewThumbs.Checked || this.IsDisposed)
            {
                if (_thumbTimer != null) _thumbTimer.Stop();
                return;
            }
            if (_thumbQueue.Count == 0)
            {
                if (_thumbTimer != null) _thumbTimer.Stop();
                return;
            }

            _thumbTickBusy = true;
            try
            {
                PageItem p = _thumbQueue.Dequeue();
                if (!p.IsChecked || p.Thumbnail != null) return;
                _thumbAttempted.Add(p.FullName);

                string png = _dm.ExportSinglePageThumbnail(p, _thumbCacheDir);
                if (!string.IsNullOrEmpty(png) && File.Exists(png))
                {
                    try
                    {
                        using (FileStream fs = new FileStream(png, FileMode.Open, FileAccess.Read))
                        {
                            p.Thumbnail = Image.FromStream(fs);
                        }
                        _canvas.Invalidate();
                    }
                    catch { }
                }
            }
            finally
            {
                _thumbTickBusy = false;
            }
        }

        private void UpdateCountsLabel()
        {
            int checkedCount = 0;
            int heavyCount = 0;
            for (int i = 0; i < _allPages.Count; i++)
            {
                if (_allPages[i].IsChecked)
                {
                    checkedCount++;
                    if (_allPages[i].IsHeavyModelView) heavyCount++;
                }
            }
            if (checkedCount == 0)
            {
                _lblCounts.Text = string.Format("共 {0} 个页面   已选 0 个", _allPages.Count);
                return;
            }
            int normalCount = checkedCount - heavyCount;
            double estSec = EstimateTotalSeconds(normalCount, heavyCount);
            if (heavyCount > 0)
            {
                double fastSec = EstimateTotalSeconds(normalCount, 0);
                _lblCounts.Text = string.Format("共 {0} 页  已选 {1} 页（含 {2} 页 3D 布局，预计 {3}；去3D约 {4}）",
                    _allPages.Count, checkedCount, heavyCount, FormatDurationShort(estSec), FormatDurationShort(fastSec));
            }
            else
            {
                _lblCounts.Text = string.Format("共 {0} 页  已选 {1} 页（预计导出合并约 {2}）",
                    _allPages.Count, checkedCount, FormatDurationShort(estSec));
            }
        }

        private static double EstimateTotalSeconds(int normalCount, int heavyCount)
        {
            int normalBatches = normalCount > 0 ? (int)Math.Ceiling(normalCount / 10.0) : 0;
            double exportSec = normalCount * 0.34 + normalBatches * 0.50 + heavyCount * 115.0;
            double mergeSec = 1.5 + normalCount * 0.04 + heavyCount * 1.5;
            return Math.Max(2.0, exportSec + mergeSec);
        }

        private static string FormatDurationShort(double sec)
        {
            int total = Math.Max(1, (int)Math.Round(sec));
            if (total < 60) return string.Format("{0} 秒", total);
            int m = total / 60;
            int s = total % 60;
            return s == 0 ? string.Format("{0} 分", m) : string.Format("{0} 分 {1} 秒", m, s);
        }

        private static string FormatClock(double sec)
        {
            int total = Math.Max(0, (int)Math.Round(sec));
            int h = total / 3600;
            int m = (total % 3600) / 60;
            int s = total % 60;
            return h > 0
                ? string.Format("{0:D2}:{1:D2}:{2:D2}", h, m, s)
                : string.Format("{0:D2}:{1:D2}", m, s);
        }

        private void RecalculateEstimatedTotal()
        {
            double normalRate = _runNormalDone >= 8 ? Math.Max(0.10, _runNormalElapsed / _runNormalDone) : 0.36;
            double heavyRate = _runHeavyDone >= 1 ? Math.Max(5.0, _runHeavyElapsed / _runHeavyDone) : 115.0;
            double mergeEst = 1.5 + _runNormalTotal * 0.04 + _runHeavyTotal * 1.5;
            double elapsed = _runStopwatch != null ? _runStopwatch.Elapsed.TotalSeconds : 0.0;
            double remNormal = Math.Max(0, _runNormalTotal - _runNormalDone) * normalRate;
            double remHeavy = Math.Max(0, _runHeavyTotal - _runHeavyDone) * heavyRate;
            _estimatedTotalSec = Math.Max(elapsed + 1.0, elapsed + remNormal + remHeavy + mergeEst);
        }

        private void RefreshRunningCountdownLabel()
        {
            if (!_isRunning || _runStopwatch == null) return;
            double elapsed = _runStopwatch.Elapsed.TotalSeconds;
            double remain = Math.Max(0.0, _estimatedTotalSec - elapsed);
            string clkRem = FormatClock(remain);
            string clkEla = FormatClock(elapsed);
            _lblCounts.Text = string.Format("{0}  |  倒计时 {1}（已用 {2}）", _runPhaseText, clkRem, clkEla);
            this.Text = string.Format("[倒计时 {0}] 导出合并 DWG / DXF 工作台（EPLAN 2025 原生 API 插件版）", clkRem);
            if (_hud != null)
            {
                _hud.UpdateState(_runPhaseText, _progress.Value, _estimatedTotalSec);
            }
        }

        private void RefreshCanvasPreview()
        {
            RowBreakRule br = (RowBreakRule)Math.Max(0, _cbBreakRule.SelectedIndex);
            PageScaleMode sm = (PageScaleMode)Math.Max(0, _cbScaleMode.SelectedIndex);
            _canvas.RebuildLayout(_allPages, (int)_numCols.Value, (double)_numGapX.Value, (double)_numGapY.Value, br, sm);
        }

        private void CollectUiIntoOptions()
        {
            _opt.OutputFormat = (OutputFormatMode)Math.Max(0, _cbFormat.SelectedIndex);
            _opt.UpdateReportsBeforeExport = _chkUpdateReports.Checked;
            _opt.EnableThumbnails = _chkPreviewThumbs.Checked;
            _opt.ExplodePageBlocks = !_chkKeepAsBlock.Checked;
            _opt.AddStructureLabels = _chkStructLabels.Checked;
            _opt.GridColumns = (int)_numCols.Value;
            _opt.GapX = (double)_numGapX.Value;
            _opt.GapY = (double)_numGapY.Value;
            _opt.BreakRule = (RowBreakRule)Math.Max(0, _cbBreakRule.SelectedIndex);
            _opt.ScaleMode = (PageScaleMode)Math.Max(0, _cbScaleMode.SelectedIndex);
            _opt.Layout = _opt.BreakRule == RowBreakRule.MultiLayoutTabs ? LayoutMode.MultiLayoutTabs
                : (_opt.BreakRule == RowBreakRule.HorizontalSingle ? LayoutMode.HorizontalRow
                : (_opt.BreakRule == RowBreakRule.VerticalSingle ? LayoutMode.VerticalColumn : LayoutMode.Grid));
            _opt.ProjectPath = _currentProjectPath;
            _opt.OrderedPages = _allPages;
            _opt.SelectedPages = new List<string>();
            for (int i = 0; i < _allPages.Count; i++)
            {
                if (_allPages[i].IsChecked) _opt.SelectedPages.Add(_allPages[i].FullName);
            }
            if (string.IsNullOrEmpty(_opt.OutputDirectory))
            {
                _opt.OutputDirectory = GetProjectDocDirectory(_currentProjectPath);
            }
            if (string.IsNullOrEmpty(_opt.OutputBaseName))
            {
                _opt.OutputBaseName = string.IsNullOrEmpty(_projectDisplayName) ? "EPLAN图纸_合并" : (_projectDisplayName + "_合并");
            }
        }

        private void SetRunningState(bool running)
        {
            _isRunning = running;
            _btnExportMerge.Enabled = !running;
            _btnSettings.Enabled = !running;
            _btnRefresh.Enabled = !running;
            _btnImportFolder.Enabled = !running;
            _btnSyncEplanSel.Enabled = !running;
            _treePages.Enabled = !running;
            _progress.Visible = running;
            if (running) _txtLog.Visible = true;
            _btnCloseOrCancel.Enabled = true;
            _btnCloseOrCancel.Text = running ? "取消任务" : "关闭";
        }

        private void OnExportMergeClicked(object sender, EventArgs e)
        {
            CollectUiIntoOptions();
            if (!_isOverrideOutDir && !MergeOptions.IsTemporaryOrScratchPath(_opt.OutputDirectory))
            {
                _opt.Save();
            }

            if (_allPages.Count > 0 && _opt.SelectedPages.Count == 0)
            {
                MessageBox.Show("请先在左侧勾选至少一个页面。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (_opt.Source != SourceMode.ExistingFolder)
            {
                int heavySel = 0;
                int normalSel = 0;
                for (int i = 0; i < _allPages.Count; i++)
                {
                    if (_allPages[i].IsChecked)
                    {
                        if (_allPages[i].IsHeavyModelView) heavySel++;
                        else normalSel++;
                    }
                }
                if (heavySel > 0)
                {
                    double fullSec = EstimateTotalSeconds(normalSel, heavySel);
                    double fastSec = EstimateTotalSeconds(normalSel, 0);
                    DialogResult dr = MessageBox.Show(
                        this,
                        string.Format(
                            "检测到已勾选 {0} 页 3D 布局/模型视图页（EPLAN 单页导出约需 2 分钟）。\r\n\r\n" +
                            "• 全部导出预计耗时：{1}\r\n" +
                            "• 排除 3D 布局极速导出预计：{2}\r\n\r\n" +
                            "是否先排除 3D 布局页以大幅提速？（选“否”将保留 3D 布局页全部导出）",
                            heavySel, FormatDurationShort(fullSec), FormatDurationShort(fastSec)),
                        "导出速度优化提示",
                        MessageBoxButtons.YesNoCancel,
                        MessageBoxIcon.Question);
                    if (dr == DialogResult.Cancel) return;
                    if (dr == DialogResult.Yes)
                    {
                        OnExclude3DLayoutPages(this, EventArgs.Empty);
                        CollectUiIntoOptions();
                        if (_opt.SelectedPages.Count == 0)
                        {
                            MessageBox.Show("排除 3D 布局页后没有剩余可导出的页面。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                        }
                    }
                }
            }

            bool hasAcadSharp = AddInModule.IsAcadSharpAvailable();
            string resolvedAcCore = ToolDiscovery.FindAcCoreConsole(_opt.AcCoreConsolePath);
            bool wantMultiTabs = (_opt.BreakRule == RowBreakRule.MultiLayoutTabs);

            EngineMode resolvedEngine;
            if (wantMultiTabs)
            {
                if (string.IsNullOrEmpty(resolvedAcCore))
                {
                    MessageBox.Show("“多布局选项卡”模式需要 AutoCAD Core Console 引擎。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                resolvedEngine = EngineMode.AutoCadCoreConsole;
            }
            else if (_opt.Engine == EngineMode.AcadSharpInMemory)
            {
                if (!hasAcadSharp)
                {
                    MessageBox.Show("未找到 ACadSharp.dll，请确认插件目录中已包含 ACadSharp 依赖或切换其它引擎。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                resolvedEngine = EngineMode.AcadSharpInMemory;
            }
            else if (_opt.Engine == EngineMode.AutoCadCoreConsole)
            {
                if (string.IsNullOrEmpty(resolvedAcCore))
                {
                    MessageBox.Show("未找到 AutoCAD Core Console，请在“高级设置”中指定 accoreconsole.exe 路径或切换为 ACadSharp 免 CAD 引擎。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                resolvedEngine = EngineMode.AutoCadCoreConsole;
            }
            else if (_opt.Engine == EngineMode.PureDxfEngine)
            {
                resolvedEngine = EngineMode.PureDxfEngine;
            }
            else
            {
                // Auto：优先 ACadSharp 免 CAD 内存直合引擎，其次 AutoCAD Core Console，再次纯代码 DXF
                if (hasAcadSharp) resolvedEngine = EngineMode.AcadSharpInMemory;
                else if (!string.IsNullOrEmpty(resolvedAcCore)) resolvedEngine = EngineMode.AutoCadCoreConsole;
                else resolvedEngine = EngineMode.PureDxfEngine;
            }

            if (_thumbTimer != null) _thumbTimer.Stop();
            _thumbQueue.Clear();
            _cancelRequested = false;
            _closeAfterCancel = false;
            _progress.Value = 5;
            SetRunningState(true);
            AppendLog("========================================");

            string mergeInputDir;
            bool needCleanupTemp = false;

            try
            {
                if (_opt.Source != SourceMode.ExistingFolder)
                {
                    if (_opt.UpdateReportsBeforeExport)
                    {
                        _dm.UpdateProjectReports(AppendLog);
                        Application.DoEvents();
                    }

                    List<PageItem> checkedItems = new List<PageItem>();
                    _runNormalTotal = 0;
                    _runHeavyTotal = 0;
                    _runNormalDone = 0;
                    _runHeavyDone = 0;
                    _runNormalElapsed = 0.0;
                    _runHeavyElapsed = 0.0;
                    for (int i = 0; i < _allPages.Count; i++)
                    {
                        if (_allPages[i].IsChecked)
                        {
                            checkedItems.Add(_allPages[i]);
                            if (_allPages[i].IsHeavyModelView) _runHeavyTotal++;
                            else _runNormalTotal++;
                        }
                    }
                    SourceMode exportMode = checkedItems.Count > 0 ? SourceMode.SelectedPages : SourceMode.CurrentProject;
                    _runStopwatch = Stopwatch.StartNew();
                    _estimatedTotalSec = EstimateTotalSeconds(_runNormalTotal, _runHeavyTotal);
                    _runPhaseText = string.Format("准备导出 {0} 页", checkedItems.Count);
                    AppendLog(string.Format("预计总耗时约 {0}（普通页 {1} 页，3D 布局页 {2} 页）。",
                        FormatDurationShort(_estimatedTotalSec), _runNormalTotal, _runHeavyTotal));
                    _hud = new ExportProgressHud(this.Bounds, _dpiScale, _runStopwatch, _estimatedTotalSec, delegate()
                    {
                        _cancelRequested = true;
                        try
                        {
                            if (this.IsHandleCreated)
                            {
                                this.BeginInvoke(new Action(delegate()
                                {
                                    _btnCloseOrCancel.Enabled = false;
                                    _btnCloseOrCancel.Text = "正在取消...";
                                    _runPhaseText = "正在取消（等待当前批完成）";
                                    RefreshRunningCountdownLabel();
                                    AppendLog("正在取消当前导出合并任务（当前批完成后立即停止）...");
                                }));
                            }
                        }
                        catch { }
                    });
                    RefreshRunningCountdownLabel();
                    if (_countdownTimer != null) _countdownTimer.Start();

                    if (_opt.KeepSinglePages)
                    {
                        mergeInputDir = Path.Combine(_opt.OutputDirectory, "单页文件_" + DateTime.Now.ToString("yyyyMMdd_HHmmss"));
                    }
                    else
                    {
                        mergeInputDir = Path.Combine(Path.GetTempPath(), "EplanApiExportStage_" + Guid.NewGuid().ToString("N"));
                        needCleanupTemp = true;
                    }

                    bool exportAsDwg = (resolvedEngine != EngineMode.PureDxfEngine) && (_opt.OutputFormat != OutputFormatMode.DxfOnly);
                    Application.DoEvents();
                    Stopwatch swExport = Stopwatch.StartNew();
                    int prevDoneCount = 0;
                    bool exportOk = _dm.ExportDwgOrDxf(
                        exportMode, checkedItems,
                        exportAsDwg, _opt.ExportScheme, _opt.ExportLanguage,
                        mergeInputDir, _opt, AppendLog,
                        delegate(int done, int total, string curPage, bool isHeavy, bool batchFinished, double batchSec)
                        {
                            if (batchFinished)
                            {
                                int delta = Math.Max(0, done - prevDoneCount);
                                prevDoneCount = done;
                                if (isHeavy) { _runHeavyDone += delta; _runHeavyElapsed += batchSec; }
                                else { _runNormalDone += delta; _runNormalElapsed += batchSec; }
                                RecalculateEstimatedTotal();
                            }
                            int pct = total > 0 ? (5 + (int)Math.Round(60.0 * done / total)) : 30;
                            SafeSetProgress(pct);
                            _runPhaseText = isHeavy && !batchFinished
                                ? string.Format("导出 3D 页 {0}/{1}", done + 1, total)
                                : string.Format("正在导出 {0}/{1} 页", done, total);
                            RefreshRunningCountdownLabel();
                            Application.DoEvents();
                        },
                        delegate() { return _cancelRequested; });
                    swExport.Stop();

                    if (!exportOk || _cancelRequested)
                    {
                        UpdateCountsLabel();
                        FinishRun(false, mergeInputDir, needCleanupTemp);
                        return;
                    }

                    int exportedCount = Directory.Exists(mergeInputDir)
                        ? Directory.GetFiles(mergeInputDir, "*.*", SearchOption.AllDirectories)
                            .Count(delegate(string f) { string ext = Path.GetExtension(f).ToLowerInvariant(); return ext == ".dwg" || ext == ".dxf"; })
                        : 0;

                    if (exportedCount == 0)
                    {
                        AppendLog("错误：EPLAN 未导出任何图纸，请确认当前已打开项目。");
                        UpdateCountsLabel();
                        FinishRun(false, mergeInputDir, needCleanupTemp);
                        return;
                    }
                    AppendLog(string.Format("EPLAN 导出完成，共 {0} 页（导出耗时 {1:F1} s），开始后台合并...", exportedCount, swExport.Elapsed.TotalSeconds));
                    _progress.Value = 65;
                    double mergeEst = Math.Max(2.0, 1.5 + _runNormalTotal * 0.04 + _runHeavyTotal * 1.5);
                    _estimatedTotalSec = (_runStopwatch != null ? _runStopwatch.Elapsed.TotalSeconds : 0.0) + mergeEst;
                    _runPhaseText = string.Format("后台合并中（{0} 页）", exportedCount);
                    RefreshRunningCountdownLabel();
                }
                else
                {
                    mergeInputDir = _opt.ExistingFolder;
                    _runStopwatch = Stopwatch.StartNew();
                    _estimatedTotalSec = 8.0;
                    _runPhaseText = "后台合并中";
                    _hud = new ExportProgressHud(this.Bounds, _dpiScale, _runStopwatch, _estimatedTotalSec, delegate()
                    {
                        _cancelRequested = true;
                    });
                    RefreshRunningCountdownLabel();
                    if (_countdownTimer != null) _countdownTimer.Start();
                    _progress.Value = 20;
                }

                MergeOptions optSnapshot = _opt;
                EngineMode engSnapshot = resolvedEngine;
                Thread worker = new Thread(delegate()
                {
                    bool ok = false;
                    Stopwatch swMerge = Stopwatch.StartNew();
                    try
                    {
                        ok = MergeOrchestrator.ExecuteMergeStage(
                            mergeInputDir, optSnapshot, engSnapshot, resolvedAcCore,
                            AppendLog,
                            delegate(int p) { SafeSetProgress(65 + (int)Math.Round(p * 0.34)); },
                            delegate() { return _cancelRequested; });
                    }
                    catch (Exception ex)
                    {
                        AppendLog("合并过程发生异常：" + ex.ToString());
                        ok = false;
                    }
                    swMerge.Stop();
                    if (ok) AppendLog(string.Format("合并阶段耗时：{0:F1} s", swMerge.Elapsed.TotalSeconds));
                    FinishRun(ok, mergeInputDir, needCleanupTemp);
                });
                worker.IsBackground = true;
                worker.Start();
            }
            catch (Exception ex)
            {
                AppendLog("执行出错：" + ex.ToString());
                FinishRun(false, "", false);
            }
        }

        private void FinishRun(bool ok, string tempDir, bool cleanupTemp)
        {
            if (cleanupTemp && !string.IsNullOrEmpty(tempDir) && Directory.Exists(tempDir))
            {
                try { Directory.Delete(tempDir, true); } catch { }
            }

            Action uiAction = delegate()
            {
                if (_hud != null) { _hud.CloseHud(); _hud = null; }
                if (_countdownTimer != null) _countdownTimer.Stop();
                if (_runStopwatch != null) _runStopwatch.Stop();
                SetRunningState(false);
                this.Text = "导出合并 DWG / DXF 工作台（EPLAN 2025 原生 API 插件版）";
                UpdateCountsLabel();
                _progress.Value = ok ? 100 : 0;
                if (_closeAfterCancel)
                {
                    _closeAfterCancel = false;
                    this.Close();
                    return;
                }
                if (ok)
                {
                    string totalStr = _runStopwatch != null ? FormatDurationShort(_runStopwatch.Elapsed.TotalSeconds) : "";
                    AppendLog(string.IsNullOrEmpty(totalStr)
                        ? ("全部导出合并任务已完成！输出目录：" + _opt.OutputDirectory)
                        : string.Format("全部导出合并任务已完成（总耗时 {0}）！输出目录：{1}", totalStr, _opt.OutputDirectory));
                    if (_opt.OpenOutputFolder && Directory.Exists(_opt.OutputDirectory))
                    {
                        try { Process.Start("explorer.exe", _opt.OutputDirectory); } catch { }
                    }
                    MessageBox.Show(this,
                        string.IsNullOrEmpty(totalStr)
                            ? ("图纸导出并合并完成！\r\n输出目录：" + _opt.OutputDirectory)
                            : string.Format("图纸导出并合并完成！（总耗时 {0}）\r\n输出目录：{1}", totalStr, _opt.OutputDirectory),
                        "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (_cancelRequested)
                {
                    AppendLog("任务已取消。");
                }
                else
                {
                    MessageBox.Show(this, "导出或合并未完全成功，请查看下方日志信息。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            };

            if (this.IsHandleCreated && this.InvokeRequired) this.BeginInvoke(uiAction);
            else uiAction();
        }

        private void SafeSetProgress(int val)
        {
            int clamped = Math.Max(0, Math.Min(100, val));
            if (_hud != null) _hud.UpdateState(_runPhaseText, clamped, _estimatedTotalSec);
            if (this.IsHandleCreated && this.InvokeRequired)
            {
                this.BeginInvoke(new Action(delegate() { _progress.Value = clamped; }));
            }
            else if (this.IsHandleCreated)
            {
                _progress.Value = clamped;
            }
        }

        private void AppendLog(string msg)
        {
            string line = string.Format("[{0:HH:mm:ss}] {1}", DateTime.Now, msg);
            Action ui = delegate()
            {
                if (_txtLog == null || _txtLog.IsDisposed) return;
                _logBuffer.AppendLine(line);
                _txtLog.AppendText(line + "\r\n");
            };
            if (this.IsHandleCreated && this.InvokeRequired) this.BeginInvoke(ui);
            else if (this.IsHandleCreated) ui();
            else _logBuffer.AppendLine(line);
        }
    }

    /// <summary>
    /// 独立 STA 线程浮动倒计时与取消窗口：
    /// 当 EPLAN 内核占用主线程执行耗时导出（如 3D 布局页）时，倒计时仍每秒平滑跳动且“取消任务”按钮立即响应。
    /// </summary>
    internal sealed class ExportProgressHud
    {
        private readonly object _sync = new object();
        private readonly Stopwatch _sw;
        private readonly Action _onCancel;
        private volatile bool _closed = false;
        private volatile bool _cancelling = false;
        private string _phase = "正在准备导出...";
        private int _pct = 5;
        private double _estTotalSec;
        private Form _frm;

        public ExportProgressHud(Rectangle ownerBounds, float dpi, Stopwatch sw, double estTotalSec, Action onCancel)
        {
            _sw = sw;
            _estTotalSec = Math.Max(1.0, estTotalSec);
            _onCancel = onCancel;

            Thread th = new Thread(delegate()
            {
                try
                {
                    int w = (int)Math.Round(460 * dpi);
                    int h = (int)Math.Round(132 * dpi);
                    Form f = new Form();
                    f.Text = "正在导出合并 — 实时进度";
                    f.FormBorderStyle = FormBorderStyle.FixedToolWindow;
                    f.ControlBox = false;
                    f.TopMost = true;
                    f.ShowInTaskbar = false;
                    f.StartPosition = FormStartPosition.Manual;
                    f.BackColor = Color.White;
                    f.Font = new Font("Microsoft YaHei UI", 9F);
                    f.ClientSize = new Size(w, h);
                    int x = ownerBounds.Left + Math.Max(0, (ownerBounds.Width - w) / 2);
                    int y = ownerBounds.Top + Math.Max(0, (ownerBounds.Height - h) / 2);
                    f.Location = new Point(x, y);

                    Label lblPhase = new Label
                    {
                        AutoSize = false,
                        Location = new Point((int)Math.Round(16 * dpi), (int)Math.Round(14 * dpi)),
                        Size = new Size(w - (int)Math.Round(32 * dpi), (int)Math.Round(22 * dpi)),
                        ForeColor = Color.FromArgb(30, 38, 48),
                        Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold),
                        Text = _phase
                    };

                    ProgressBar bar = new ProgressBar
                    {
                        Location = new Point((int)Math.Round(16 * dpi), (int)Math.Round(44 * dpi)),
                        Size = new Size(w - (int)Math.Round(32 * dpi), (int)Math.Round(18 * dpi)),
                        Minimum = 0,
                        Maximum = 100,
                        Value = 5
                    };

                    Label lblTime = new Label
                    {
                        AutoSize = false,
                        Location = new Point((int)Math.Round(16 * dpi), (int)Math.Round(76 * dpi)),
                        Size = new Size(w - (int)Math.Round(140 * dpi), (int)Math.Round(26 * dpi)),
                        ForeColor = Color.FromArgb(0, 102, 204),
                        Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold),
                        TextAlign = ContentAlignment.MiddleLeft
                    };

                    Button btnCancel = new Button
                    {
                        Text = "取消任务",
                        Location = new Point(w - (int)Math.Round(112 * dpi), (int)Math.Round(74 * dpi)),
                        Size = new Size((int)Math.Round(96 * dpi), (int)Math.Round(30 * dpi)),
                        FlatStyle = FlatStyle.Flat,
                        BackColor = Color.FromArgb(245, 247, 250),
                        ForeColor = Color.FromArgb(180, 40, 40),
                        Cursor = Cursors.Hand
                    };
                    btnCancel.FlatAppearance.BorderColor = Color.FromArgb(215, 165, 165);
                    btnCancel.Click += delegate
                    {
                        _cancelling = true;
                        btnCancel.Enabled = false;
                        btnCancel.Text = "正在取消...";
                        if (_onCancel != null) { try { _onCancel(); } catch { } }
                    };

                    f.Controls.AddRange(new Control[] { lblPhase, bar, lblTime, btnCancel });

                    System.Windows.Forms.Timer tmr = new System.Windows.Forms.Timer { Interval = 250 };
                    tmr.Tick += delegate
                    {
                        if (_closed)
                        {
                            tmr.Stop();
                            f.Close();
                            return;
                        }
                        string ph;
                        int pct;
                        double est;
                        lock (_sync)
                        {
                            ph = _phase;
                            pct = _pct;
                            est = _estTotalSec;
                        }
                        if (_cancelling) ph = "正在取消（当前批/页返回后立即停止）...";
                        lblPhase.Text = ph;
                        bar.Value = Math.Max(0, Math.Min(100, pct));
                        double elapsed = _sw != null ? _sw.Elapsed.TotalSeconds : 0.0;
                        double rem = Math.Max(0.0, est - elapsed);
                        lblTime.Text = string.Format("倒计时 {0}   |   已用 {1}", FormatClock(rem), FormatClock(elapsed));
                    };
                    tmr.Start();

                    _frm = f;
                    Application.Run(f);
                    tmr.Dispose();
                }
                catch { }
            });
            th.SetApartmentState(ApartmentState.STA);
            th.IsBackground = true;
            th.Start();
        }

        public void UpdateState(string phase, int pct, double estTotalSec)
        {
            lock (_sync)
            {
                if (!string.IsNullOrEmpty(phase)) _phase = phase;
                _pct = Math.Max(0, Math.Min(100, pct));
                if (estTotalSec > 0.5) _estTotalSec = estTotalSec;
            }
        }

        public void SetVisible(bool visible)
        {
            try
            {
                if (_frm != null && _frm.IsHandleCreated && !_frm.IsDisposed)
                {
                    _frm.BeginInvoke(new Action(delegate()
                    {
                        try
                        {
                            if (visible) _frm.Show();
                            else _frm.Hide();
                        }
                        catch { }
                    }));
                }
            }
            catch { }
        }

        public void CloseHud()
        {
            _closed = true;
            try
            {
                if (_frm != null && _frm.IsHandleCreated && !_frm.IsDisposed)
                {
                    _frm.BeginInvoke(new Action(delegate() { try { _frm.Close(); } catch { } }));
                }
            }
            catch { }
        }

        private static string FormatClock(double sec)
        {
            int t = Math.Max(0, (int)Math.Round(sec));
            int h = t / 3600, m = (t % 3600) / 60, s = t % 60;
            return h > 0 ? string.Format("{0:D2}:{1:D2}:{2:D2}", h, m, s) : string.Format("{0:D2}:{1:D2}", m, s);
        }
    }
}
