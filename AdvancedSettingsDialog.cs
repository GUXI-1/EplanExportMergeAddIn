using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace EplanTools.EplAddin.ExportMergeDwgDxf
{
    /// <summary>
    /// 高级设置对话框（输出目录、命名、EPLAN 导出方案、语言、CAD 版本、双合并引擎）
    /// </summary>
    internal class AdvancedSettingsDialog : Form
    {
        private MergeOptions _opt;
        private float _dpi;
        private TextBox _txtOutDir;
        private TextBox _txtBaseName;
        private ComboBox _cbScheme;
        private ComboBox _cbLang;
        private ComboBox _cbCadVer;
        private CheckBox _chkKeepSingle;
        private CheckBox _chkGroupBySub;
        private CheckBox _chkOpenOut;
        private CheckBox _chkLabels;
        private CheckBox _chkStructLabels;
        private CheckBox _chkPurge;
        private CheckBox _chkManageScheme;
        private CheckBox _chkSchemeSymBlk;
        private CheckBox _chkSchemeFrmBlk;
        private CheckBox _chkSchemePlotBlk;
        private CheckBox _chkSchemeInvis;
        private ComboBox _cbEngine;
        private TextBox _txtAcCore;
        private TextBox _txtOda;

        public AdvancedSettingsDialog(MergeOptions opt, List<string> schemes, float dpiScale)
        {
            _opt = opt;
            _dpi = dpiScale;
            BuildUi(schemes);
        }

        private int S(int px) { return (int)Math.Round(px * _dpi); }

        private void BuildUi(List<string> schemes)
        {
            this.Text = "高级设置 — 输出、方案与引擎配置";
            this.Font = new Font("Microsoft YaHei UI", 9F);
            this.AutoScaleMode = AutoScaleMode.None;
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.ClientSize = new Size(S(680), S(510));

            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 3;
            root.Padding = new Padding(S(12));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            this.Controls.Add(root);

            int row = 0;
            Func<string, Label> mkLbl = delegate(string t)
            {
                return new Label { Text = t, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(S(2), S(6), S(8), S(6)) };
            };
            Func<string, Button> mkBtn = delegate(string t)
            {
                return new Button { Text = t, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Padding = new Padding(S(8), S(2), S(8), S(2)), Margin = new Padding(S(4), S(3), 0, S(3)) };
            };

            _txtOutDir = new TextBox { Dock = DockStyle.Fill, Text = _opt.OutputDirectory ?? "", Margin = new Padding(0, S(4), 0, S(4)) };
            Button btnOut = mkBtn("浏览...");
            btnOut.Click += delegate
            {
                using (FolderBrowserDialog fbd = new FolderBrowserDialog())
                {
                    if (Directory.Exists(_txtOutDir.Text)) fbd.SelectedPath = _txtOutDir.Text;
                    if (fbd.ShowDialog() == DialogResult.OK) _txtOutDir.Text = fbd.SelectedPath;
                }
            };
            root.Controls.Add(mkLbl("输出目录："), 0, row); root.Controls.Add(_txtOutDir, 1, row); root.Controls.Add(btnOut, 2, row); row++;

            _txtBaseName = new TextBox { Dock = DockStyle.Fill, Text = _opt.OutputBaseName ?? "", Margin = new Padding(0, S(4), 0, S(4)) };
            root.Controls.Add(mkLbl("输出文件名："), 0, row); root.Controls.Add(_txtBaseName, 1, row); root.SetColumnSpan(_txtBaseName, 2); row++;

            _cbScheme = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDown, Margin = new Padding(0, S(4), 0, S(4)) };
            _cbScheme.Items.Add("(默认/上次使用方案)");
            if (schemes != null) for (int i = 0; i < schemes.Count; i++) _cbScheme.Items.Add(schemes[i]);
            _cbScheme.Text = string.IsNullOrEmpty(_opt.ExportScheme) ? "(默认/上次使用方案)" : _opt.ExportScheme;
            root.Controls.Add(mkLbl("EPLAN 导出方案："), 0, row); root.Controls.Add(_cbScheme, 1, row); root.SetColumnSpan(_cbScheme, 2); row++;

            _cbLang = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDown, Margin = new Padding(0, S(4), 0, S(4)) };
            _cbLang.Items.AddRange(new object[] { "(默认项目语言)", "zh_CN", "en_US", "de_DE", "zh_TW", "ja_JP" });
            _cbLang.Text = string.IsNullOrEmpty(_opt.ExportLanguage) ? "(默认项目语言)" : _opt.ExportLanguage;
            root.Controls.Add(mkLbl("导出语言："), 0, row); root.Controls.Add(_cbLang, 1, row); root.SetColumnSpan(_cbLang, 2); row++;

            _cbCadVer = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(0, S(4), 0, S(4)) };
            _cbCadVer.Items.AddRange(new object[] { "2018", "2013", "2010", "2007", "2004", "2000" });
            int vi = _cbCadVer.Items.IndexOf(_opt.TargetCadVersion);
            _cbCadVer.SelectedIndex = vi >= 0 ? vi : 0;
            root.Controls.Add(mkLbl("目标 CAD 版本："), 0, row); root.Controls.Add(_cbCadVer, 1, row); root.SetColumnSpan(_cbCadVer, 2); row++;

            _cbEngine = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(0, S(4), 0, S(4)) };
            _cbEngine.Items.AddRange(new object[]
            {
                "自动选择（优先 ACadSharp 免 CAD 极速引擎，多布局自动切 AutoCAD）",
                "强制使用 ACadSharp 内存直合引擎（免 AutoCAD，秒级直出 DWG/DXF）",
                "强制使用 AutoCAD Core Console（原生 AutoCAD 内核，支持多布局）",
                "强制使用内置纯代码 DXF 引擎（零依赖；搭配 ODA 支持 DWG）"
            });
            _cbEngine.SelectedIndex = Math.Max(0, Math.Min(3, (int)_opt.Engine));
            root.Controls.Add(mkLbl("合并引擎："), 0, row); root.Controls.Add(_cbEngine, 1, row); root.SetColumnSpan(_cbEngine, 2); row++;

            _txtAcCore = new TextBox { Dock = DockStyle.Fill, Text = ToolDiscovery.FindAcCoreConsole(_opt.AcCoreConsolePath), Margin = new Padding(0, S(4), 0, S(4)) };
            Button btnAc = mkBtn("指定...");
            btnAc.Click += delegate
            {
                using (OpenFileDialog ofd = new OpenFileDialog { Filter = "accoreconsole.exe|accoreconsole.exe|可执行文件|*.exe" })
                {
                    if (ofd.ShowDialog() == DialogResult.OK) _txtAcCore.Text = ofd.FileName;
                }
            };
            root.Controls.Add(mkLbl("AutoCAD 引擎："), 0, row); root.Controls.Add(_txtAcCore, 1, row); root.Controls.Add(btnAc, 2, row); row++;

            _txtOda = new TextBox { Dock = DockStyle.Fill, Text = ToolDiscovery.FindOdaConverter(_opt.OdaConverterPath), Margin = new Padding(0, S(4), 0, S(4)) };
            Button btnOda = mkBtn("指定...");
            btnOda.Click += delegate
            {
                using (OpenFileDialog ofd = new OpenFileDialog { Filter = "ODAFileConverter.exe|ODAFileConverter.exe|可执行文件|*.exe" })
                {
                    if (ofd.ShowDialog() == DialogResult.OK) _txtOda.Text = ofd.FileName;
                }
            };
            root.Controls.Add(mkLbl("ODA 转换器："), 0, row); root.Controls.Add(_txtOda, 1, row); root.Controls.Add(btnOda, 2, row); row++;

            FlowLayoutPanel schemeChecks = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = true, Margin = new Padding(0, S(4), 0, S(4)) };
            _chkManageScheme = new CheckBox { Text = "导出前临时托管 EPLAN 方案（导出后自动还原）：", AutoSize = true, Checked = _opt.ManageSchemeSettings, Margin = new Padding(0, S(3), S(10), S(3)) };
            _chkSchemeSymBlk = new CheckBox { Text = "符号成块", AutoSize = true, Checked = _opt.SchemeSymbolsAsBlocks, Margin = new Padding(0, S(3), S(12), S(3)) };
            _chkSchemeFrmBlk = new CheckBox { Text = "表格成块", AutoSize = true, Checked = _opt.SchemeFormsAsBlocks, Margin = new Padding(0, S(3), S(12), S(3)) };
            _chkSchemePlotBlk = new CheckBox { Text = "图框成块", AutoSize = true, Checked = _opt.SchemePlotFramesAsBlocks, Margin = new Padding(0, S(3), S(12), S(3)) };
            _chkSchemeInvis = new CheckBox { Text = "导出不可见属性", AutoSize = true, Checked = _opt.SchemeInvisibleProperties, Margin = new Padding(0, S(3), S(4), S(3)) };
            Action syncSchemeEn = delegate()
            {
                bool en = _chkManageScheme.Checked;
                _chkSchemeSymBlk.Enabled = en;
                _chkSchemeFrmBlk.Enabled = en;
                _chkSchemePlotBlk.Enabled = en;
                _chkSchemeInvis.Enabled = en;
            };
            _chkManageScheme.CheckedChanged += delegate { syncSchemeEn(); };
            syncSchemeEn();
            schemeChecks.Controls.AddRange(new Control[] { _chkManageScheme, _chkSchemeSymBlk, _chkSchemeFrmBlk, _chkSchemePlotBlk, _chkSchemeInvis });
            root.Controls.Add(schemeChecks, 0, row); root.SetColumnSpan(schemeChecks, 3); row++;

            FlowLayoutPanel checks = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = true, Margin = new Padding(0, S(4), 0, S(6)) };
            _chkKeepSingle = new CheckBox { Text = "保留导出的单页临时文件", AutoSize = true, Checked = _opt.KeepSinglePages, Margin = new Padding(0, S(3), S(16), S(3)) };
            _chkGroupBySub = new CheckBox { Text = "按子文件夹分组分别合并", AutoSize = true, Checked = _opt.GroupBySubfolder, Margin = new Padding(0, S(3), S(16), S(3)) };
            _chkLabels = new CheckBox { Text = "每页上方标注页名", AutoSize = true, Checked = _opt.AddPageLabels, Margin = new Padding(0, S(3), S(16), S(3)) };
            _chkStructLabels = new CheckBox { Text = "左侧标注结构标识符（=高层/+位置）", AutoSize = true, Checked = _opt.AddStructureLabels, Margin = new Padding(0, S(3), S(16), S(3)) };
            _chkPurge = new CheckBox { Text = "合并后清理冗余并全图缩放", AutoSize = true, Checked = _opt.PurgeAndZoom, Margin = new Padding(0, S(3), S(16), S(3)) };
            _chkOpenOut = new CheckBox { Text = "完成后自动打开输出目录", AutoSize = true, Checked = _opt.OpenOutputFolder, Margin = new Padding(0, S(3), S(4), S(3)) };
            checks.Controls.AddRange(new Control[] { _chkKeepSingle, _chkGroupBySub, _chkLabels, _chkStructLabels, _chkPurge, _chkOpenOut });
            root.Controls.Add(checks, 0, row); root.SetColumnSpan(checks, 3); row++;

            FlowLayoutPanel footer = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Margin = new Padding(0, S(8), 0, 0) };
            Button btnCancel = mkBtn("取消");
            btnCancel.DialogResult = DialogResult.Cancel;
            Button btnOk = mkBtn("确定保存");
            btnOk.BackColor = Color.FromArgb(0, 120, 212);
            btnOk.ForeColor = Color.White;
            btnOk.FlatStyle = FlatStyle.Flat;
            btnOk.FlatAppearance.BorderSize = 0;
            btnOk.Click += delegate
            {
                _opt.OutputDirectory = _txtOutDir.Text.Trim();
                _opt.OutputBaseName = _txtBaseName.Text.Trim();
                _opt.ExportScheme = _cbScheme.Text == "(默认/上次使用方案)" ? "" : _cbScheme.Text.Trim();
                _opt.ExportLanguage = _cbLang.Text == "(默认项目语言)" ? "" : _cbLang.Text.Trim();
                _opt.TargetCadVersion = _cbCadVer.Text;
                _opt.Engine = (EngineMode)_cbEngine.SelectedIndex;
                _opt.AcCoreConsolePath = _txtAcCore.Text.Trim();
                _opt.OdaConverterPath = _txtOda.Text.Trim();
                _opt.KeepSinglePages = _chkKeepSingle.Checked;
                _opt.GroupBySubfolder = _chkGroupBySub.Checked;
                _opt.AddPageLabels = _chkLabels.Checked;
                _opt.AddStructureLabels = _chkStructLabels.Checked;
                _opt.PurgeAndZoom = _chkPurge.Checked;
                _opt.OpenOutputFolder = _chkOpenOut.Checked;
                _opt.ManageSchemeSettings = _chkManageScheme.Checked;
                _opt.SchemeSymbolsAsBlocks = _chkSchemeSymBlk.Checked;
                _opt.SchemeFormsAsBlocks = _chkSchemeFrmBlk.Checked;
                _opt.SchemePlotFramesAsBlocks = _chkSchemePlotBlk.Checked;
                _opt.SchemeInvisibleProperties = _chkSchemeInvis.Checked;
                _opt.Save();
                this.DialogResult = DialogResult.OK;
                this.Close();
            };
            footer.Controls.Add(btnCancel);
            footer.Controls.Add(btnOk);
            root.Controls.Add(footer, 0, row); root.SetColumnSpan(footer, 3);
        }
    }
}
