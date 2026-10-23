using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using DevExpress.XtraEditors;
using ComboBox = System.Windows.Forms.ComboBox;

namespace XRDataProcess
{
    internal static partial class AssetLedgerService
    {
        internal static bool TemplateUsesAssets
        {
            get
            {
                var s = XRSetting.GetInstance();
                return (s.ParmStyle == StandardParmType.RuralRoadlowLevel && s.ExcelType == 7)
                    || (s.ParmStyle == StandardParmType.DegreeRoad2018 && s.ExcelType == 15);
            }
        }
    }

    internal sealed class AssetLedgerDialog : XtraForm
    {
        private readonly List<ProjectInfo> projects;
        private readonly bool deferBinding;
        private readonly TextBox source = new TextBox { ReadOnly = true, Dock = DockStyle.Fill };
        private readonly ComboBox sheets = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 220 };
        private readonly NumericUpDown header = new NumericUpDown { Minimum = 1, Maximum = 1048576, Value = 1, Width = 64 };
        private readonly ComboBox units = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 130 };
        private readonly ComboBox[] mappings = new ComboBox[AssetLedgerExcel.Fields.Length];
        private readonly GroupBox mappingGroup = new GroupBox { Text = "字段对应（前六项必填）", Dock = DockStyle.Fill };
        private readonly DataGridView recordGrid = NewGrid();
        private readonly DataGridView projectGrid = NewGrid();
        private readonly Label status = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, AutoEllipsis = true };
        private readonly SimpleButton accept = new SimpleButton { Text = "使用此资产表", Width = 132, Height = 34 };
        private readonly SimpleButton choose = new SimpleButton { Text = "选择文件…", Dock = DockStyle.Fill };
        private readonly SimpleButton sample = new SimpleButton { Text = "下载样例…", Dock = DockStyle.Fill };
        private List<AssetSheet> tables;
        private bool changing;
        private bool busy;
        private bool mixedMileageUnits;
        private string loadError;
        private TableLayoutPanel layout;
        private FlowLayoutPanel importOptions;
        internal AssetLedger Document { get; private set; }

        internal AssetLedgerDialog(IEnumerable<ProjectInfo> selectedProjects, bool defer = false, AssetLedger initial = null)
        {
            projects = selectedProjects.ToList();
            deferBinding = defer;
            Text = "资产表管理";
            StartPosition = FormStartPosition.CenterParent;
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = new Font("Microsoft YaHei UI", 10F);
            BackColor = Color.White;
            ClientSize = new Size(1080, Math.Min(740, Screen.PrimaryScreen.WorkingArea.Height - 100));
            MinimumSize = new Size(900, 620);
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(18, 12, 18, 12), ColumnCount = 1, RowCount = 6 };
            layout = root;
            foreach (float height in new[] { 48F, 42F, 42F, 158F }) root.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); root.RowStyles.Add(new RowStyle(SizeType.Absolute, 50));
            Controls.Add(root);
            root.Controls.Add(new Label { Text = "资产表与工程匹配", Font = new Font(Font.FontFamily, 15F, FontStyle.Bold), Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, ForeColor = Color.FromArgb(32, 65, 77) }, 0, 0);
            var fileBar = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, Margin = new Padding(0, 3, 0, 3) };
            fileBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            fileBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110)); fileBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
            fileBar.Controls.Add(source, 0, 0); fileBar.Controls.Add(choose, 1, 0); fileBar.Controls.Add(sample, 2, 0); root.Controls.Add(fileBar, 0, 1);
            var options = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = new Padding(0, 4, 0, 0) };
            importOptions = options;
            options.Controls.Add(Caption("工作表")); options.Controls.Add(sheets);
            options.Controls.Add(Caption("表头行")); options.Controls.Add(header);
            options.Controls.Add(Caption("数字桩号单位")); options.Controls.Add(units);
            units.Items.AddRange(new object[] { "千米（km）", "米（m）" }); units.SelectedIndex = 0;
            root.Controls.Add(options, 0, 2);
            var mapTable = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 5, RowCount = 2, Padding = new Padding(8, 0, 8, 5) };
            for (int i = 0; i < 5; i++) mapTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 20));
            for (int i = 0; i < 2; i++) mapTable.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
            for (int i = 0; i < mappings.Length; i++)
            {
                var panel = new TableLayoutPanel { Dock = DockStyle.Fill, Margin = new Padding(4), ColumnCount = 1, RowCount = 2 };
                panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                var label = new Label { Text = AssetLedgerExcel.Fields[i], AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0, 0, 0, 3) };
                mappings[i] = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Top, Margin = Padding.Empty };
                mappings[i].SelectedIndexChanged += (s, e) => Reparse();
                panel.Controls.Add(label, 0, 0); panel.Controls.Add(mappings[i], 0, 1); mapTable.Controls.Add(panel, i % 5, i / 5);
            }
            mappingGroup.Controls.Add(mapTable); root.Controls.Add(mappingGroup, 0, 3);
            var tabs = new TabControl { Dock = DockStyle.Fill };
            var matches = new TabPage("工程校验"); matches.Controls.Add(projectGrid);
            var records = new TabPage("资产明细"); records.Controls.Add(recordGrid);
            tabs.TabPages.Add(matches); tabs.TabPages.Add(records); root.Controls.Add(tabs, 0, 4);
            if (projects.Count == 0) tabs.SelectedTab = records;
            var footer = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, Padding = new Padding(0, 8, 0, 0) };
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 144)); footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 92));
            var cancel = new SimpleButton { Text = "取消", Dock = DockStyle.Fill, DialogResult = DialogResult.Cancel };
            footer.Controls.Add(status, 0, 0); footer.Controls.Add(accept, 1, 0); footer.Controls.Add(cancel, 2, 0); root.Controls.Add(footer, 0, 5);
            AcceptButton = accept; CancelButton = cancel;
            if (projects.Count == 0) accept.Text = "保存此资产表";
            choose.Click += async (s, e) => await ChooseFile();
            sample.Click += (s, e) => SaveSample();
            sheets.SelectedIndexChanged += (s, e) => ChangeSheet();
            header.ValueChanged += (s, e) => ChangeHeaders();
            units.SelectedIndexChanged += (s, e) => Reparse();
            accept.Click += (s, e) => Confirm();
            FormClosing += (s, e) => { if (busy) e.Cancel = true; };
            Shown += (s, e) =>
            {
                try
                {
                    Document = initial == null ? AssetLedgerService.Suggested(projects) : string.IsNullOrEmpty(initial.Id) ? initial : AssetLedgerService.Load(initial.Id);
                    source.Text = Document == null ? "尚未导入资产表" : Document.Source;
                }
                catch (Exception ex) { loadError = "上次导入的资产记录不可用，请重新选择文件：" + ex.Message; Document = null; source.Text = loadError; }
                SetMappingVisibility(false);
                RefreshPreview();
            };
        }
        private static Label Caption(string text) { return new Label { Text = text, AutoSize = true, Margin = new Padding(8, 6, 4, 0) }; }
        private static DataGridView NewGrid()
        {
            return new DataGridView { Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false, AllowUserToDeleteRows = false,
                RowHeadersVisible = false, BackgroundColor = Color.White, BorderStyle = BorderStyle.None,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect, MultiSelect = false, AutoGenerateColumns = true,
                AlternatingRowsDefaultCellStyle = new DataGridViewCellStyle { BackColor = Color.FromArgb(245, 248, 249) },
                DefaultCellStyle = new DataGridViewCellStyle { Padding = new Padding(5, 3, 5, 3), WrapMode = DataGridViewTriState.True },
                ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle { BackColor = Color.FromArgb(232, 239, 241), ForeColor = Color.FromArgb(32, 65, 77) }, EnableHeadersVisualStyles = false };
        }
        private void SetMappingVisibility(bool visible)
        {
            layout.SuspendLayout();
            mappingGroup.Visible = importOptions.Visible = visible;
            mappingGroup.Enabled = sheets.Enabled = header.Enabled = units.Enabled = visible;
            // 此处发生在窗体 DPI 缩放之后，不能重新写入未缩放的设计像素。
            layout.RowStyles[2].Height = visible ? Math.Max(header.PreferredSize.Height, sheets.PreferredHeight) + 12 : 0;
            layout.RowStyles[3].Height = visible ? 2 * (Font.Height + mappings[0].PreferredHeight + 16) + Font.Height + 18 : 0;
            layout.ResumeLayout();
        }
        private async Task ChooseFile()
        {
            using (var dialog = new OpenFileDialog { Title = "选择资产 Excel 或旧版数据库", Filter = "资产表|*.xlsx;*.xls;*.db|Excel 工作簿|*.xlsx;*.xls|旧版资产数据库|*.db", CheckFileExists = true })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                busy = true; choose.Enabled = sample.Enabled = accept.Enabled = false; UseWaitCursor = true;
                try
                {
                    string path = dialog.FileName;
                    if (Path.GetExtension(path).Equals(".db", StringComparison.OrdinalIgnoreCase))
                    {
                        var loaded = await Task.Run(() => AssetLedgerService.ReadDatabase(path));
                        tables = null; Document = loaded; source.Text = path; loadError = null;
                        SetMappingVisibility(false);
                    }
                    else
                    {
                        var loaded = await Task.Run(() => AssetLedgerExcel.Read(path));
                        tables = loaded; source.Text = path; Document = null; loadError = null;
                        changing = true;
                        sheets.Items.Clear(); foreach (var sheet in tables) sheets.Items.Add(sheet.Name);
                        sheets.SelectedIndex = 0; changing = false;
                        SetMappingVisibility(true);
                        ChangeSheet();
                    }
                    RefreshPreview();
                }
                catch (Exception ex) { XtraMessageBox.Show(this, "资产表读取失败，未替换原资产表。\r\n" + ex.Message, "导入失败"); }
                finally { busy = false; choose.Enabled = sample.Enabled = true; UseWaitCursor = false; RefreshPreview(); }
            }
        }
        private void ChangeSheet()
        {
            if (changing || tables == null || sheets.SelectedIndex < 0) return;
            changing = true;
            header.Value = AssetLedgerExcel.HeaderRow(tables[sheets.SelectedIndex]) + 1;
            changing = false;
            ChangeHeaders();
        }
        private void ChangeHeaders()
        {
            if (changing || tables == null || sheets.SelectedIndex < 0) return;
            var sheet = tables[sheets.SelectedIndex];
            int row = (int)header.Value - 1;
            string[] names = row < sheet.Rows.Count ? sheet.Rows[row] : new string[0];
            int[] map = AssetLedgerExcel.Match(names);
            changing = true;
            var mileageHeaders = new[] { 1, 2 }.Where(i => map[i] >= 0).Select(i => names[map[i]].Replace("（", "(").Replace("）", ")").ToLowerInvariant()).ToList();
            mixedMileageUnits = mileageHeaders.Any(h => h.Contains("(m)") || h.Contains("(米)"))
                && mileageHeaders.Any(h => h.Contains("(km)") || h.Contains("(公里)") || h.Contains("(千米)"));
            if (mileageHeaders.Any(h => h.Contains("(m)") || h.Contains("(米)"))) units.SelectedIndex = 1;
            else if (mileageHeaders.Any(h => h.Contains("(km)") || h.Contains("(公里)") || h.Contains("(千米)"))) units.SelectedIndex = 0;
            for (int i = 0; i < mappings.Length; i++)
            {
                mappings[i].Items.Clear(); mappings[i].Items.Add("未对应");
                for (int col = 0; col < names.Length; col++) mappings[i].Items.Add((col + 1) + " · " + names[col]);
                mappings[i].SelectedIndex = map[i] + 1;
            }
            changing = false;
            Reparse();
        }
        private void Reparse()
        {
            if (changing || tables == null || sheets.SelectedIndex < 0) return;
            try
            {
                if (mixedMileageUnits) throw new AssetLedgerException("起终点列的桩号单位不一致，请统一原表单位后导入。");
                Document = AssetLedgerExcel.ConvertSheet(source.Text, tables[sheets.SelectedIndex], (int)header.Value - 1,
                    mappings.Select(c => c.SelectedIndex - 1).ToArray(), units.SelectedIndex == 0);
                RefreshPreview();
            }
            catch (Exception ex) { Document = null; recordGrid.DataSource = null; projectGrid.DataSource = null; accept.Enabled = false; status.Text = ex.Message; status.ForeColor = Color.Firebrick; }
        }
        private void RefreshPreview()
        {
            var checks = new List<AssetProjectCheck>();
            foreach (var project in projects)
            {
                try
                {
                    if (Document == null) throw new AssetLedgerException(loadError ?? "请先导入资产表。");
                    checks.Add(AssetLedgerService.Check(Document, project));
                }
                catch (Exception ex) { checks.Add(new AssetProjectCheck { Project = project._RoadName, RoadCode = project._RoadCode, Status = "需处理", Detail = ex.Message }); }
            }
            projectGrid.DataSource = checks.Select(c => new { 工程 = c.Project, 道路编号 = c.RoadCode, 检测范围 = c.Range, 状态 = c.Status, 详情 = c.Detail }).ToList();
            if (projectGrid.Columns.Count > 0)
            {
                projectGrid.Columns[0].FillWeight = 32; projectGrid.Columns[4].FillWeight = 68;
                foreach (int index in new[] { 1, 2, 3 })
                {
                    projectGrid.Columns[index].AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells;
                    projectGrid.Columns[index].DefaultCellStyle.WrapMode = DataGridViewTriState.False;
                }
                projectGrid.Columns[0].MinimumWidth = Font.Height * 6;
                projectGrid.Columns[4].MinimumWidth = Font.Height * 12;
            }
            for (int i = 0; i < checks.Count; i++) if (!checks[i].Valid) { projectGrid.Rows[i].DefaultCellStyle.ForeColor = Color.Firebrick; projectGrid.Rows[i].Cells[4].ToolTipText = checks[i].Detail; }
            var issues = Document == null ? null : AssetLedgerService.RecordIssues(Document);
            recordGrid.DataSource = Document == null ? null : Document.Records.Select(r => new { 来源行 = r.Location, 道路编号 = r.RoadCode, 起点km = r.Start / 1000.0, 终点km = r.End / 1000.0, 等级 = r.Grade, 宽度m = r.Width, 材质 = r.Material, 县区 = r.District, 方向 = r.Direction == 0 ? "双向" : r.Direction > 0 ? "上行" : "下行", 校验结果 = string.IsNullOrEmpty(issues[r]) ? "已解析" : issues[r] }).ToList();
            if (Document != null)
            {
                for (int i = 0; i < recordGrid.Columns.Count; i++) recordGrid.Columns[i].FillWeight = i == 0 ? 14 : i == 9 ? 30 : 7;
                foreach (DataGridViewColumn column in recordGrid.Columns)
                    column.MinimumWidth = TextRenderer.MeasureText(column.HeaderText, Font).Width + 28;
                for (int i = 0; i < Document.Records.Count; i++) if (issues[Document.Records[i]].Length > 0)
                {
                    recordGrid.Rows[i].DefaultCellStyle.ForeColor = Color.Firebrick;
                    recordGrid.Rows[i].Cells[9].ToolTipText = issues[Document.Records[i]];
                }
            }
            int valid = checks.Count(c => c.Valid);
            Text = Document != null && !string.IsNullOrEmpty(Document.Id)
                ? "资产表管理 · " + Document.ImportedUtc.ToLocalTime().ToString("yyyy-MM-dd HH:mm") + " 导入版本"
                : "资产表管理 · 导入预览";
            status.Text = (Document == null ? "未选择统一资产表" : Document.Records.Count + " 条资产记录")
                + (issues != null && issues.Any(item => item.Value.Length > 0) ? "，" + issues.Count(item => item.Value.Length > 0) + " 条需处理" : "")
                + (projects.Count == 0 ? "" : "  ·  " + valid + " 个工程可出表，" + (checks.Count - valid) + " 个需处理");
            if (!string.IsNullOrEmpty(loadError)) status.Text = loadError;
            else if (Document != null && !File.Exists(Document.Source)) status.Text += "；源文件不存在，使用已保存的导入记录";
            outputHistoryTip.SetToolTip(status, status.Text);
            status.ForeColor = checks.Any(c => !c.Valid) ? Color.Firebrick : Color.FromArgb(28, 100, 79);
            accept.Enabled = !busy && Document != null && Document.Records.Count > 0 && (projects.Count == 0 || valid > 0);
        }
        private readonly ToolTip outputHistoryTip = new ToolTip();
        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            outputHistoryTip.Dispose();
            base.OnFormClosed(e);
        }
        private void Confirm()
        {
            if (Document == null || busy) return;
            try
            {
                if (!deferBinding) AssetLedgerService.SaveAndBind(Document, projects);
                DialogResult = DialogResult.OK; Close();
            }
            catch (Exception ex) { XtraMessageBox.Show(this, "资产表保存失败，原关联未改变。\r\n" + ex.Message, "保存失败"); }
        }
        private void SaveSample()
        {
            using (var dialog = new SaveFileDialog { Filter = "Excel 工作簿|*.xlsx", FileName = "资产表样例.xlsx", OverwritePrompt = true })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try { AssetLedgerExcel.WriteTemplate(dialog.FileName); }
                catch (Exception ex) { XtraMessageBox.Show(this, ex.Message, "样例保存失败"); }
            }
        }
    }
}
