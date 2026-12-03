using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using DevExpress.XtraEditors;
using ComboBox = System.Windows.Forms.ComboBox;

namespace XRDataProcess
{
    public partial class 导出景观报表区间
    {
        private readonly ComboBox assetMode = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
        private readonly Label assetSummary = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, AutoEllipsis = true };
        private readonly List<ProjectInfo> assetProjects = new List<ProjectInfo>();
        private AssetLedger pendingLedger;
        private string assetLoadError;
        private HashSet<string> validAssetProjects;
        internal bool UsesAssetSegmentation { get { return assetMode.SelectedIndex == 1; } }
        internal bool CanExport(ProjectInfo project) { return validAssetProjects == null || validAssetProjects.Contains(project._PrjPath); }

        private void InitializeAssetOptions(IEnumerable<ProjectInfo> projects)
        {
            if (projects != null) assetProjects.AddRange(projects);
            AutoScaleMode = AutoScaleMode.None;
            Font = new Font("Microsoft YaHei UI", 10F);
            BackColor = Color.White;
            Text = "TCI / SCI 景观报表输出设置";
            int line = Math.Max(Font.Height + 14, assetMode.PreferredHeight + 8);
            var strip = new TableLayoutPanel { Dock = DockStyle.Top, Height = line * 2 + 14, ColumnCount = 3, RowCount = 2, Padding = new Padding(10, 8, 10, 6), BackColor = Color.FromArgb(237, 244, 246) };
            strip.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); strip.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); strip.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            strip.RowStyles.Add(new RowStyle(SizeType.Absolute, line)); strip.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            strip.Controls.Add(new Label { Text = "分段方式", AutoSize = true, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Margin = new Padding(0, 0, 12, 0) }, 0, 0);
            strip.Controls.Add(assetMode, 1, 0);
            var manage = new SimpleButton { Text = "选择 / 查看资产表", Dock = DockStyle.Fill, MinimumSize = new Size(TextRenderer.MeasureText("选择 / 查看资产表", Font).Width + 30, line - 6) };
            manage.Appearance.Font = Font;
            strip.Controls.Add(manage, 2, 0); strip.Controls.Add(assetSummary, 0, 1); strip.SetColumnSpan(assetSummary, 3);
            var content = new Panel { Dock = DockStyle.Fill, AutoScroll = true };
            Controls.Remove(tableLayoutPanel1);
            tableLayoutPanel1.Controls.Remove(button_yes); tableLayoutPanel1.Controls.Remove(button_no);
            tableLayoutPanel1.RowStyles[8].SizeType = SizeType.Absolute; tableLayoutPanel1.RowStyles[8].Height = 0;
            for (int row = 0; row < 8; row++)
            {
                tableLayoutPanel1.RowStyles[row].SizeType = SizeType.Absolute;
                tableLayoutPanel1.RowStyles[row].Height = Math.Max(40, Font.Height + 22);
            }
            tableLayoutPanel1.Dock = DockStyle.Top; tableLayoutPanel1.Height = Math.Max(460, Font.Height * 28); tableLayoutPanel1.BackColor = Color.White;
            foreach (Control control in tableLayoutPanel1.Controls)
            {
                control.Font = Font;
                if (control is Label || control is CheckBox) control.BackColor = Color.Transparent;
                var combo = control as ComboBox;
                if (combo != null) { combo.Dock = DockStyle.None; combo.Anchor = AnchorStyles.Left | AnchorStyles.Right; combo.Margin = new Padding(6); }
            }
            tableLayoutPanel1.CellPaint += (s, e) =>
            {
                if (e.Row > 0 && e.Row % 2 == 1 && e.Row < tableLayoutPanel1.RowCount - 1)
                    using (var brush = new SolidBrush(Color.FromArgb(245, 247, 248))) e.Graphics.FillRectangle(brush, e.CellBounds);
            };
            content.Controls.Add(tableLayoutPanel1);
            content.Resize += (s, e) => tableLayoutPanel1.Height = Math.Max(content.ClientSize.Height, (tableLayoutPanel1.RowCount - 1) * (Font.Height + 22));
            var commands = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = line + 20, FlowDirection = FlowDirection.RightToLeft, WrapContents = false, Padding = new Padding(10, 6, 10, 6) };
            button_yes.Dock = button_no.Dock = DockStyle.None;
            button_yes.Margin = button_no.Margin = new Padding(4, 0, 4, 0);
            button_yes.Size = button_no.Size = new Size(110, line);
            commands.Controls.Add(button_no); commands.Controls.Add(button_yes);
            Controls.Add(content); Controls.Add(strip); Controls.Add(commands);
            Controls.SetChildIndex(content, 0); Controls.SetChildIndex(strip, 1); Controls.SetChildIndex(commands, 2);
            ClientSize = new Size(800, Math.Min(740, Screen.PrimaryScreen.WorkingArea.Height - 100));
            MinimumSize = new Size(740, 440); StartPosition = FormStartPosition.CenterParent;
            assetMode.Items.AddRange(new object[] { "常规分段", "按资产表分段" }); assetMode.SelectedIndex = 0;
            try { pendingLedger = AssetLedgerService.Suggested(assetProjects); }
            catch (Exception ex) { assetLoadError = ex.Message; }
            assetMode.SelectedIndexChanged += (s, e) =>
            {
                foreach (var combo in tableLayoutPanel1.Controls.OfType<ComboBox>()) combo.Enabled = !UsesAssetSegmentation;
                RefreshAssetSummary();
            };
            manage.Click += (s, e) =>
            {
                using (var dialog = new AssetLedgerDialog(assetProjects, true, pendingLedger))
                {
                    if (dialog.ShowDialog(this) != DialogResult.OK) return;
                    pendingLedger = dialog.Document; assetLoadError = null; assetMode.SelectedIndex = 1; RefreshAssetSummary();
                }
            };
            AcceptButton = button_yes; CancelButton = button_no;
            RefreshAssetSummary();
        }
        private void FitReportLayout()
        {
            int bands = Controls.Cast<Control>().Where(c => c.Dock == DockStyle.Top || c.Dock == DockStyle.Bottom).Sum(c => c.Height);
            int rows = (tableLayoutPanel1.RowCount - 1) * Math.Max(40, Font.Height + 22);
            int nonClientHeight = Height - ClientRectangle.Height;
            int targetHeight = Math.Min(Screen.FromControl(this).WorkingArea.Height - 100, bands + rows + nonClientHeight);
            Height = Math.Max(MinimumSize.Height, targetHeight);
        }
        private void RefreshAssetSummary()
        {
            assetSummary.ForeColor = UsesAssetSegmentation && pendingLedger == null ? Color.Firebrick : Color.FromArgb(37, 86, 96);
            assetSummary.Text = !UsesAssetSegmentation ? "工程打标与所选报表区间" : pendingLedger == null ? "请先选择可用资产表。" + assetLoadError : "资产来源：" + pendingLedger.Source;
        }
        private bool CommitAssetOptions()
        {
            validAssetProjects = null;
            if (!UsesAssetSegmentation) return true;
            if (pendingLedger == null) { MessageBox.Show(this, "请先选择或重新导入资产表。\r\n" + assetLoadError, "资产表校验"); return false; }
            var problems = new List<string>();
            validAssetProjects = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var project in assetProjects)
            {
                try
                {
                    var check = AssetLedgerService.Check(pendingLedger, project);
                    if (check.Valid) validAssetProjects.Add(project._PrjPath);
                    else problems.Add(project._RoadCode + "：" + check.Detail);
                }
                catch (Exception ex) { problems.Add(project._RoadCode + "：" + ex.Message); }
            }
            if (validAssetProjects.Count == 0) { MessageBox.Show(this, "没有通过资产校验的工程。\r\n" + string.Join("\r\n", problems.Take(10)), "资产表校验"); return false; }
            if (problems.Count > 0 && MessageBox.Show(this, "以下工程需处理，本次跳过；其余工程继续出表？\r\n" + string.Join("\r\n", problems.Take(10)), "资产表校验", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return false;
            try { AssetLedgerService.SaveAndBind(pendingLedger, assetProjects); return true; }
            catch (Exception ex) { MessageBox.Show(this, "资产表保存失败：" + ex.Message, "资产表校验"); return false; }
        }
    }
}
