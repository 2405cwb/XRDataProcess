using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using DevExpress.XtraEditors;
using ComboBox = System.Windows.Forms.ComboBox;

namespace XRDataProcess
{
    public partial class 导出路面报表区间
    {
        private readonly ComboBox assetMode = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
        private readonly Label assetSummary = new Label { Dock = DockStyle.Fill, AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft };
        private List<ProjectInfo> assetProjects = new List<ProjectInfo>();
        private AssetLedger pendingLedger;
        private string assetLoadError;
        internal bool UsesAssetSegmentation { get { return assetMode.SelectedIndex >= 0 && assetModeValues[assetMode.SelectedIndex] == 2; } }
        private HashSet<string> validAssetProjects;
        private readonly List<int> assetModeValues = new List<int>();

        private void InitializeAssetOptions(IEnumerable<ProjectInfo> projects)
        {
            AutoScaleMode = AutoScaleMode.None;
            Font = new Font("Microsoft YaHei UI", 10F);
            BackColor = Color.White;
            tableLayoutPanel1.BackColor = Color.White;
            assetProjects = projects == null ? new List<ProjectInfo>() : projects.ToList();
            int line = Math.Max(Font.Height + 14, assetMode.PreferredHeight + 8);
            var strip = new TableLayoutPanel { Dock = DockStyle.Top, Height = line * 2 + 14, ColumnCount = 3, RowCount = 2, Padding = new Padding(10, 8, 10, 6), BackColor = Color.FromArgb(237, 244, 246) };
            strip.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); strip.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); strip.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            strip.RowStyles.Add(new RowStyle(SizeType.Absolute, line)); strip.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            strip.Controls.Add(new Label { Text = "分段方式", AutoSize = true, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Margin = new Padding(0, 0, 12, 0) }, 0, 0);
            strip.Controls.Add(assetMode, 1, 0);
            var manage = new SimpleButton { Text = "选择 / 查看资产表", Dock = DockStyle.Fill, MinimumSize = new Size(TextRenderer.MeasureText("选择 / 查看资产表", Font).Width + 30, line - 6) };
            strip.Controls.Add(manage, 2, 0); strip.Controls.Add(assetSummary, 0, 1); strip.SetColumnSpan(assetSummary, 3);
            var content = new Panel { Dock = DockStyle.Fill, AutoScroll = true };
            Controls.Remove(tableLayoutPanel1);
            tableLayoutPanel1.Dock = DockStyle.Top;
            content.Controls.Add(tableLayoutPanel1);
            tableLayoutPanel1.Controls.Remove(button_yes);
            tableLayoutPanel1.Controls.Remove(button_no);
            tableLayoutPanel1.RowCount = 19;
            tableLayoutPanel1.Height = 760;
            var commands = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 50, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(10, 6, 10, 6) };
            button_yes.Size = button_no.Size = new Size(110, 34);
            button_yes.Dock = button_no.Dock = DockStyle.None;
            commands.Controls.Add(button_no); commands.Controls.Add(button_yes);
            Controls.Add(content); Controls.Add(strip); Controls.Add(commands);
            Controls.SetChildIndex(content, 0); Controls.SetChildIndex(strip, 1); Controls.SetChildIndex(commands, 2);
            ClientSize = new Size(Math.Max(ClientSize.Width, 780), Math.Min(940, Screen.PrimaryScreen.WorkingArea.Height - 100));
            Text = "报表输出设置";
            assetMode.Items.Add("常规分段"); assetModeValues.Add(0);
            assetMode.Items.Add("按资产表分段"); assetModeValues.Add(2);
            assetMode.SelectedIndex = 0;
            try { pendingLedger = AssetLedgerService.Suggested(assetProjects); }
            catch (Exception ex) { assetLoadError = ex.Message; }
            assetMode.SelectedIndexChanged += (s, e) => RefreshAssetSummary();
            manage.Click += (s, e) =>
            {
                using (var dialog = new AssetLedgerDialog(assetProjects, true, pendingLedger))
                {
                    if (dialog.ShowDialog(this) != DialogResult.OK) return;
                    pendingLedger = dialog.Document;
                    assetLoadError = null;
                    assetMode.SelectedIndex = assetModeValues.IndexOf(2);
                    RefreshAssetSummary();
                }
            };
            RefreshAssetSummary();
        }
        private void RefreshAssetSummary()
        {
            int selected = assetModeValues[assetMode.SelectedIndex];
            assetSummary.ForeColor = Color.FromArgb(37, 86, 96);
            if (selected < 2) { assetSummary.Text = "工程打标与所选报表区间"; return; }
            try
            {
                var ledger = pendingLedger;
                assetSummary.Text = ledger == null ? "请先选择资产表。" + assetLoadError : "资产来源：" + ledger.Source;
                if (ledger == null) assetSummary.ForeColor = Color.Firebrick;
            }
            catch (Exception ex) { assetSummary.ForeColor = Color.Firebrick; assetSummary.Text = "请指定资产表：" + ex.Message; }
        }
        private bool CommitAssetOptions()
        {
            int selected = assetModeValues[assetMode.SelectedIndex];
            if (selected >= 2)
            {
                if (pendingLedger == null)
                {
                    MessageBox.Show(this, "资产表不可用，请选择或重新导入。\r\n" + assetLoadError, "资产表校验", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
                var problems = new List<string>();
                validAssetProjects = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var project in assetProjects)
                {
                    try
                    {
                        var check = AssetLedgerService.Check(pendingLedger ?? AssetLedgerService.ForProject(project), project);
                        if (check.Valid) validAssetProjects.Add(project._PrjPath);
                        else problems.Add(project._RoadCode + " " + project._RoadName + "：" + check.Detail);
                    }
                    catch (Exception ex) { problems.Add(project._RoadCode + "：" + ex.Message); }
                }
                if (validAssetProjects.Count == 0)
                {
                    MessageBox.Show(this, "没有通过资产表校验的工程。请选择或修正资产表。\r\n\r\n" + string.Join("\r\n", problems.Take(12)), "资产表校验", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
                if (problems.Count > 0 && MessageBox.Show(this, problems.Count + " 个工程需处理，本次跳过；其余 " + validAssetProjects.Count + " 个工程继续出表？\r\n\r\n" + string.Join("\r\n", problems.Take(12)), "资产表校验", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return false;
                try
                {
                    if (pendingLedger != null) AssetLedgerService.SaveAndBind(pendingLedger, assetProjects);
                    else
                    {
                        // 第一次沿用旧数据库时也建立工程快照，后续不再依赖安装目录。
                        var legacyGroups = assetProjects.Where(p => validAssetProjects.Contains(p._PrjPath))
                            .Select(p => new { Project = p, Ledger = AssetLedgerService.ForProject(p) })
                            .Where(item => string.IsNullOrEmpty(item.Ledger.Id)).GroupBy(item => item.Ledger.Source, StringComparer.OrdinalIgnoreCase);
                        foreach (var group in legacyGroups)
                        {
                            AssetLedgerService.SaveAndBind(group.First().Ledger, group.Select(item => item.Project));
                        }
                    }
                }
                catch (Exception ex) { MessageBox.Show(this, "资产表保存失败：" + ex.Message, "资产表校验"); return false; }
            }
            else validAssetProjects = null;
            return true;
        }
        internal bool CanExport(ProjectInfo project) { return validAssetProjects == null || validAssetProjects.Contains(project._PrjPath); }
    }
}
