using DevExpress.XtraEditors;
using Farmework.Other.enumTools;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace XRDataProcess.toolForms
{

    
    public partial class gjModelSelectForm : DevExpress.XtraEditors.XtraForm
    {
        XRSetting _Setting = XRSetting.GetInstance();
        private readonly Dictionary<string, CheckEdit> outputChecks = new Dictionary<string, CheckEdit>();
        private TableLayoutPanel outputLayout;
        private readonly ToolTip outputTips = new ToolTip();
        public HashSet<string> SelectedOutputs { get; private set; }
        public bool UsesOutputSelection { get; private set; }
        private readonly ComboBoxEdit segmentation = new ComboBoxEdit();
        private readonly List<ProjectInfo> projects;
        private AssetLedger pendingLedger;
        private string assetLoadError;
        private readonly Label assetSource = new Label { Dock = DockStyle.Fill, AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft };
        public bool UsesAssetSegmentation { get { return segmentation.SelectedIndex == 1; } }
        public gjModelSelectForm() : this(new ProjectInfo[0]) { }
        internal gjModelSelectForm(IEnumerable<ProjectInfo> selectedProjects)
        {  
            projects = selectedProjects.ToList();
            this.StartPosition = FormStartPosition.CenterParent;
            InitializeComponent();
            BuildOutputOptions();
            try { pendingLedger = AssetLedgerService.Suggested(projects); }
            catch (Exception ex) { assetLoadError = ex.Message; }
            RefreshAssetSource();
        }

        private void simpleButton1_Click(object sender, EventArgs e)
        {
            hnEnumTools.CityModelItem mode;
            if (!Enum.TryParse(comboBoxEdit1.Text, out mode)) return;
            SelectedOutputs = new HashSet<string>(outputChecks.Where(p => p.Value.Visible && p.Value.Checked).Select(p => p.Key));
            UsesOutputSelection = mode == hnEnumTools.CityModelItem.公路路面技术状况自动化检测规程
                || mode == hnEnumTools.CityModelItem.河南省单位一农村路定制
                || mode == hnEnumTools.CityModelItem.农养国省道路况检测数据提交格式_2026年;
            if (UsesOutputSelection && SelectedOutputs.Count == 0)
            {
                XtraMessageBox.Show(this, "请至少选择一项输出内容。", "国检转换");
                return;
            }
            if (UsesOutputSelection && UsesAssetSegmentation)
            {
                if (pendingLedger == null) { XtraMessageBox.Show(this, "请先选择可用的资产表。\r\n" + assetLoadError, "国检转换"); return; }
                var problems = new List<string>();
                foreach (var project in projects)
                {
                    try { var check = AssetLedgerService.Check(pendingLedger, project); if (!check.Valid) problems.Add(project._RoadCode + "：" + check.Detail); }
                    catch (Exception ex) { problems.Add(project._RoadCode + "：" + ex.Message); }
                }
                if (projects.Count > 0 && problems.Count == projects.Count)
                {
                    XtraMessageBox.Show(this, "没有通过资产校验的工程，请修正或重新选择资产表。\r\n" + string.Join("\r\n", problems.Take(10)), "国检转换"); return;
                }
                if (problems.Count > 0 && XtraMessageBox.Show(this, "以下工程无法按当前资产表转换，其余工程继续？\r\n" + string.Join("\r\n", problems.Take(10)), "资产表校验", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
                try { AssetLedgerService.SaveAndBind(pendingLedger, projects); }
                catch (Exception ex) { XtraMessageBox.Show(this, "资产表保存失败：" + ex.Message, "国检转换"); return; }
            }
            _Setting.gjStandardNew = mode;
            this.DialogResult = DialogResult.OK;
           
            this.Close();
        }

        private void BuildOutputOptions()
        {
            Text = "国检转换 - 输出设置";
            AutoScaleMode = AutoScaleMode.None;
            Font = new Font("Microsoft YaHei UI", 10F);
            BackColor = Color.White;
            ClientSize = new Size(840, 460);
            MinimumSize = Size;
            MaximizeBox = false;
            int line = Math.Max(36, Font.Height + 16);
            var inputs = new TableLayoutPanel { Dock = DockStyle.Top, Height = line * 3 + 22, ColumnCount = 3, RowCount = 3, Padding = new Padding(20, 12, 20, 8), BackColor = Color.FromArgb(237, 244, 246) };
            inputs.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            inputs.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            inputs.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            for (int row = 0; row < 3; row++) inputs.RowStyles.Add(new RowStyle(SizeType.Percent, 33.333F));
            Controls.Remove(labelControl1); Controls.Remove(comboBoxEdit1);
            labelControl1.Dock = DockStyle.Fill; labelControl1.AutoSizeMode = LabelAutoSizeMode.Default;
            labelControl1.MinimumSize = new Size(TextRenderer.MeasureText(labelControl1.Text, Font).Width + 16, 0);
            comboBoxEdit1.Dock = DockStyle.Fill;
            comboBoxEdit1.Properties.Appearance.Font = Font;
            labelControl1.Appearance.Font = Font;
            inputs.Controls.Add(labelControl1, 0, 0); inputs.Controls.Add(comboBoxEdit1, 1, 0); inputs.SetColumnSpan(comboBoxEdit1, 2);
            var segmentLabel = new Label { Text = "分段依据", AutoSize = true, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
            inputs.Controls.Add(segmentLabel, 0, 1);
            segmentation.Properties.TextEditStyle = DevExpress.XtraEditors.Controls.TextEditStyles.DisableTextEditor;
            segmentation.Properties.Items.AddRange(new object[] { "国检规定区间（不使用资产表）", "按资产表分段" });
            segmentation.SelectedIndex = 0; segmentation.Dock = DockStyle.Fill;
            segmentation.Properties.Appearance.Font = Font;
            inputs.Controls.Add(segmentation, 1, 1);
            var assets = new SimpleButton { Text = "选择 / 查看资产表", Dock = DockStyle.Fill, MinimumSize = new Size(TextRenderer.MeasureText("选择 / 查看资产表", Font).Width + 28, 0) };
            assets.Appearance.Font = Font;
            inputs.Controls.Add(assets, 2, 1); Controls.Add(inputs);
            inputs.Controls.Add(assetSource, 0, 2); inputs.SetColumnSpan(assetSource, 3);
            outputTips.SetToolTip(segmentation, "默认使用国检规定的采样区间，不受报表资产设置影响。按资产表分段时，统计成果采用资产区间及材质；原始断面和高程仍按原始采样间距输出。请确认接收方允许资产区间。 ");
            segmentation.SelectedIndexChanged += (s, e) => RefreshAssetSource();
            assets.Click += (s, e) =>
            {
                using (var dialog = new AssetLedgerDialog(projects, true, pendingLedger))
                {
                    if (dialog.ShowDialog(this) == DialogResult.OK)
                    {
                        pendingLedger = dialog.Document; assetLoadError = null;
                        segmentation.SelectedIndex = 1; RefreshAssetSource();
                    }
                }
            };
            comboBoxEdit1.Properties.TextEditStyle = DevExpress.XtraEditors.Controls.TextEditStyles.DisableTextEditor;
            var group = new GroupControl { Text = "输出内容", Dock = DockStyle.Fill };
            group.AppearanceCaption.Font = Font;
            var body = new Panel { Dock = DockStyle.Fill, Padding = new Padding(20, 4, 20, 8) }; body.Controls.Add(group);
            outputLayout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 3, Padding = new Padding(12) };
            for (int i = 0; i < 3; i++) outputLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.333F));
            for (int i = 0; i < 3; i++) outputLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 33.333F));
            string[] keys = { "DR", "IRI", "RD", "PB", "MPD", "LBIFile", "RIFile", "RDFile", "TTFile" };
            string[] labels = { "DR（病害）", "IRI（平整度）", "RD（车辙）", "PB（跳车）", "MPD（构造深度）", "LBIFile（空间定位）", "RIFile（纵断面高程）", "RDFile（原始横断面）", "TTFile（纹理高程）" };
            for (int i = 0; i < keys.Length; i++)
            {
                var box = new CheckEdit { Text = labels[i], Checked = true, Dock = DockStyle.Fill };
                box.Properties.Appearance.Font = Font;
                outputChecks.Add(keys[i], box);
                outputTips.SetToolTip(box, "仅加载并生成勾选的成果；未勾选项不检查其专属数据，也不创建对应目录。");
                outputLayout.Controls.Add(box, i % 3, i / 3);
            }
            group.Controls.Add(outputLayout);
            Controls.Add(body);
            Controls.Remove(simpleButton1); Controls.Remove(simpleButton2);
            var commands = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = line + 16, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(16, 6, 16, 6) };
            simpleButton1.Size = simpleButton2.Size = new Size(Math.Max(110, Font.Height * 6), line);
            simpleButton1.Appearance.Font = simpleButton2.Appearance.Font = Font;
            commands.Controls.Add(simpleButton2); commands.Controls.Add(simpleButton1); Controls.Add(commands);
            Controls.SetChildIndex(body, 0); Controls.SetChildIndex(inputs, 1); Controls.SetChildIndex(commands, 2);
            simpleButton1.Text = "开始导出";
            AcceptButton = simpleButton1;
            CancelButton = simpleButton2;
            comboBoxEdit1.SelectedIndexChanged += (s, e) => RefreshOutputOptions();
            Disposed += (s, e) => { outputTips.Dispose(); foreach (var box in outputChecks.Values) box.Dispose(); };
        }

        private void RefreshAssetSource()
        {
            assetSource.ForeColor = UsesAssetSegmentation && pendingLedger == null ? Color.Firebrick : Color.FromArgb(37, 86, 96);
            assetSource.Text = !UsesAssetSegmentation ? "国检规定区间" : pendingLedger == null ? "资产记录不可用：" + assetLoadError : "资产来源：" + pendingLedger.Source;
            outputTips.SetToolTip(assetSource, assetSource.Text);
        }

        private void RefreshOutputOptions()
        {
            bool standard = comboBoxEdit1.Text == hnEnumTools.CityModelItem.公路路面技术状况自动化检测规程.ToString()
                || comboBoxEdit1.Text == hnEnumTools.CityModelItem.河南省单位一农村路定制.ToString();
            bool national = comboBoxEdit1.Text == hnEnumTools.CityModelItem.农养国省道路况检测数据提交格式_2026年.ToString();
            bool rural = _Setting.ParmStyle == StandardParmType.RuralRoadlowLevel;
            outputLayout.SuspendLayout();
            outputLayout.Controls.Clear();
            outputLayout.ColumnCount = rural || national ? 2 : 3;
            outputLayout.RowCount = rural || national ? 2 : 3;
            outputLayout.ColumnStyles.Clear();
            outputLayout.RowStyles.Clear();
            for (int i = 0; i < outputLayout.ColumnCount; i++)
                outputLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F / outputLayout.ColumnCount));
            for (int i = 0; i < outputLayout.RowCount; i++)
                outputLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F / outputLayout.RowCount));
            int index = 0;
            foreach (var pair in outputChecks)
            {
                bool available = standard ? (!rural || new[] { "DR", "IRI", "LBIFile", "RIFile" }.Contains(pair.Key))
                    : national && new[] { "IRI", "RD", "PB", "LBIFile" }.Contains(pair.Key);
                pair.Value.Visible = available;
                if (available)
                {
                    outputLayout.Controls.Add(pair.Value, index % outputLayout.ColumnCount, index / outputLayout.ColumnCount);
                    index++;
                }
            }
            outputChecks["LBIFile"].Text = national ? "GPS（空间定位）" : "LBIFile（空间定位）";
            outputChecks["RD"].Text = national ? "RDFile（车辙结果）" : "RD（车辙）";
            outputChecks["PB"].Text = national ? "BUMP（跳车）" : "PB（跳车）";
            outputLayout.Parent.Visible = standard || national;
            outputLayout.ResumeLayout();
        }

        private void simpleButton2_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.Cancel;
        }

        private void gjModelSelectForm_Load(object sender, EventArgs e)
        {
            this.comboBoxEdit1.Properties.Items.Clear();
            this.comboBoxEdit1.Properties.Items.Add("公路路面技术状况自动化检测规程"); 
            //this.comboBoxEdit1.Properties.Items.Add("交通部2024规范");
            if (_Setting.ParmStyle == StandardParmType.RuralRoadlowLevel)
                this.comboBoxEdit1.Properties.Items.Add("河南省单位一农村路定制");
            if (_Setting.ParmStyle != StandardParmType.RuralRoadlowLevel)
                this.comboBoxEdit1.Properties.Items.Add("农养国省道路况检测数据提交格式_2026年");
             // this.comboBoxEdit1.Properties.Items.Add("湖南省单位一定制");
             //this.comboBoxEdit1.Properties.Items.Add("重庆市单位一定制");
             //this.comboBoxEdit1.Properties.Items.Add("甘肃省单位一定制");
             // this.comboBoxEdit1.Properties.Items.Add("河北省单位一定制");
             // this.comboBoxEdit1.Properties.Items.Add("河北省单位二定制"); 
             //this.comboBoxEdit1.Properties.Items.Add("安徽省单位一定制");
             //this.comboBoxEdit1.Properties.Items.Add("广东省单位一定制");
            for (int i = 0; i < this.comboBoxEdit1.Properties.Items.Count; i++)
            {
                string curStr = this.comboBoxEdit1.Properties.Items[i].ToString();
                if (curStr == _Setting.gjStandardNew.ToString())
                {
                    this.comboBoxEdit1.SelectedIndex = i;
                    break;
                }
            }
            if (comboBoxEdit1.SelectedIndex < 0) comboBoxEdit1.SelectedIndex = 0;
            RefreshOutputOptions();
        }
    }
}
