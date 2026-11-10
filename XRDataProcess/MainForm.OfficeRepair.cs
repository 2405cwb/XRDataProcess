using System;
using System.Runtime.CompilerServices;
using System.Windows.Forms;
using DevExpress.XtraBars;

namespace XRDataProcess
{
    public partial class MainForm
    {
        /// <summary>
        /// 公共功能保留一个入口。检测与修复规则位于独立 OfficeRepairTool 项目，
        /// 此处仅负责打开窗口，避免把注册表与授权判断散落在主窗体中。
        /// </summary>
        private void InitializeOfficeRepairButton()
        {
            var button = new BarButtonItem
            {
                Caption = "报表环境检测",
                Name = "barButtonOfficeRepair",
                Id = ribbonControl1.MaxItemId++,
                RibbonStyle = DevExpress.XtraBars.Ribbon.RibbonItemStyles.Large
            };
            button.ImageOptions.Image = System.Drawing.SystemIcons.Shield.ToBitmap();
            ribbonControl1.Items.Add(button);
            ribbonPageGroup8.ItemLinks.Add(button);
            button.ItemClick += OfficeRepairButtonClick;
        }

        private void OfficeRepairButtonClick(object sender, ItemClickEventArgs e)
        {
            try
            {
                ShowOfficeRepairDialog();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "无法打开报表环境检测：" + ex.Message, "报表环境检测",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // 隔离到不内联的方法，使组件缺失时的程序集加载错误也能被上面的提示捕获。
        [MethodImpl(MethodImplOptions.NoInlining)]
        private void ShowOfficeRepairDialog()
        {
            // 模态窗口防止修复过程中主软件同时导出报表。
            using (var dialog = new OfficeRepairTool.MainForm()) dialog.ShowDialog(this);
        }
    }
}
