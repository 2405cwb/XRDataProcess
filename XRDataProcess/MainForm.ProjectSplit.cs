using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using DevExpress.XtraBars;

namespace XRDataProcess
{
    public partial class MainForm
    {
        private void InitializeProjectSplitButton()
        {
            var button = new BarButtonItem
            {
                Caption = "工程拆分",
                Name = "barButtonProjectSplit",
                Id = ribbonControl1.MaxItemId++,
                RibbonStyle = DevExpress.XtraBars.Ribbon.RibbonItemStyles.Large
            };
            Bitmap icon = CreateProjectSplitIcon();
            button.ImageOptions.LargeImage = icon;
            ribbonControl1.Items.Add(button);
            ribbonPageGroup8.ItemLinks.Add(button);
            button.ItemClick += (sender, args) =>
            {
                using (var dialog = new ProjectSplitTool.ProjectSplitDialog())
                    dialog.ShowDialog(this);
            };
            Disposed += (sender, args) => icon.Dispose();
        }

        private static Bitmap CreateProjectSplitIcon()
        {
            var icon = new Bitmap(32, 32);
            using (var graphics = Graphics.FromImage(icon))
            using (var road = new Pen(Color.FromArgb(41, 91, 151), 6f))
            using (var stripe = new Pen(Color.White, 1.2f))
            using (var cut = new Pen(Color.FromArgb(226, 133, 37), 1.6f))
            {
                graphics.SmoothingMode = SmoothingMode.AntiAlias;
                graphics.DrawLines(road, new[] { new Point(16, 28), new Point(16, 16), new Point(6, 5) });
                graphics.DrawLine(road, 16, 16, 26, 5);
                stripe.DashStyle = DashStyle.Dash;
                graphics.DrawLines(stripe, new[] { new Point(16, 28), new Point(16, 16), new Point(6, 5) });
                graphics.DrawLine(stripe, 16, 16, 26, 5);
                cut.DashStyle = DashStyle.Dash;
                graphics.DrawLine(cut, 4, 21, 28, 21);
            }
            return icon;
        }
    }
}
