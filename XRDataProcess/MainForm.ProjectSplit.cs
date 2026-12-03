using DevExpress.XtraBars;

namespace XRDataProcess
{
    public partial class MainForm
    {
        private void ProjectSplitButtonClick(object sender, ItemClickEventArgs e)
        {
            using (var dialog = new ProjectSplitTool.ProjectSplitDialog())
                dialog.ShowDialog(this);
        }
    }
}
