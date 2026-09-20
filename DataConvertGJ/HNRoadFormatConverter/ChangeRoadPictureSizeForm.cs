using DevExpress.XtraEditors;
using DevExpress.XtraEditors.Mask;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace HNRoadFormatConverter
{
    /// <summary>
    /// 道路图片目标像素尺寸输入窗口。
    /// </summary>
    /// <remarks>
    /// 该窗口只负责收集和校验用户输入的目标宽度、目标高度，
    /// 不负责执行任何图片处理。真正的批处理由 RoadImageResizeService 完成。
    /// </remarks>
    public partial class ChangeRoadPictureSizeForm : DevExpress.XtraEditors.XtraForm
    {
        /// <summary>
        /// 预留的用户选择结果文本。
        /// 当前图片处理流程实际通过 getUserSize() 返回宽高，该属性保留以兼容原窗口结构。
        /// </summary>
        public string SelectedSize { get; private set; }

        /// <summary>
        /// 允许用户输入的最小单边像素值。
        /// 避免 0、负数或过小尺寸进入图片处理层。
        /// </summary>
        private const int MinSize = 10;

        /// <summary>
        /// 允许用户输入的最大单边像素值。
        /// 用于避免误输入极端尺寸造成单张图片内存占用过高。
        /// </summary>
        private const int MaxSize = 10000;

        /// <summary>
        /// 创建目标图片尺寸设置窗口。
        /// </summary>
        /// <param name="width">当前/原始图片宽度，用作宽度输入框默认值。</param>
        /// <param name="height">当前/原始图片高度，用作高度输入框默认值。</param>
        /// <remarks>
        /// 用户可以在默认值基础上输入更大的尺寸实现放大，也可以输入更小的尺寸实现缩小。
        /// 输入框使用数字掩码限制为 0~9，但最终合法范围仍由 getUserSize() 再次校验。
        /// </remarks>
        public ChangeRoadPictureSizeForm(int width, int height)
        {
          
            InitializeComponent();

            textEdit1.Text = width.ToString();
            textEdit2.Text = height.ToString();
            // 设置输入验证（只能输入数字）
            textEdit1.Properties.MaskSettings.Configure<MaskSettings.Regular>(settings =>
            {
                settings.MaskExpression = @"\d*"; // 仅允许输入数字（0-9）
            });
            textEdit2.Properties.MaskSettings.Configure<MaskSettings.Regular>(settings =>
            {
                settings.MaskExpression = @"\d*"; // 仅允许输入数字（0-9）
            });

        }

        /// <summary>
        /// 读取并校验用户输入的目标宽度和高度。
        /// </summary>
        /// <returns>
        /// 返回 (width, height) 元组，分别表示目标宽度和目标高度。
        /// </returns>
        /// <exception cref="ArgumentException">
        /// 输入不是有效整数，或者任一边超出 MinSize~MaxSize 范围时抛出。
        /// </exception>
        /// <remarks>
        /// 该方法既会在用户点击“确定”时用于验证，也会在主窗体读取最终参数时再次调用。
        /// 这样即使输入掩码失效或通过其它方式修改了文本，也不会把非法尺寸传给图片处理服务。
        /// </remarks>
        public (int width, int height) getUserSize()
        {

            if (!int.TryParse(textEdit1.Text, out int width) ||
                !int.TryParse(textEdit2.Text, out int height))
            {
                throw new ArgumentException("请输入有效的数字！");
            }
            // 验证尺寸范围
            if (width < MinSize || width > MaxSize ||
                height < MinSize || height > MaxSize)
            {
                throw new ArgumentException($"尺寸必须在 {MinSize}-{MaxSize} 之间！");
            }
            return (width, height);
        }

        /// <summary>
        /// 窗口 Load 事件。
        /// </summary>
        /// <param name="sender">当前窗口实例。</param>
        /// <param name="e">标准 WinForms Load 事件参数。</param>
        /// <remarks>
        /// 当前初始化工作已经放在构造函数中，因此此事件暂时无需额外逻辑。
        /// 保留该事件是为了兼容 Designer 中现有事件绑定，避免随意删除后造成设计器差异。
        /// </remarks>
        private void ChangeRoadPictureSizeForm_Load(object sender, EventArgs e)
        {

        }

        /// <summary>
        /// “确定”按钮点击事件。
        /// </summary>
        /// <param name="sender">确定按钮控件。</param>
        /// <param name="e">标准点击事件参数。</param>
        /// <remarks>
        /// 先调用 getUserSize() 触发完整参数验证。
        /// 验证成功后把 DialogResult 设置为 OK 并关闭窗口；
        /// 验证失败时只弹出提示，不关闭窗口，让用户继续修改输入。
        /// </remarks>
        private void simpleButton1_Click(object sender, EventArgs e)
        {
            try
            {
                // 触发验证
                var _ = getUserSize();
                this.DialogResult = DialogResult.OK;
                this.Close();
            }
            catch (ArgumentException ex)
            {
                XtraMessageBox.Show(ex.Message, "输入错误", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }


        /// <summary>
        /// “图片性能测试”按钮点击事件。
        /// </summary>
        /// <param name="sender">性能测试按钮控件。</param>
        /// <param name="e">标准点击事件参数。</param>
        /// <remarks>
        /// 打开独立的 RoadImagePerformanceTestForm。
        /// 测试窗口可以用一张典型 JPEG 自动生成 1 万/5 万/10 万甚至更多测试图片，
        /// 然后直接调用生产环境使用的 RoadImageResizeService 测量真实处理速度。
        /// 该功能不会使用或修改当前国检工程中的真实图片。
        /// </remarks>
        private void simpleButton3_Click(object sender, EventArgs e)
        {
            using (var testForm = new RoadImagePerformanceTestForm())
            {
                testForm.ShowDialog(this);
            }
        }

        /// <summary>
        /// “取消”按钮点击事件。
        /// </summary>
        /// <param name="sender">取消按钮控件。</param>
        /// <param name="e">标准点击事件参数。</param>
        /// <remarks>
        /// 将 DialogResult 设置为 Cancel 后关闭窗口，
        /// 主窗体检测到不是 OK 时会直接返回，不启动任何图片处理任务。
        /// </remarks>
        private void simpleButton2_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.Cancel;
            this.Close();
        }
    }
}