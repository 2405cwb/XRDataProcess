using DevExpress.XtraEditors;
using HNRoadFormatConverter.Services.ImageProcessing;
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace HNRoadFormatConverter
{
    /// <summary>
    /// 道路图片批处理性能测试窗口。
    /// </summary>
    /// <remarks>
    /// <para>
    /// 该窗口只负责性能测试的参数输入、进度显示和流程编排，
    /// 测试图片生成由 <see cref="RoadImageTestDataService"/> 完成，
    /// 真正的图片缩放仍然调用生产环境使用的 <see cref="RoadImageResizeService"/>。
    /// 因此测试结果能够直接反映当前图片处理服务在这台电脑上的实际吞吐量。
    /// </para>
    /// <para>
    /// 测试流程分成两步：
    /// 1. 先从一张代表性道路 JPEG 生成 N 张独立测试图片；
    /// 2. 再对这些测试图片执行真实的“读文件→解码→缩放→JPEG 编码→原地覆盖”。
    /// 测试集生成耗时与图片处理耗时分开统计，不会混在一起。
    /// </para>
    /// </remarks>
    internal sealed class RoadImagePerformanceTestForm : XtraForm
    {
        private readonly TextBox _sourceTextBox = new TextBox();
        private readonly Button _browseSourceButton = new Button();
        private readonly Label _sourceInfoLabel = new Label();
        private readonly NumericUpDown _imageCountNumeric = new NumericUpDown();
        private readonly NumericUpDown _targetWidthNumeric = new NumericUpDown();
        private readonly NumericUpDown _targetHeightNumeric = new NumericUpDown();
        private readonly TextBox _outputTextBox = new TextBox();
        private readonly Button _browseOutputButton = new Button();
        private readonly Label _diskEstimateLabel = new Label();
        private readonly System.Windows.Forms.ProgressBar _progressBar = new System.Windows.Forms.ProgressBar();
        private readonly Label _statusLabel = new Label();
        private readonly Button _generateButton = new Button();
        private readonly Button _runButton = new Button();
        private readonly Button _deleteButton = new Button();
        private readonly Button _closeButton = new Button();

        /// <summary>
        /// 当前已经成功生成的测试集根目录。
        /// 为空表示还没有可运行的测试数据。
        /// </summary>
        private string _currentTestRoot;

        /// <summary>
        /// 当前测试集中实际成功生成的 JPEG 文件数量。
        /// </summary>
        private int _currentTestImageCount;

        /// <summary>
        /// 标记当前窗口是否正在生成、处理或删除测试数据。
        /// 用于防止用户连续点击多个操作造成同一批文件被同时读写/删除。
        /// </summary>
        private bool _isBusy;

        /// <summary>
        /// 创建性能测试窗口并初始化全部控件。
        /// </summary>
        /// <remarks>
        /// 本窗口采用代码方式创建控件，而不是再增加一份 Designer.cs。
        /// 这样可以减少对原主窗体设计器的影响，同时把性能测试作为完全独立的小工具维护。
        /// </remarks>
        public RoadImagePerformanceTestForm()
        {
            InitializeUi();
            LoadDefaultValues();
        }

        /// <summary>
        /// 创建和布局性能测试窗口控件，并注册事件。
        /// </summary>
        private void InitializeUi()
        {
            Text = "道路图片批处理性能测试";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new System.Drawing.Size(760, 540);

            int labelX = 25;
            int inputX = 140;
            int rowY = 25;
            int rowHeight = 42;

            AddLabel("测试样图：", labelX, rowY + 5, 105);
            _sourceTextBox.SetBounds(inputX, rowY, 490, 28);
            _sourceTextBox.ReadOnly = true;
            _browseSourceButton.SetBounds(640, rowY - 1, 90, 30);
            _browseSourceButton.Text = "选择...";
            _browseSourceButton.Click += BrowseSourceButton_Click;
            Controls.Add(_sourceTextBox);
            Controls.Add(_browseSourceButton);

            rowY += rowHeight;
            AddLabel("样图信息：", labelX, rowY + 5, 105);
            _sourceInfoLabel.SetBounds(inputX, rowY + 3, 590, 28);
            _sourceInfoLabel.Text = "尚未选择样图";
            Controls.Add(_sourceInfoLabel);

            rowY += rowHeight;
            AddLabel("测试数量：", labelX, rowY + 5, 105);
            _imageCountNumeric.SetBounds(inputX, rowY, 150, 28);
            _imageCountNumeric.Minimum = 1;
            _imageCountNumeric.Maximum = 1000000;
            _imageCountNumeric.Increment = 1000;
            _imageCountNumeric.Value = 10000;
            _imageCountNumeric.ThousandsSeparator = true;
            _imageCountNumeric.ValueChanged += delegate { UpdateDiskEstimate(); };
            Controls.Add(_imageCountNumeric);
            AddLabel("张（建议先 1,000，再 10,000）", 305, rowY + 5, 260);

            rowY += rowHeight;
            AddLabel("目标尺寸：", labelX, rowY + 5, 105);
            _targetWidthNumeric.SetBounds(inputX, rowY, 120, 28);
            _targetHeightNumeric.SetBounds(305, rowY, 120, 28);
            ConfigureSizeNumeric(_targetWidthNumeric);
            ConfigureSizeNumeric(_targetHeightNumeric);
            Controls.Add(_targetWidthNumeric);
            AddLabel("×", 275, rowY + 5, 20);
            Controls.Add(_targetHeightNumeric);
            AddLabel("像素（可比原图大，也可比原图小）", 440, rowY + 5, 280);

            rowY += rowHeight;
            AddLabel("测试目录：", labelX, rowY + 5, 105);
            _outputTextBox.SetBounds(inputX, rowY, 490, 28);
            _browseOutputButton.SetBounds(640, rowY - 1, 90, 30);
            _browseOutputButton.Text = "选择...";
            _browseOutputButton.Click += BrowseOutputButton_Click;
            Controls.Add(_outputTextBox);
            Controls.Add(_browseOutputButton);

            rowY += rowHeight;
            AddLabel("空间估算：", labelX, rowY + 5, 105);
            _diskEstimateLabel.SetBounds(inputX, rowY + 3, 590, 28);
            Controls.Add(_diskEstimateLabel);

            rowY += rowHeight + 5;
            _progressBar.SetBounds(25, rowY, 705, 24);
            _progressBar.Minimum = 0;
            _progressBar.Maximum = 1000;
            Controls.Add(_progressBar);

            rowY += 35;
            _statusLabel.SetBounds(25, rowY, 705, 105);
            _statusLabel.BorderStyle = BorderStyle.FixedSingle;
            _statusLabel.Padding = new Padding(8);
            _statusLabel.Text =
                "先生成测试数据，再点击“开始性能测试”。\r\n" +
                "测试数据生成时间不会计入图片缩放耗时。\r\n" +
                "如果目标尺寸与样图完全相同，测到的是“快速跳过”速度，而不是缩放速度。";
            Controls.Add(_statusLabel);

            rowY += 120;
            _generateButton.SetBounds(25, rowY, 150, 36);
            _generateButton.Text = "生成测试数据";
            _generateButton.Click += GenerateButton_Click;
            Controls.Add(_generateButton);

            _runButton.SetBounds(190, rowY, 150, 36);
            _runButton.Text = "开始性能测试";
            _runButton.Enabled = false;
            _runButton.Click += RunButton_Click;
            Controls.Add(_runButton);

            _deleteButton.SetBounds(355, rowY, 150, 36);
            _deleteButton.Text = "删除测试数据";
            _deleteButton.Enabled = false;
            _deleteButton.Click += DeleteButton_Click;
            Controls.Add(_deleteButton);

            _closeButton.SetBounds(580, rowY, 150, 36);
            _closeButton.Text = "关闭";
            _closeButton.Click += delegate { Close(); };
            Controls.Add(_closeButton);

            FormClosing += RoadImagePerformanceTestForm_FormClosing;
        }

        /// <summary>
        /// 加载默认样图、默认测试目录和默认目标尺寸。
        /// </summary>
        /// <remarks>
        /// 工程会把 TestAssets\典型道路测试图.jpg 复制到输出目录。
        /// 如果该文件存在，测试窗口打开后可以直接使用，不需要用户额外找几万张图片。
        /// </remarks>
        private void LoadDefaultValues()
        {
            string defaultSample = Path.Combine(
                AppDomain.CurrentDomain.BaseDirectory,
                "TestAssets",
                "典型道路测试图.jpg");

            if (File.Exists(defaultSample))
            {
                SetSourceImage(defaultSample);
            }

            string documents = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            _outputTextBox.Text = Path.Combine(documents, "RoadImagePerformanceTests");
            UpdateDiskEstimate();
        }

        /// <summary>
        /// 配置目标宽度/高度输入框的合法范围。
        /// </summary>
        private static void ConfigureSizeNumeric(NumericUpDown numeric)
        {
            numeric.Minimum = 10;
            numeric.Maximum = 10000;
            numeric.Value = 1000;
            numeric.ThousandsSeparator = true;
        }

        /// <summary>
        /// 在窗口上快速创建一个普通 Label。
        /// </summary>
        private void AddLabel(string text, int x, int y, int width)
        {
            Label label = new Label
            {
                Text = text,
                AutoSize = false,
                TextAlign = System.Drawing.ContentAlignment.MiddleLeft
            };
            label.SetBounds(x, y, width, 24);
            Controls.Add(label);
        }

        /// <summary>
        /// “选择测试样图”按钮事件。
        /// </summary>
        private void BrowseSourceButton_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog dialog = new OpenFileDialog())
            {
                dialog.Title = "选择一张具有代表性的道路 JPEG 图片";
                dialog.Filter = "JPEG 图片 (*.jpg;*.jpeg)|*.jpg;*.jpeg";
                dialog.CheckFileExists = true;

                if (dialog.ShowDialog(this) == DialogResult.OK)
                {
                    SetSourceImage(dialog.FileName);
                }
            }
        }

        /// <summary>
        /// 设置当前测试样图，并读取 JPEG 头中的宽高作为默认目标尺寸参考。
        /// </summary>
        /// <param name="path">JPEG 样图完整路径。</param>
        private void SetSourceImage(string path)
        {
            _sourceTextBox.Text = path;

            FileInfo info = new FileInfo(path);
            if (JpegHeaderReader.TryGetDimensions(path, out int width, out int height))
            {
                _sourceInfoLabel.Text =
                    $"{width:N0} × {height:N0}，文件大小 {FormatBytes(info.Length)}";

                // 默认设置为原图的 75%，确保第一次测试真正走“解码+缩放+编码”路径。
                // 用户仍然可以自行输入更大尺寸测试放大性能。
                int defaultWidth = Math.Max(10, (int)Math.Round(width * 0.75));
                int defaultHeight = Math.Max(10, (int)Math.Round(height * 0.75));
                _targetWidthNumeric.Value = Math.Min(_targetWidthNumeric.Maximum, defaultWidth);
                _targetHeightNumeric.Value = Math.Min(_targetHeightNumeric.Maximum, defaultHeight);
            }
            else
            {
                _sourceInfoLabel.Text = "无法通过 JPEG 文件头读取尺寸，但仍可尝试生成测试集。";
            }

            UpdateDiskEstimate();
        }

        /// <summary>
        /// “选择测试数据目录”按钮事件。
        /// </summary>
        private void BrowseOutputButton_Click(object sender, EventArgs e)
        {
            using (FolderBrowserDialog dialog = new FolderBrowserDialog())
            {
                dialog.Description = "请选择用于生成性能测试图片的磁盘目录";
                dialog.SelectedPath = Directory.Exists(_outputTextBox.Text) ? _outputTextBox.Text : string.Empty;

                if (dialog.ShowDialog(this) == DialogResult.OK)
                {
                    _outputTextBox.Text = dialog.SelectedPath;
                    UpdateDiskEstimate();
                }
            }
        }

        /// <summary>
        /// 根据样图大小和测试数量更新预计测试集空间。
        /// </summary>
        private void UpdateDiskEstimate()
        {
            long estimatedBytes = RoadImageTestDataService.EstimateRequiredBytes(
                _sourceTextBox.Text,
                (int)_imageCountNumeric.Value);

            if (estimatedBytes <= 0)
            {
                _diskEstimateLabel.Text = "选择样图后显示预计占用空间。";
                return;
            }

            _diskEstimateLabel.Text =
                $"生成前约需 {FormatBytes(estimatedBytes)}（不含文件系统开销；放大后最终占用可能增加）";
        }

        /// <summary>
        /// “生成测试数据”按钮事件。
        /// </summary>
        /// <remarks>
        /// 该阶段只准备独立测试 JPEG 文件，生成耗时单独显示，
        /// 不计入后续图片处理性能结果。
        /// </remarks>
        private async void GenerateButton_Click(object sender, EventArgs e)
        {
            if (_isBusy)
                return;

            string sourcePath = _sourceTextBox.Text;
            string outputPath = _outputTextBox.Text;
            int imageCount = (int)_imageCountNumeric.Value;

            if (string.IsNullOrWhiteSpace(sourcePath) || !File.Exists(sourcePath))
            {
                XtraMessageBox.Show(this, "请先选择有效的 JPEG 测试样图。", "提示",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(outputPath))
            {
                XtraMessageBox.Show(this, "请选择测试数据保存目录。", "提示",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            long estimatedBytes = RoadImageTestDataService.EstimateRequiredBytes(sourcePath, imageCount);

            // 在真正开始复制前尽量检查目标磁盘剩余空间。
            // 如果预计基础空间已经超过可用空间，直接阻止生成，避免把客户电脑磁盘写满。
            // 这里只能做基础估算：如果后续测试把图片大幅放大，最终文件总体积还可能进一步增长。
            long availableBytes = TryGetAvailableFreeSpace(outputPath);
            if (availableBytes > 0 && estimatedBytes > availableBytes)
            {
                XtraMessageBox.Show(
                    this,
                    "预计测试集需要约 " + FormatBytes(estimatedBytes) +
                    "，但目标磁盘当前可用空间约为 " + FormatBytes(availableBytes) +
                    "。\n\n请减少测试数量或选择其它磁盘。",
                    "磁盘空间不足",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            string availableText = availableBytes > 0
                ? "\n目标磁盘可用空间：" + FormatBytes(availableBytes) + "。"
                : string.Empty;

            string confirmText =
                $"将生成 {imageCount:N0} 张独立测试图片。\n" +
                $"预计基础占用：{FormatBytes(estimatedBytes)}。" + availableText + "\n\n" +
                "测试数据会创建在新的独立子目录中，不会修改样图。\n" +
                "是否开始生成？";

            if (XtraMessageBox.Show(this, confirmText, "生成性能测试数据",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            {
                return;
            }

            SetBusy(true);
            _progressBar.Value = 0;
            _statusLabel.Text = "正在生成测试图片……";

            ConcurrentBag<string> errors = new ConcurrentBag<string>();
            var progress = new Progress<RoadImageTestDataProgress>(state =>
            {
                SetProgressBar(state.Percentage);
                _statusLabel.Text =
                    $"正在生成测试数据：{state.FinishedCount:N0} / {state.TotalCount:N0}\r\n" +
                    $"成功：{state.GeneratedCount:N0}，失败：{state.ErrorCount:N0}\r\n" +
                    $"生成耗时：{FormatElapsed(state.Elapsed)}";
            });

            try
            {
                RoadImageTestDataService service = new RoadImageTestDataService();
                RoadImageTestDataResult result = await service.GenerateAsync(
                    sourcePath,
                    outputPath,
                    imageCount,
                    progress,
                    errors);

                _currentTestRoot = result.TestRootDirectory;
                _currentTestImageCount = result.GeneratedCount;
                _runButton.Enabled = result.GeneratedCount > 0;
                _deleteButton.Enabled = Directory.Exists(_currentTestRoot);
                SetProgressBar(100.0);

                _statusLabel.Text =
                    $"测试数据生成完成：{result.GeneratedCount:N0} 张，失败 {result.ErrorCount:N0} 张\r\n" +
                    $"生成耗时：{FormatElapsed(result.Elapsed)}（该时间不计入缩放测试）\r\n" +
                    $"测试目录：{_currentTestRoot}";

                if (result.ErrorCount > 0)
                {
                    string errorPath = Path.Combine(_currentTestRoot, "TestDataGenerate_error_log.txt");
                    File.WriteAllLines(errorPath, errors);
                }
            }
            catch (Exception ex)
            {
                XtraMessageBox.Show(this, "生成测试数据失败：" + ex.Message, "错误",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                SetBusy(false);
            }
        }

        /// <summary>
        /// “开始性能测试”按钮事件。
        /// </summary>
        /// <remarks>
        /// 这里直接调用生产功能使用的 RoadImageResizeService，
        /// 因此测量的是完全相同的图片处理核心，而不是另写一套“测试算法”。
        /// </remarks>
        private async void RunButton_Click(object sender, EventArgs e)
        {
            if (_isBusy)
                return;

            if (string.IsNullOrWhiteSpace(_currentTestRoot) || !Directory.Exists(_currentTestRoot))
            {
                XtraMessageBox.Show(this, "请先生成测试数据。", "提示",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            int targetWidth = (int)_targetWidthNumeric.Value;
            int targetHeight = (int)_targetHeightNumeric.Value;

            if (JpegHeaderReader.TryGetDimensions(_sourceTextBox.Text, out int sourceWidth, out int sourceHeight) &&
                sourceWidth == targetWidth && sourceHeight == targetHeight)
            {
                DialogResult skipConfirm = XtraMessageBox.Show(
                    this,
                    "当前目标尺寸与样图尺寸完全相同。\n\n" +
                    "继续测试时，大部分图片会走 JPEG 文件头“尺寸相同直接跳过”路径，" +
                    "测到的不是实际缩放速度。\n\n仍然继续吗？",
                    "目标尺寸相同",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Warning);

                if (skipConfirm != DialogResult.Yes)
                    return;
            }

            SetBusy(true);
            _progressBar.Value = 0;
            _statusLabel.Text = "正在运行真实图片缩放性能测试……";

            ConcurrentBag<string> errorLog = new ConcurrentBag<string>();
            var progress = new Progress<RoadImageResizeProgress>(state =>
            {
                SetProgressBar(state.Percentage);
                _statusLabel.Text =
                    $"处理中：{state.ProcessedCount:N0} / {state.TotalCount:N0}（{state.Percentage:F1}%）\r\n" +
                    $"实际调整：{state.ResizedCount:N0}，跳过：{state.SkippedCount:N0}，错误：{state.ErrorCount:N0}\r\n" +
                    $"平均速度：{state.ImagesPerSecond:N1} 张/秒，耗时：{FormatElapsed(state.Elapsed)}";
            });

            try
            {
                // 使用 EnumerateFiles 惰性枚举，不把几万/几十万路径一次性装入 List。
                IEnumerable<string> imagePaths = Directory.EnumerateFiles(
                    _currentTestRoot,
                    "*.jpg",
                    SearchOption.AllDirectories);

                RoadImageResizeService service = new RoadImageResizeService();
                RoadImageResizeResult result = await service.ProcessAsync(
                    imagePaths,
                    _currentTestImageCount,
                    targetWidth,
                    targetHeight,
                    progress,
                    errorLog);

                SetProgressBar(100.0);
                _statusLabel.Text =
                    $"性能测试完成：{result.ProcessedCount:N0} 张\r\n" +
                    $"实际调整：{result.ResizedCount:N0}，跳过：{result.SkippedCount:N0}，错误：{result.ErrorCount:N0}\r\n" +
                    $"总耗时：{FormatElapsed(result.Elapsed)}，平均速度：{result.ImagesPerSecond:N1} 张/秒";

                string summary =
                    $"测试完成。\n\n" +
                    $"图片数量：{result.ProcessedCount:N0} 张\n" +
                    $"目标尺寸：{targetWidth:N0} × {targetHeight:N0}\n" +
                    $"实际调整：{result.ResizedCount:N0} 张\n" +
                    $"跳过：{result.SkippedCount:N0} 张\n" +
                    $"错误：{result.ErrorCount:N0} 张\n" +
                    $"总耗时：{FormatElapsed(result.Elapsed)}\n" +
                    $"平均速度：{result.ImagesPerSecond:N1} 张/秒\n\n" +
                    "注意：若要再次测试同一个目标尺寸，请重新生成测试数据，" +
                    "否则已经调整过的图片会被快速跳过。";

                if (!errorLog.IsEmpty)
                {
                    string errorPath = Path.Combine(_currentTestRoot, "ResizePerformance_error_log.txt");
                    File.WriteAllLines(errorPath, errorLog);
                    summary += "\n\n错误日志：" + errorPath;
                }

                XtraMessageBox.Show(this, summary, "性能测试结果",
                    MessageBoxButtons.OK,
                    result.ErrorCount == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            }
            catch (Exception ex)
            {
                XtraMessageBox.Show(this, "性能测试失败：" + ex.Message, "错误",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                SetBusy(false);
            }
        }

        /// <summary>
        /// “删除测试数据”按钮事件。
        /// </summary>
        /// <remarks>
        /// 删除只针对当前窗口自己记录的测试集根目录，避免误删真实国检工程目录。
        /// </remarks>
        private async void DeleteButton_Click(object sender, EventArgs e)
        {
            if (_isBusy)
                return;

            if (string.IsNullOrWhiteSpace(_currentTestRoot) || !Directory.Exists(_currentTestRoot))
            {
                _currentTestRoot = null;
                _currentTestImageCount = 0;
                _runButton.Enabled = false;
                _deleteButton.Enabled = false;
                return;
            }

            if (XtraMessageBox.Show(
                this,
                "确定删除本次生成的全部测试图片吗？\n\n" + _currentTestRoot,
                "删除测试数据",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question) != DialogResult.Yes)
            {
                return;
            }

            SetBusy(true);
            _statusLabel.Text = "正在删除测试数据，大量文件时可能需要一些时间……";

            try
            {
                RoadImageTestDataService service = new RoadImageTestDataService();
                await service.DeleteTestSetAsync(_currentTestRoot);

                _currentTestRoot = null;
                _currentTestImageCount = 0;
                _progressBar.Value = 0;
                _statusLabel.Text = "测试数据已删除，可以重新生成新的测试集。";
                _runButton.Enabled = false;
                _deleteButton.Enabled = false;
            }
            catch (Exception ex)
            {
                XtraMessageBox.Show(this, "删除测试数据失败：" + ex.Message, "错误",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                SetBusy(false);
            }
        }

        /// <summary>
        /// 窗口关闭前检查是否仍有后台操作，避免处理中途直接关闭窗口。
        /// </summary>
        private void RoadImagePerformanceTestForm_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (_isBusy)
            {
                XtraMessageBox.Show(this, "当前测试任务仍在运行，请等待完成后再关闭窗口。", "提示",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                e.Cancel = true;
            }
        }

        /// <summary>
        /// 切换窗口忙碌状态，统一启用/禁用会影响当前文件操作的控件。
        /// </summary>
        private void SetBusy(bool busy)
        {
            _isBusy = busy;
            _browseSourceButton.Enabled = !busy;
            _browseOutputButton.Enabled = !busy;
            _generateButton.Enabled = !busy;
            _imageCountNumeric.Enabled = !busy;
            _targetWidthNumeric.Enabled = !busy;
            _targetHeightNumeric.Enabled = !busy;
            _outputTextBox.Enabled = !busy;

            _runButton.Enabled = !busy && !string.IsNullOrWhiteSpace(_currentTestRoot) && _currentTestImageCount > 0;
            _deleteButton.Enabled = !busy && !string.IsNullOrWhiteSpace(_currentTestRoot) && Directory.Exists(_currentTestRoot);
            _closeButton.Enabled = !busy;
        }

        /// <summary>
        /// 把 0~100 的百分比安全映射到 ProgressBar 的 0~1000 范围。
        /// </summary>
        private void SetProgressBar(double percentage)
        {
            int value = (int)Math.Round(Math.Max(0.0, Math.Min(100.0, percentage)) * 10.0);
            _progressBar.Value = Math.Max(_progressBar.Minimum, Math.Min(_progressBar.Maximum, value));
        }

        /// <summary>
        /// 尝试读取指定目录所在磁盘的当前可用空间。
        /// </summary>
        /// <param name="path">用户准备保存测试数据的目录，可以尚未创建。</param>
        /// <returns>成功时返回可用字节数；无法判断时返回 0。</returns>
        private static long TryGetAvailableFreeSpace(string path)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(path))
                    return 0;

                string fullPath = Path.GetFullPath(path);
                string root = Path.GetPathRoot(fullPath);
                if (string.IsNullOrWhiteSpace(root))
                    return 0;

                DriveInfo drive = new DriveInfo(root);
                return drive.IsReady ? drive.AvailableFreeSpace : 0;
            }
            catch
            {
                // 网络路径、特殊挂载盘或权限受限目录可能无法通过 DriveInfo 获取空间。
                // 获取失败不阻止测试，只是不显示剩余空间。
                return 0;
            }
        }

        /// <summary>
        /// 将字节数格式化成人更容易阅读的 B/KB/MB/GB/TB。
        /// </summary>
        private static string FormatBytes(long bytes)
        {
            if (bytes < 1024)
                return bytes + " B";

            double value = bytes;
            string[] units = { "B", "KB", "MB", "GB", "TB", "PB" };
            int unitIndex = 0;
            while (value >= 1024.0 && unitIndex < units.Length - 1)
            {
                value /= 1024.0;
                unitIndex++;
            }

            return value.ToString("N2") + " " + units[unitIndex];
        }

        /// <summary>
        /// 将耗时格式化为 HH:mm:ss；超过一天时额外显示天数。
        /// </summary>
        private static string FormatElapsed(TimeSpan elapsed)
        {
            if (elapsed.TotalHours >= 24)
            {
                return string.Format(
                    "{0}天 {1:00}:{2:00}:{3:00}",
                    (int)elapsed.TotalDays,
                    elapsed.Hours,
                    elapsed.Minutes,
                    elapsed.Seconds);
            }

            return string.Format(
                "{0:00}:{1:00}:{2:00}",
                (int)elapsed.TotalHours,
                elapsed.Minutes,
                elapsed.Seconds);
        }
    }
}
