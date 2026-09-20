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
    public partial class Form1
    {
        /// <summary>
        /// “路面图像像素修改”按钮的界面事件入口。
        /// </summary>
        /// <param name="sender">触发该事件的 DevExpress BarButtonItem。</param>
        /// <param name="e">DevExpress 菜单项点击事件参数。</param>
        /// <remarks>
        /// 该方法只负责 UI/流程编排，不负责真正的 JPEG 解码和缩放。
        ///
        /// 主要流程：
        /// 1. 调用 InputGjProjects() 读取/初始化用户选择的国检工程；
        /// 2. 初始化各工程的道路图片路径集合，并统计总图片数量；
        /// 3. 打开 ChangeRoadPictureSizeForm，让用户输入目标宽高；
        /// 4. 再次确认处理数量和目标尺寸，并提醒该操作会直接覆盖原图；
        /// 5. 创建进度回调和错误集合；
        /// 6. 把图片路径以 IEnumerable 形式流式交给 RoadImageResizeService；
        /// 7. 根据处理结果显示实际调整数、跳过数、错误数、耗时和平均速度；
        /// 8. 出现单张图片错误时记录日志，出现批处理级异常时显示严重错误；
        /// 9. finally 中恢复按钮可用状态，避免异常后按钮一直处于禁用状态。
        ///
        /// 注意：
        /// 这里刻意不再把所有图片路径 SelectMany(...).ToList() 成新的百万级 List，
        /// 而是只统计数量，真正处理时再流式枚举，减少额外内存占用。
        /// </remarks>
        private async void barButtonItem22_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            // 读取国检工程。InputGjProjects() 同时返回用户选择的根目录，
            // 后面如果有错误会把错误日志写到该目录下。
            string userSelectPath = InputGjProjects();
            if (GjProjects.Count <= 0)
            {
                MessageBox.Show(this, "请先导入国检结果数据！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // 初始化每个工程的道路图片列表。
            // 后续只针对 RoadPictures 处理，不影响其它工程数据文件。
            foreach (var item in GjProjects)
            {
                item.InitRoadPictureFileList();
            }

            // 不再 SelectMany(...).ToList() 复制出百万级路径列表。
            // GjProjects 中本身已经保存 RoadPictures，这里只做流式枚举。
            int totalImageCount = GjProjects.Sum(p => p.RoadPictures == null ? 0 : p.RoadPictures.Count);
            if (totalImageCount == 0)
            {
                MessageBox.Show(this, "在项目中未找到任何图片。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            // 读取第一张/当前工程图片尺寸作为对话框默认值。
            // 用户最终可以输入比原图更大的尺寸（放大），也可以输入更小的尺寸（缩小）。
            (int originalWidth, int originalHeight) = GjProjects.First().GetPcitureSize();
            using (var form = new ChangeRoadPictureSizeForm(originalWidth, originalHeight)
            {
                StartPosition = FormStartPosition.CenterParent
            })
            {
                if (form.ShowDialog(this) != DialogResult.OK)
                    return;

                // 读取用户最终确认的目标像素尺寸。
                // 服务层会严格输出该宽高，不强制保持原图宽高比，以保持旧软件行为一致。
                (int targetWidth, int targetHeight) = form.getUserSize();
                if (targetWidth <= 0 || targetHeight <= 0)
                {
                    MessageBox.Show(this, "目标宽度和高度必须大于 0。", "参数错误", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                DialogResult confirmResult = MessageBox.Show(
                    this,
                    $"即将开始处理图片，目标尺寸: {targetWidth}x{targetHeight}。\n" +
                    $"共需处理 {totalImageCount:N0} 张图片。\n\n" +
                    "请注意：此操作将直接修改原始图片，建议提前备份！\n\n是否继续？",
                    "操作确认",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question);

                if (confirmResult != DialogResult.Yes)
                    return;

                // 开始处理后禁用按钮，避免用户重复点击导致两个批处理同时覆盖同一批原图。
                barButtonItem22.Enabled = false;
                progressBar1.Minimum = 0;
                progressBar1.Maximum = Math.Max(1, totalImageCount);
                progressBar1.Value = 0;
                SetRoadImageProgressText(0.0, 0, totalImageCount, 0.0, TimeSpan.Zero);

                // 多个 Worker 会并发写错误信息，因此必须使用线程安全集合。
                ConcurrentBag<string> errorLog = new ConcurrentBag<string>();
                // Progress<T> 在 UI 线程中创建，因此 Report 后的回调会自动切回当前 UI 同步上下文。
                // 服务层无需直接 Invoke/BeginInvoke 控件，从而保持业务层与界面解耦。
                var progressReporter = new Progress<RoadImageResizeProgress>(state =>
                {
                    int safeValue = Math.Max(progressBar1.Minimum, Math.Min(progressBar1.Maximum, state.ProcessedCount));
                    progressBar1.Value = safeValue;
                    SetRoadImageProgressText(
                        state.Percentage,
                        state.ProcessedCount,
                        state.TotalCount,
                        state.ImagesPerSecond,
                        state.Elapsed);
                });

                try
                {
                    // 这里只创建一个惰性 IEnumerable，不创建第二份完整图片路径 List。
                    // 对百万级图片可以减少大量字符串引用和 List 容量占用。
                    IEnumerable<string> imagePaths = GjProjects
                        .Where(p => p.RoadPictures != null)
                        .SelectMany(p => p.RoadPictures);

                    // 使用默认配置创建服务：
                    // Worker 数量根据 CPU 自动决定（当前实现最大 12），JPEG 默认质量 85。
                    RoadImageResizeService service = new RoadImageResizeService();
                    RoadImageResizeResult result = await service.ProcessAsync(
                        imagePaths,
                        totalImageCount,
                        targetWidth,
                        targetHeight,
                        progressReporter,
                        errorLog);

                    progressBar1.Value = progressBar1.Maximum;
                    SetRoadImageProgressText(
                        100.0,
                        result.ProcessedCount,
                        totalImageCount,
                        result.ImagesPerSecond,
                        result.Elapsed);

                    // 最终汇总既用于成功提示，也用于“部分失败”的提示。
                    // ProcessedCount 包含成功、跳过和失败；ResizedCount 才是实际改写的图片数量。
                    string summary =
                        $"处理图片：{result.ProcessedCount:N0} / {totalImageCount:N0} 张\n" +
                        $"实际调整：{result.ResizedCount:N0} 张\n" +
                        $"尺寸相同跳过：{result.SkippedCount:N0} 张\n" +
                        $"错误：{result.ErrorCount:N0} 张\n" +
                        $"总耗时：{FormatRoadImageElapsed(result.Elapsed)}\n" +
                        $"平均速度：{result.ImagesPerSecond:N1} 张/秒";

                    if (errorLog.IsEmpty)
                    {
                        MessageBox.Show(this, "所有图片尺寸已成功调整！\n\n" + summary,
                            "处理完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        string logPath = Path.Combine(userSelectPath, "RoadImgHandel_error_log.txt");
                        try
                        {
                            File.WriteAllLines(logPath, errorLog);
                            MessageBox.Show(this,
                                "图片处理完成，但有部分图片处理失败。\n\n" + summary +
                                "\n\n详情请查看日志文件：\n" + logPath,
                                "部分成功", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show(this,
                                "图片处理完成，但写入错误日志失败: " + ex.Message + "\n\n" + summary,
                                "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this,
                        "处理过程中发生严重错误: " + ex.Message,
                        "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    barButtonItem22.Enabled = true;
                }
            }
        }


        /// <summary>
        /// Ribbon“图片性能测试”按钮入口。
        /// </summary>
        /// <param name="sender">触发事件的 DevExpress BarButtonItem。</param>
        /// <param name="e">DevExpress 菜单项点击事件参数。</param>
        /// <remarks>
        /// 该入口不要求用户先导入国检工程，目的是让开发/现场人员即使只有一张样图，
        /// 也能独立生成大量测试图片并测量当前电脑的真实处理速度。
        /// 测试工具使用单独目录，不会读取或修改当前工程的真实业务图片。
        /// </remarks>
        private void barButtonItem28_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            using (var testForm = new RoadImagePerformanceTestForm())
            {
                testForm.ShowDialog(this);
            }
        }

        /// <summary>
        /// 更新图片批处理的实时状态文字。
        /// </summary>
        /// <param name="percentage">当前完成百分比。</param>
        /// <param name="processedCount">已经完成处理流程的图片数量。</param>
        /// <param name="totalCount">计划处理的图片总数量。</param>
        /// <param name="imagesPerSecond">从任务开始到当前为止的平均速度，单位：张/秒。</param>
        /// <param name="elapsed">从任务开始到当前为止的累计耗时。</param>
        /// <remarks>
        /// 该方法只负责格式化并赋值给 label2。
        /// 真正的进度节流发生在 RoadImageResizeService.TryReportProgress 中，
        /// 因此这里不会在百万级任务中被每张图片调用一次。
        /// </remarks>
        private void SetRoadImageProgressText(
            double percentage,
            int processedCount,
            int totalCount,
            double imagesPerSecond,
            TimeSpan elapsed)
        {
            label2.Text =
                $"{percentage:F1}%\r\n" +
                $"已处理：{processedCount:N0} / {totalCount:N0}\r\n" +
                $"速度：{imagesPerSecond:N1} 张/秒\r\n" +
                $"耗时：{FormatRoadImageElapsed(elapsed)}";
        }

        /// <summary>
        /// 把 TimeSpan 格式化为适合界面显示的耗时字符串。
        /// </summary>
        /// <param name="elapsed">需要显示的耗时。</param>
        /// <returns>
        /// 小于 24 小时时返回“HH:mm:ss”；
        /// 大于等于 24 小时时返回“X天 HH:mm:ss”。
        /// </returns>
        /// <remarks>
        /// 图片数量可能达到百万级，任务可能运行数小时甚至跨天，
        /// 因此不能只显示 TimeSpan.Hours，否则超过 24 小时后小时数会重新从 0 开始。
        /// </remarks>
        private static string FormatRoadImageElapsed(TimeSpan elapsed)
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
