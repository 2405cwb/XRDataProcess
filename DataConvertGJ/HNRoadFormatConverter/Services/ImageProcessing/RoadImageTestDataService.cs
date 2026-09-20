using System;
using System.Collections.Concurrent;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Threading.Tasks;

namespace HNRoadFormatConverter.Services.ImageProcessing
{
    /// <summary>
    /// 图片性能测试数据生成服务。
    /// </summary>
    /// <remarks>
    /// <para>
    /// 这个服务的用途是：当现场没有成千上万张真实道路图片时，
    /// 使用一张具有代表性的 JPEG 样图生成大量独立测试文件，
    /// 再交给 <see cref="RoadImageResizeService"/> 做真实的文件读取、解码、缩放、编码和覆盖测试。
    /// </para>
    /// <para>
    /// 这里使用真实文件复制，而不是只在内存中循环处理同一张图片，原因是本项目的实际性能
    /// 不仅受 CPU 解码/编码影响，也会受文件系统、SSD/HDD 读写速度影响。
    /// 因此生成独立文件更接近客户现场真实批处理场景。
    /// </para>
    /// </remarks>
    internal sealed class RoadImageTestDataService
    {
        /// <summary>
        /// 每个子目录最多放置的测试图片数量。
        /// </summary>
        /// <remarks>
        /// 将大量图片分目录保存可以降低单目录文件过多带来的枚举和文件系统元数据开销，
        /// 同时与项目原有“每 5000 张一组”的组织习惯保持一致。
        /// </remarks>
        private const int FilesPerDirectory = 5000;

        /// <summary>
        /// 生成测试集时向 UI 报告进度的最小时间间隔。
        /// </summary>
        private const int ProgressIntervalMilliseconds = 200;

        /// <summary>
        /// 生成测试图片时最多使用的并行复制线程数。
        /// </summary>
        /// <remarks>
        /// 生成测试集只是准备阶段，不是我们真正要测的图片算法。
        /// 复制并发过高可能把磁盘打满，所以这里刻意使用较保守的上限 4。
        /// </remarks>
        private readonly int _copyWorkerCount;

        /// <summary>
        /// 创建测试数据生成服务。
        /// </summary>
        /// <param name="copyWorkerCount">
        /// 可选复制并发数。为空时自动取 CPU 核心数和 4 的较小值。
        /// </param>
        public RoadImageTestDataService(int? copyWorkerCount = null)
        {
            int cpuCount = Math.Max(1, Environment.ProcessorCount);
            _copyWorkerCount = Math.Max(1, copyWorkerCount ?? Math.Min(cpuCount, 4));
        }

        /// <summary>
        /// 根据一张 JPEG 样图生成指定数量的测试图片。
        /// </summary>
        /// <param name="sourceImagePath">作为模板的 JPEG/JPG 图片完整路径。</param>
        /// <param name="outputBaseDirectory">
        /// 测试数据父目录。方法会在该目录下自动创建一个带时间戳的新目录，
        /// 不会直接把文件散落到用户选择的父目录中。
        /// </param>
        /// <param name="imageCount">需要生成的测试图片数量，允许 1~1,000,000。</param>
        /// <param name="progress">可选的生成进度回调。</param>
        /// <param name="errorLog">可选线程安全错误集合，用于记录单个文件复制失败原因。</param>
        /// <returns>
        /// 返回测试集根目录、成功生成数量、失败数量和生成耗时。
        /// </returns>
        /// <remarks>
        /// <para>
        /// 生成过程采用 Parallel.For 的分区并行方式，不会为每一张测试图片创建一个 Task，
        /// 因此即使生成几十万张文件，也不会产生几十万个 Task 对象。
        /// </para>
        /// <para>
        /// 生成阶段的耗时不会计入后续图片缩放性能测试；性能测试只统计
        /// <see cref="RoadImageResizeService.ProcessAsync"/> 自身的处理时间。
        /// </para>
        /// </remarks>
        public Task<RoadImageTestDataResult> GenerateAsync(
            string sourceImagePath,
            string outputBaseDirectory,
            int imageCount,
            IProgress<RoadImageTestDataProgress> progress,
            ConcurrentBag<string> errorLog)
        {
            return Task.Run(() =>
            {
                ValidateGenerateArguments(sourceImagePath, outputBaseDirectory, imageCount);

                Directory.CreateDirectory(outputBaseDirectory);

                string testRoot = Path.Combine(
                    outputBaseDirectory,
                    "RoadImagePerformanceTest_" + DateTime.Now.ToString("yyyyMMdd_HHmmss_fff"));
                Directory.CreateDirectory(testRoot);

                // 先创建好所有分片目录，避免多个并行复制线程同时竞争创建同一个目录。
                int folderCount = (imageCount + FilesPerDirectory - 1) / FilesPerDirectory;
                for (int folderIndex = 0; folderIndex < folderCount; folderIndex++)
                {
                    Directory.CreateDirectory(Path.Combine(testRoot, (folderIndex + 1).ToString("0000")));
                }

                int generatedCount = 0;
                int errorCount = 0;
                long lastProgressMilliseconds = -ProgressIntervalMilliseconds;
                Stopwatch stopwatch = Stopwatch.StartNew();

                ParallelOptions options = new ParallelOptions
                {
                    MaxDegreeOfParallelism = _copyWorkerCount
                };

                Parallel.For(0, imageCount, options, index =>
                {
                    try
                    {
                        int folderIndex = index / FilesPerDirectory;
                        string folderPath = Path.Combine(testRoot, (folderIndex + 1).ToString("0000"));
                        string destinationPath = Path.Combine(
                            folderPath,
                            "TestRoadImage_" + (index + 1).ToString("D8") + ".jpg");

                        // 使用物理文件复制，而不是创建硬链接。
                        // 硬链接虽然节省测试数据生成空间，但大量测试图片最初指向同一物理数据，
                        // 更容易被系统文件缓存命中，会把真实磁盘读取性能测得偏高。
                        File.Copy(sourceImagePath, destinationPath, false);
                        Interlocked.Increment(ref generatedCount);
                    }
                    catch (Exception ex)
                    {
                        Interlocked.Increment(ref errorCount);
                        errorLog?.Add("生成测试图片失败，序号 " + (index + 1) + " | 错误: " + ex.Message);
                    }
                    finally
                    {
                        int finished = Volatile.Read(ref generatedCount) + Volatile.Read(ref errorCount);
                        TryReportProgress(
                            finished,
                            imageCount,
                            Volatile.Read(ref generatedCount),
                            Volatile.Read(ref errorCount),
                            stopwatch,
                            progress,
                            ref lastProgressMilliseconds);
                    }
                });

                stopwatch.Stop();

                progress?.Report(new RoadImageTestDataProgress(
                    imageCount,
                    imageCount,
                    generatedCount,
                    errorCount,
                    stopwatch.Elapsed));

                return new RoadImageTestDataResult(
                    testRoot,
                    generatedCount,
                    errorCount,
                    stopwatch.Elapsed);
            });
        }

        /// <summary>
        /// 删除之前生成的整个测试数据目录。
        /// </summary>
        /// <param name="testRootDirectory">由 <see cref="GenerateAsync"/> 返回的测试集根目录。</param>
        /// <returns>表示异步删除操作的 Task。</returns>
        /// <remarks>
        /// 大量文件的递归删除也可能耗时，因此放到后台线程执行，避免卡住 WinForms UI。
        /// 该方法只应该传入本工具自己生成的测试目录，不能把任意业务工程目录传进来。
        /// </remarks>
        public Task DeleteTestSetAsync(string testRootDirectory)
        {
            return Task.Run(() =>
            {
                if (string.IsNullOrWhiteSpace(testRootDirectory))
                    return;

                if (Directory.Exists(testRootDirectory))
                {
                    Directory.Delete(testRootDirectory, true);
                }
            });
        }

        /// <summary>
        /// 根据样图文件大小估算生成指定数量测试图片所需的基础磁盘空间。
        /// </summary>
        /// <param name="sourceImagePath">样图路径。</param>
        /// <param name="imageCount">测试图片数量。</param>
        /// <returns>按“样图文件字节数 × 数量”估算的字节数。</returns>
        /// <remarks>
        /// 这是测试集生成前的基础估算，不包含文件系统元数据，也无法精确预测图片放大后重新编码的最终体积。
        /// </remarks>
        public static long EstimateRequiredBytes(string sourceImagePath, int imageCount)
        {
            if (string.IsNullOrWhiteSpace(sourceImagePath) || !File.Exists(sourceImagePath) || imageCount <= 0)
                return 0;

            long sourceBytes = new FileInfo(sourceImagePath).Length;
            try
            {
                checked
                {
                    return sourceBytes * imageCount;
                }
            }
            catch (OverflowException)
            {
                return long.MaxValue;
            }
        }

        /// <summary>
        /// 验证测试集生成参数。
        /// </summary>
        private static void ValidateGenerateArguments(string sourceImagePath, string outputBaseDirectory, int imageCount)
        {
            if (string.IsNullOrWhiteSpace(sourceImagePath))
                throw new ArgumentException("请选择测试样图。", nameof(sourceImagePath));
            if (!File.Exists(sourceImagePath))
                throw new FileNotFoundException("测试样图不存在。", sourceImagePath);

            string extension = Path.GetExtension(sourceImagePath);
            if (!string.Equals(extension, ".jpg", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(extension, ".jpeg", StringComparison.OrdinalIgnoreCase))
            {
                throw new ArgumentException("性能测试样图目前只支持 JPG/JPEG。", nameof(sourceImagePath));
            }

            if (string.IsNullOrWhiteSpace(outputBaseDirectory))
                throw new ArgumentException("请选择测试数据保存目录。", nameof(outputBaseDirectory));
            if (imageCount < 1 || imageCount > 1000000)
                throw new ArgumentOutOfRangeException(nameof(imageCount), "测试数量必须在 1 到 1,000,000 之间。");
        }

        /// <summary>
        /// 节流报告测试数据生成进度，防止复制速度较快时过度刷新 UI。
        /// </summary>
        private static void TryReportProgress(
            int finished,
            int total,
            int generated,
            int errors,
            Stopwatch stopwatch,
            IProgress<RoadImageTestDataProgress> progress,
            ref long lastProgressMilliseconds)
        {
            if (progress == null)
                return;

            long elapsedMilliseconds = stopwatch.ElapsedMilliseconds;
            long previous = Interlocked.Read(ref lastProgressMilliseconds);
            bool force = finished >= total;

            if (!force && elapsedMilliseconds - previous < ProgressIntervalMilliseconds)
                return;

            if (Interlocked.CompareExchange(ref lastProgressMilliseconds, elapsedMilliseconds, previous) != previous)
                return;

            progress.Report(new RoadImageTestDataProgress(
                finished,
                total,
                generated,
                errors,
                stopwatch.Elapsed));
        }
    }

    /// <summary>
    /// 测试图片生成过程中的实时进度快照。
    /// </summary>
    internal sealed class RoadImageTestDataProgress
    {
        /// <summary>创建一次测试数据生成进度快照。</summary>
        public RoadImageTestDataProgress(int finishedCount, int totalCount, int generatedCount, int errorCount, TimeSpan elapsed)
        {
            FinishedCount = finishedCount;
            TotalCount = totalCount;
            GeneratedCount = generatedCount;
            ErrorCount = errorCount;
            Elapsed = elapsed;
        }

        /// <summary>已经完成复制尝试的文件数量。</summary>
        public int FinishedCount { get; }

        /// <summary>计划生成的总文件数量。</summary>
        public int TotalCount { get; }

        /// <summary>成功生成的测试图片数量。</summary>
        public int GeneratedCount { get; }

        /// <summary>生成失败的文件数量。</summary>
        public int ErrorCount { get; }

        /// <summary>测试数据生成阶段累计耗时。</summary>
        public TimeSpan Elapsed { get; }

        /// <summary>当前生成阶段完成百分比。</summary>
        public double Percentage => TotalCount <= 0 ? 0.0 : (double)FinishedCount / TotalCount * 100.0;
    }

    /// <summary>
    /// 测试数据生成完成后的结果。
    /// </summary>
    internal sealed class RoadImageTestDataResult
    {
        /// <summary>创建测试数据生成结果。</summary>
        public RoadImageTestDataResult(string testRootDirectory, int generatedCount, int errorCount, TimeSpan elapsed)
        {
            TestRootDirectory = testRootDirectory;
            GeneratedCount = generatedCount;
            ErrorCount = errorCount;
            Elapsed = elapsed;
        }

        /// <summary>本次生成的独立测试集根目录。</summary>
        public string TestRootDirectory { get; }

        /// <summary>成功生成的图片数量。</summary>
        public int GeneratedCount { get; }

        /// <summary>生成失败数量。</summary>
        public int ErrorCount { get; }

        /// <summary>生成测试集耗时。该时间不会计入图片缩放性能测试。</summary>
        public TimeSpan Elapsed { get; }
    }
}
