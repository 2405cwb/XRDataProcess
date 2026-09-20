using SixLabors.ImageSharp.Formats.Jpeg;
using SixLabors.ImageSharp.Processing;
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace HNRoadFormatConverter.Services.ImageProcessing
{
    /// <summary>
    /// 百万级道路图片尺寸调整服务。
    /// </summary>
    /// <remarks>
    /// <para>
    /// 这个类只负责“批量修改图片像素尺寸”这一项业务，不直接操作任何 WinForms/DevExpress 控件。
    /// Form 层只需要把图片路径、目标宽高、进度回调和错误集合传进来即可。
    /// </para>
    /// <para>
    /// 设计重点：
    /// 1. 使用固定数量的 Worker 循环处理图片，避免“一张图片创建一个 Task”导致百万级 Task 对象堆积；
    /// 2. 使用有界 BlockingCollection 作为生产者/消费者队列，限制在途任务数量，防止内存无上限增长；
    /// 3. JPEG 优先只扫描文件头获取宽高，如果尺寸已经符合要求则直接跳过完整解码/编码；
    /// 4. Windows 环境优先使用 WIC 完成解码、缩放和 JPEG 编码，减少 GDI+ 高质量插值带来的额外开销；
    /// 5. WIC 处理失败时自动回退到 ImageSharp，保证异常 JPEG/特殊图片仍尽量可以处理；
    /// 6. 默认 JPEG 质量为 85，在普通道路图片场景下兼顾肉眼观感、文件大小和处理速度；
    /// 7. 进度按时间节流，避免处理百万张图片时向 UI 线程发送百万次刷新消息；
    /// 8. 始终先写临时文件，只有编码成功后才替换原文件，降低处理中途异常导致原图损坏的风险。
    /// </para>
    /// </remarks>
    internal sealed class RoadImageResizeService
    {
        /// <summary>
        /// 默认 JPEG 输出质量。
        /// 85 对道路照片通常已经能保持较好的肉眼观感，同时比 90/95 更利于编码速度和文件体积。
        /// </summary>
        private const int DefaultJpegQuality = 85;

        /// <summary>
        /// 向 UI 报告进度的最小时间间隔（毫秒）。
        /// 处理速度很高时，不需要每处理一张图片就刷新一次界面。
        /// </summary>
        private const int ProgressIntervalMilliseconds = 200;

        /// <summary>
        /// 生成临时文件名时使用的全局递增序号。
        /// 配合当前线程 ID，避免多个 Worker 同时处理时产生相同的临时文件名。
        /// </summary>
        private static long _tempFileSequence;

        /// <summary>
        /// 实际启动的图片处理 Worker 数量。
        /// 每个 Worker 会不断从有界队列中取下一张图片处理，而不是一张图创建一个新 Task。
        /// </summary>
        private readonly int _workerCount;

        /// <summary>
        /// JPEG 输出质量，范围 1~100。
        /// </summary>
        private readonly int _jpegQuality;

        /// <summary>
        /// 创建道路图片尺寸调整服务。
        /// </summary>
        /// <param name="workerCount">
        /// 可选的并行 Worker 数量。
        /// 为 null 时自动根据 CPU 逻辑核心数计算，并限制最大为 12，避免过度并发造成大图内存压力和磁盘随机 IO。
        /// </param>
        /// <param name="jpegQuality">
        /// JPEG 输出质量，合法范围为 1~100；传入超出范围的值时会自动钳制到合法范围。
        /// </param>
        public RoadImageResizeService(int? workerCount = null, int jpegQuality = DefaultJpegQuality)
        {
            int cpuCount = Math.Max(1, Environment.ProcessorCount);

            // JPEG 解码/缩放/编码属于 CPU + IO 混合任务。
            // 过多 Worker 会增加大图内存占用及磁盘随机 IO；12 是较稳妥的上限。
            _workerCount = Math.Max(1, workerCount ?? Math.Min(cpuCount, 12));
            _jpegQuality = Math.Max(1, Math.Min(100, jpegQuality));
        }

        /// <summary>
        /// 异步批量处理一组图片，将每张图片调整为指定的目标宽度和高度。
        /// </summary>
        /// <param name="imagePaths">
        /// 待处理图片路径序列。使用 IEnumerable 而不是强制 List，
        /// 是为了允许上层流式枚举百万级路径，减少一次性复制大量字符串带来的内存占用。
        /// </param>
        /// <param name="totalCount">
        /// 图片总数。用于计算百分比、完成条件以及最终统计；应与 imagePaths 实际枚举数量保持一致。
        /// </param>
        /// <param name="targetWidth">目标图片宽度，必须大于 0。</param>
        /// <param name="targetHeight">目标图片高度，必须大于 0。</param>
        /// <param name="progress">
        /// 可选进度回调。方法内部会按时间节流后报告处理数量、已调整数量、跳过数量、错误数量、耗时和速度。
        /// </param>
        /// <param name="errorLog">
        /// 可选线程安全错误集合。单张图片失败不会终止整个批次，而是把错误写入集合后继续处理下一张。
        /// </param>
        /// <returns>
        /// 整批任务完成后的统计结果，包括总处理数、实际调整数、跳过数、错误数、总耗时和平均速度。
        /// </returns>
        /// <remarks>
        /// 实现采用“1 个生产者 + N 个固定 Worker + 有界队列”的生产者/消费者模型。
        /// 即使处理 100 万张图片，也只存在固定数量的长期 Task，不会生成 100 万个 Task 对象。
        /// </remarks>
        public async Task<RoadImageResizeResult> ProcessAsync(
            IEnumerable<string> imagePaths,
            int totalCount,
            int targetWidth,
            int targetHeight,
            IProgress<RoadImageResizeProgress> progress,
            ConcurrentBag<string> errorLog)
        {
            if (imagePaths == null)
                throw new ArgumentNullException(nameof(imagePaths));
            if (targetWidth <= 0)
                throw new ArgumentOutOfRangeException(nameof(targetWidth));
            if (targetHeight <= 0)
                throw new ArgumentOutOfRangeException(nameof(targetHeight));

            if (totalCount <= 0)
            {
                return new RoadImageResizeResult(0, 0, 0, 0, TimeSpan.Zero);
            }

            // 以下计数会被多个 Worker 同时修改，因此写入统一使用 Interlocked，
            // 读取时使用 Volatile.Read，避免普通 ++ 在并发场景下丢计数。
            int processedCount = 0;
            int resizedCount = 0;
            int skippedCount = 0;
            int errorCount = 0;

            // 记录上一次向 UI 报告进度的时间点。
            // 初值设为负的间隔值，使第一批图片很快就可以触发第一次进度刷新。
            long lastProgressMilliseconds = -ProgressIntervalMilliseconds;

            // Stopwatch 贯穿整个批次，用于计算总耗时和张/秒。
            Stopwatch stopwatch = Stopwatch.StartNew();

            // 队列只保留少量待处理路径，不会因为百万张图片再额外堆积百万个 Task。
            int queueCapacity = Math.Max(32, _workerCount * 8);
            using (BlockingCollection<string> queue = new BlockingCollection<string>(queueCapacity))
            {
                // 生产者只负责枚举路径并放入队列。
                // 当队列已满时 queue.Add 会阻塞生产者，从而形成“背压”，
                // 防止路径生产速度远高于图片处理速度时无限占用内存。
                Task producer = Task.Run(() =>
                {
                    try
                    {
                        foreach (string path in imagePaths)
                        {
                            queue.Add(path);
                        }
                    }
                    finally
                    {
                        queue.CompleteAdding();
                    }
                });

                // 固定创建 N 个 Worker。
                // Worker 启动后持续从队列中消费，直到生产者调用 CompleteAdding 且队列被取空。
                Task[] workers = new Task[_workerCount];
                for (int workerIndex = 0; workerIndex < workers.Length; workerIndex++)
                {
                    workers[workerIndex] = Task.Run(() =>
                    {
                        foreach (string imagePath in queue.GetConsumingEnumerable())
                        {
                            try
                            {
                                // 单张图片处理完全封装在 ProcessSingleImage 中：
                                // 先快速判断尺寸，再尝试 WIC，失败时回退 ImageSharp，
                                // 成功后才覆盖原文件。
                                ImageProcessState state = ProcessSingleImage(imagePath, targetWidth, targetHeight);
                                if (state == ImageProcessState.Resized)
                                {
                                    Interlocked.Increment(ref resizedCount);
                                }
                                else if (state == ImageProcessState.Skipped)
                                {
                                    Interlocked.Increment(ref skippedCount);
                                }
                            }
                            catch (Exception ex)
                            {
                                // 单张图片失败只计入错误，不让异常冒泡终止其它 Worker。
                                // 这样百万级批处理遇到少量损坏文件时仍能把其它正常图片全部处理完。
                                Interlocked.Increment(ref errorCount);
                                if (errorLog != null)
                                {
                                    errorLog.Add("处理失败: " + imagePath + " | 错误: " + ex.Message);
                                }
                            }
                            finally
                            {
                                // 无论该图片是“调整成功 / 尺寸相同跳过 / 处理失败”，
                                // 都算作已经处理完成一张，因此 processedCount 必须在 finally 中递增。
                                int current = Interlocked.Increment(ref processedCount);
                                TryReportProgress(
                                    current,
                                    totalCount,
                                    Volatile.Read(ref resizedCount),
                                    Volatile.Read(ref skippedCount),
                                    Volatile.Read(ref errorCount),
                                    stopwatch,
                                    progress,
                                    ref lastProgressMilliseconds);
                            }
                        }
                    });
                }

                // 同时等待生产者和所有 Worker。
                // 如果生产者枚举路径时抛异常，Task.WhenAll 也会把该异常传递给调用方。
                Task[] allTasks = new Task[workers.Length + 1];
                allTasks[0] = producer;
                Array.Copy(workers, 0, allTasks, 1, workers.Length);
                await Task.WhenAll(allTasks).ConfigureAwait(false);
            }

            stopwatch.Stop();

            // 正常完成后再强制发送一次最终进度，
            // 确保 UI 即使因为 200ms 节流没有收到最后一张的通知，也一定能显示最终值。
            RoadImageResizeProgress finalProgress = new RoadImageResizeProgress(
                processedCount,
                totalCount,
                resizedCount,
                skippedCount,
                errorCount,
                stopwatch.Elapsed);

            progress?.Report(finalProgress);

            return new RoadImageResizeResult(
                processedCount,
                resizedCount,
                skippedCount,
                errorCount,
                stopwatch.Elapsed);
        }

        /// <summary>
        /// 处理单张图片，并在成功时安全覆盖原文件。
        /// </summary>
        /// <param name="imagePath">原始图片完整路径。</param>
        /// <param name="targetWidth">目标宽度。</param>
        /// <param name="targetHeight">目标高度。</param>
        /// <returns>
        /// <see cref="ImageProcessState.Resized"/> 表示图片已经重新编码并替换原图；
        /// <see cref="ImageProcessState.Skipped"/> 表示原图尺寸已经符合目标尺寸，无需处理。
        /// </returns>
        /// <remarks>
        /// 处理顺序：
        /// 1. 校验路径；
        /// 2. 对 JPEG 只读文件头快速判断尺寸；
        /// 3. 创建唯一临时文件；
        /// 4. 优先使用 WIC 调整尺寸；
        /// 5. WIC 失败时删除可能残留的临时文件并回退 ImageSharp；
        /// 6. 编码完整成功后再删除原图并把临时文件移动为原文件名；
        /// 7. finally 中清理异常流程留下的临时文件。
        /// </remarks>
        private ImageProcessState ProcessSingleImage(string imagePath, int targetWidth, int targetHeight)
        {
            if (string.IsNullOrWhiteSpace(imagePath))
                throw new InvalidDataException("图片路径为空。");
            if (!File.Exists(imagePath))
                throw new FileNotFoundException("文件不存在。", imagePath);

            // 对 JPEG 先只读取文件头。尺寸已经符合时，不进行完整 JPEG 解码。
            if (JpegHeaderReader.TryGetDimensions(imagePath, out int jpegWidth, out int jpegHeight) &&
                jpegWidth == targetWidth && jpegHeight == targetHeight)
            {
                return ImageProcessState.Skipped;
            }

            string tempFilePath = CreateTempFilePath(imagePath);
            try
            {
                try
                {
                    // 主路径：使用 Windows Imaging Component。
                    // 对本项目 Windows/.NET Framework 桌面程序而言无需额外部署第三方原生运行环境。
                    ImageProcessState state = ResizeWithWic(
                        imagePath,
                        tempFilePath,
                        targetWidth,
                        targetHeight,
                        _jpegQuality);

                    if (state == ImageProcessState.Skipped)
                    {
                        return state;
                    }
                }
                catch
                {
                    // 某些异常 JPEG、特殊编码或 WIC 不支持的图片可能处理失败。
                    // 这里故意不直接终止，而是清理 WIC 可能留下的临时文件后回退 ImageSharp。
                    // 如果 ImageSharp 也失败，其异常会继续向上抛，由 Worker 记录到 errorLog。
                    SafeDelete(tempFilePath);
                    ImageProcessState state = ResizeWithImageSharp(
                        imagePath,
                        tempFilePath,
                        targetWidth,
                        targetHeight,
                        _jpegQuality);

                    if (state == ImageProcessState.Skipped)
                    {
                        return state;
                    }
                }

                // 到这里表示临时 JPEG 已经完整生成并且所有读写流均已释放，
                // 此时才替换原图，尽量避免“处理到一半把原图删掉”的数据损坏风险。
                ReplaceOriginalFile(tempFilePath, imagePath);
                tempFilePath = null;
                return ImageProcessState.Resized;
            }
            finally
            {
                if (!string.IsNullOrEmpty(tempFilePath))
                {
                    SafeDelete(tempFilePath);
                }
            }
        }

        /// <summary>
        /// 使用 Windows Imaging Component（WIC）完成图片解码、拉伸缩放和 JPEG 编码。
        /// </summary>
        /// <param name="sourcePath">原始图片路径。</param>
        /// <param name="tempPath">输出临时 JPEG 路径。</param>
        /// <param name="targetWidth">目标宽度。</param>
        /// <param name="targetHeight">目标高度。</param>
        /// <param name="quality">JPEG 输出质量，1~100。</param>
        /// <returns>实际完成缩放时返回 Resized；尺寸已经相同时返回 Skipped。</returns>
        /// <remarks>
        /// BitmapCacheOption.OnLoad 会在创建 decoder/frame 时把所需像素加载到内存，
        /// 因此离开 using 后输入文件句柄即可释放，不会一直锁住原文件。
        /// PreservePixelFormat 尽量保留灰度/彩色像素格式，IgnoreColorProfile 则避免额外颜色管理开销。
        /// </remarks>
        private static ImageProcessState ResizeWithWic(
            string sourcePath,
            string tempPath,
            int targetWidth,
            int targetHeight,
            int quality)
        {
            BitmapSource source;

            // 1 MB 顺序读缓冲适合连续读取普通道路 JPEG。
            // SequentialScan 向操作系统表明这是顺序访问模式，有利于文件缓存策略。
            using (FileStream inputStream = new FileStream(
                sourcePath,
                FileMode.Open,
                FileAccess.Read,
                FileShare.Read,
                1024 * 1024,
                FileOptions.SequentialScan))
            {
                BitmapDecoder decoder = BitmapDecoder.Create(
                    inputStream,
                    BitmapCreateOptions.PreservePixelFormat | BitmapCreateOptions.IgnoreColorProfile,
                    BitmapCacheOption.OnLoad);

                if (decoder.Frames == null || decoder.Frames.Count == 0)
                    throw new InvalidDataException("无法读取图片帧。");

                // 本软件只处理第一帧。普通 JPEG 只有一帧。
                source = decoder.Frames[0];

                // Freeze 后 BitmapSource 成为不可变对象，可以安全跨线程使用，
                // 同时减少 WPF Freezable 的线程关联和变更通知开销。
                if (source.CanFreeze)
                    source.Freeze();
            }

            if (source.PixelWidth == targetWidth && source.PixelHeight == targetHeight)
                return ImageProcessState.Skipped;

            // X/Y 分别计算缩放比例。
            // 这里刻意允许比例不同，因为原软件业务语义就是“严格拉伸到用户输入的宽高”，
            // 而不是保持原始宽高比。
            double scaleX = (double)targetWidth / source.PixelWidth;
            double scaleY = (double)targetHeight / source.PixelHeight;

            TransformedBitmap resized = new TransformedBitmap(
                source,
                new System.Windows.Media.ScaleTransform(scaleX, scaleY));

            if (resized.CanFreeze)
                resized.Freeze();

            JpegBitmapEncoder encoder = new JpegBitmapEncoder
            {
                QualityLevel = quality
            };
            encoder.Frames.Add(BitmapFrame.Create(resized));

            using (FileStream outputStream = new FileStream(
                tempPath,
                FileMode.Create,
                FileAccess.Write,
                FileShare.None,
                1024 * 1024,
                FileOptions.SequentialScan))
            {
                encoder.Save(outputStream);
                outputStream.Flush();
            }

            return ImageProcessState.Resized;
        }

        /// <summary>
        /// 使用 ImageSharp 作为 WIC 失败时的兼容兜底路径。
        /// </summary>
        /// <param name="sourcePath">原始图片路径。</param>
        /// <param name="tempPath">输出临时 JPEG 路径。</param>
        /// <param name="targetWidth">目标宽度。</param>
        /// <param name="targetHeight">目标高度。</param>
        /// <param name="quality">JPEG 输出质量。</param>
        /// <returns>实际缩放返回 Resized；尺寸相同返回 Skipped。</returns>
        /// <remarks>
        /// 当前项目引用 ImageSharp 2.1.13，该版本没有 KnownResamplers.Bilinear。
        /// 使用 KnownResamplers.Triangle 作为线性/三角核重采样器，
        /// 对道路照片的放大和缩小速度较快，且符合“肉眼基本看不出明显差异”的目标。
        /// </remarks>
        private static ImageProcessState ResizeWithImageSharp(
            string sourcePath,
            string tempPath,
            int targetWidth,
            int targetHeight,
            int quality)
        {
            using (SixLabors.ImageSharp.Image image = SixLabors.ImageSharp.Image.Load(sourcePath))
            {
                if (image.Width == targetWidth && image.Height == targetHeight)
                    return ImageProcessState.Skipped;

                image.Mutate(context => context.Resize(new ResizeOptions
                {
                    Size = new SixLabors.ImageSharp.Size(targetWidth, targetHeight),
                    Mode = ResizeMode.Stretch,
                    // ImageSharp 2.1.13 没有 KnownResamplers.Bilinear。
                    // TriangleResampler 是线性（三角核）重采样，效果接近常说的 Bilinear，
                    // 对道路照片的放大/缩小速度快，且肉眼观感足够。
                    Sampler = KnownResamplers.Triangle
                }));

                using (FileStream outputStream = new FileStream(
                    tempPath,
                    FileMode.Create,
                    FileAccess.Write,
                    FileShare.None,
                    1024 * 1024,
                    FileOptions.SequentialScan))
                {
                    image.Save(outputStream, new JpegEncoder { Quality = quality });
                    outputStream.Flush();
                }
            }

            return ImageProcessState.Resized;
        }

        /// <summary>
        /// 为指定原图生成一个当前进程内唯一的临时输出路径。
        /// </summary>
        /// <param name="imagePath">原始图片路径。</param>
        /// <returns>
        /// 与原图位于同一目录、文件名后带线程 ID 和递增序号的临时文件路径。
        /// </returns>
        /// <remarks>
        /// 临时文件放在原图同目录，可以避免跨磁盘 Move 退化成“复制 + 删除”。
        /// 线程 ID + Interlocked 序号避免多个 Worker 同时产生相同名称。
        /// </remarks>
        private static string CreateTempFilePath(string imagePath)
        {
            long sequence = Interlocked.Increment(ref _tempFileSequence);
            int threadId = Thread.CurrentThread.ManagedThreadId;
            return imagePath + ".resize." + threadId + "." + sequence + ".tmp";
        }

        /// <summary>
        /// 用已经完整生成的临时图片替换原图片。
        /// </summary>
        /// <param name="tempFilePath">已完成编码的临时文件。</param>
        /// <param name="imagePath">需要被替换的原图片路径。</param>
        /// <remarks>
        /// 调用此方法前必须确保所有读取原图的 Stream/Image 对象都已经释放，
        /// 否则 Windows 下可能因为文件仍被占用而删除失败。
        /// 本方法延续原软件“原地覆盖图片”的功能行为。
        /// </remarks>
        private static void ReplaceOriginalFile(string tempFilePath, string imagePath)
        {
            // 此处沿用原软件“处理成功后覆盖原图”的业务语义。
            // 所有图片流均已释放后才进行删除/移动。
            File.Delete(imagePath);
            File.Move(tempFilePath, imagePath);
        }

        /// <summary>
        /// 尝试删除处理过程中产生的临时文件，并吞掉清理阶段异常。
        /// </summary>
        /// <param name="path">需要删除的临时文件路径。</param>
        /// <remarks>
        /// 该方法只用于“善后清理”。如果删除临时文件失败，不应该掩盖真正的图片处理异常，
        /// 因此这里不把异常继续抛出。
        /// </remarks>
        private static void SafeDelete(string path)
        {
            try
            {
                if (!string.IsNullOrEmpty(path) && File.Exists(path))
                    File.Delete(path);
            }
            catch
            {
                // 临时文件清理失败不覆盖真正的处理异常。
            }
        }

        /// <summary>
        /// 按时间节流向上层报告当前批处理进度。
        /// </summary>
        /// <param name="processed">已经完成处理流程的图片数量，包括成功、跳过和失败。</param>
        /// <param name="total">总图片数量。</param>
        /// <param name="resized">实际重新调整并覆盖的图片数量。</param>
        /// <param name="skipped">因为尺寸已经相同而跳过的图片数量。</param>
        /// <param name="errors">处理失败的图片数量。</param>
        /// <param name="stopwatch">整批任务共用的计时器。</param>
        /// <param name="progress">上层 IProgress 回调；为空时不报告。</param>
        /// <param name="lastProgressMilliseconds">
        /// 上一次成功报告时的毫秒时间戳。多个 Worker 通过 Interlocked 竞争更新，
        /// 保证同一时间窗口只有一个 Worker 真正向 UI 发送进度。
        /// </param>
        /// <remarks>
        /// 如果每张图片都 progress.Report，一百万张图片就会产生一百万次 UI 消息。
        /// 这里默认每 200ms 最多报告一次，但最后一张会强制报告，确保最终状态准确。
        /// </remarks>
        private static void TryReportProgress(
            int processed,
            int total,
            int resized,
            int skipped,
            int errors,
            Stopwatch stopwatch,
            IProgress<RoadImageResizeProgress> progress,
            ref long lastProgressMilliseconds)
        {
            if (progress == null)
                return;

            long elapsedMilliseconds = stopwatch.ElapsedMilliseconds;
            long previous = Interlocked.Read(ref lastProgressMilliseconds);

            bool force = processed >= total;
            if (!force && elapsedMilliseconds - previous < ProgressIntervalMilliseconds)
                return;

            if (Interlocked.CompareExchange(ref lastProgressMilliseconds, elapsedMilliseconds, previous) != previous)
                return;

            progress.Report(new RoadImageResizeProgress(
                processed,
                total,
                resized,
                skipped,
                errors,
                stopwatch.Elapsed));
        }

        /// <summary>
        /// 单张图片处理结果。
        /// </summary>
        private enum ImageProcessState
        {
            /// <summary>图片已经重新缩放、编码并成功替换原文件。</summary>
            Resized,

            /// <summary>图片原始尺寸已经等于目标尺寸，因此未重新编码。</summary>
            Skipped
        }
    }

    /// <summary>
    /// 图片处理过程中的进度快照。
    /// 该对象是不可变的，创建后只读，便于跨线程通过 IProgress 传递到 UI。
    /// </summary>
    internal sealed class RoadImageResizeProgress
    {
        /// <summary>
        /// 创建一次进度快照。
        /// </summary>
        /// <param name="processedCount">已完成处理流程的图片数。</param>
        /// <param name="totalCount">计划处理的图片总数。</param>
        /// <param name="resizedCount">实际重新缩放并写回的图片数。</param>
        /// <param name="skippedCount">尺寸相同而跳过的图片数。</param>
        /// <param name="errorCount">处理失败的图片数。</param>
        /// <param name="elapsed">从批处理开始到当前时刻的累计耗时。</param>
        public RoadImageResizeProgress(
            int processedCount,
            int totalCount,
            int resizedCount,
            int skippedCount,
            int errorCount,
            TimeSpan elapsed)
        {
            ProcessedCount = processedCount;
            TotalCount = totalCount;
            ResizedCount = resizedCount;
            SkippedCount = skippedCount;
            ErrorCount = errorCount;
            Elapsed = elapsed;
        }

        /// <summary>已经完成处理流程的图片数量。</summary>
        public int ProcessedCount { get; }

        /// <summary>本批次计划处理的图片总数。</summary>
        public int TotalCount { get; }

        /// <summary>实际发生尺寸调整并重新写回的图片数量。</summary>
        public int ResizedCount { get; }

        /// <summary>原始尺寸已经符合目标尺寸、因此直接跳过的图片数量。</summary>
        public int SkippedCount { get; }

        /// <summary>处理失败的图片数量。</summary>
        public int ErrorCount { get; }

        /// <summary>从批处理开始到当前进度快照时的累计耗时。</summary>
        public TimeSpan Elapsed { get; }

        /// <summary>
        /// 从任务开始到当前为止的平均处理速度（张/秒）。
        /// 注意这是累计平均速度，不是最近 1 秒的瞬时速度。
        /// </summary>
        public double ImagesPerSecond =>
            Elapsed.TotalSeconds <= 0.001 ? 0.0 : ProcessedCount / Elapsed.TotalSeconds;

        /// <summary>
        /// 当前完成百分比，范围通常为 0~100。
        /// </summary>
        public double Percentage =>
            TotalCount <= 0 ? 0.0 : (double)ProcessedCount / TotalCount * 100.0;
    }

    /// <summary>
    /// 整批图片处理完成后的最终统计结果。
    /// </summary>
    internal sealed class RoadImageResizeResult
    {
        /// <summary>
        /// 创建最终批处理结果。
        /// </summary>
        /// <param name="processedCount">已经完成处理流程的图片数量。</param>
        /// <param name="resizedCount">实际重新缩放并写回的图片数量。</param>
        /// <param name="skippedCount">尺寸相同而跳过的图片数量。</param>
        /// <param name="errorCount">处理失败的图片数量。</param>
        /// <param name="elapsed">整批处理总耗时。</param>
        public RoadImageResizeResult(
            int processedCount,
            int resizedCount,
            int skippedCount,
            int errorCount,
            TimeSpan elapsed)
        {
            ProcessedCount = processedCount;
            ResizedCount = resizedCount;
            SkippedCount = skippedCount;
            ErrorCount = errorCount;
            Elapsed = elapsed;
        }

        /// <summary>已经完成处理流程的图片数量。</summary>
        public int ProcessedCount { get; }

        /// <summary>实际重新缩放并覆盖原图的图片数量。</summary>
        public int ResizedCount { get; }

        /// <summary>因为原尺寸已经符合目标尺寸而跳过的图片数量。</summary>
        public int SkippedCount { get; }

        /// <summary>处理失败的图片数量。</summary>
        public int ErrorCount { get; }

        /// <summary>整批图片处理总耗时。</summary>
        public TimeSpan Elapsed { get; }

        /// <summary>整批任务的平均处理速度（张/秒）。</summary>
        public double ImagesPerSecond =>
            Elapsed.TotalSeconds <= 0.001 ? 0.0 : ProcessedCount / Elapsed.TotalSeconds;
    }

    /// <summary>
    /// 只扫描 JPEG marker，读取 SOF 中的宽高，不解码像素数据。
    /// </summary>
    internal static class JpegHeaderReader
    {
        /// <summary>
        /// 尝试只通过扫描 JPEG marker 获取图片宽度和高度，不解码整张像素数据。
        /// </summary>
        /// <param name="path">JPEG 文件路径。</param>
        /// <param name="width">成功时返回 JPEG 宽度；失败时为 0。</param>
        /// <param name="height">成功时返回 JPEG 高度；失败时为 0。</param>
        /// <returns>
        /// 成功识别 JPEG 且找到 SOF（Start Of Frame）段时返回 true；
        /// 文件不是 JPEG、文件损坏或没有找到有效 SOF 时返回 false。
        /// </returns>
        /// <remarks>
        /// 这个快速路径的目的不是完整验证 JPEG，而只是尽可能低成本地获得尺寸。
        /// 对已经符合目标尺寸的图片，可以因此避免完整 JPEG 解码和重新编码。
        /// </remarks>
        public static bool TryGetDimensions(string path, out int width, out int height)
        {
            width = 0;
            height = 0;

            try
            {
                using (FileStream stream = new FileStream(
                    path,
                    FileMode.Open,
                    FileAccess.Read,
                    FileShare.ReadWrite,
                    4096,
                    FileOptions.SequentialScan))
                using (BinaryReader reader = new BinaryReader(stream))
                {
                    // JPEG 文件必须以 SOI(Start Of Image) 标记 FF D8 开始。
                    if (reader.ReadByte() != 0xFF || reader.ReadByte() != 0xD8)
                        return false;

                    while (stream.Position < stream.Length)
                    {
                        int prefix;
                        do
                        {
                            prefix = reader.ReadByte();
                        }
                        while (prefix != 0xFF && stream.Position < stream.Length);

                        int marker;
                        do
                        {
                            marker = reader.ReadByte();
                        }
                        while (marker == 0xFF && stream.Position < stream.Length);

                        if (marker == 0xD9 || marker == 0xDA)
                            return false;

                        // 无长度字段的 marker。
                        if (marker == 0x01 || (marker >= 0xD0 && marker <= 0xD8))
                            continue;

                        // JPEG 段长度采用大端序，两字节长度值本身也包含这两个长度字节。
                        int segmentLength = ReadUInt16BigEndian(reader);
                        if (segmentLength < 2)
                            return false;

                        if (IsStartOfFrame(marker))
                        {
                            if (segmentLength < 7)
                                return false;

                            reader.ReadByte(); // sample precision
                            height = ReadUInt16BigEndian(reader);
                            width = ReadUInt16BigEndian(reader);
                            return width > 0 && height > 0;
                        }

                        long bytesToSkip = segmentLength - 2L;
                        if (stream.Position + bytesToSkip > stream.Length)
                            return false;

                        stream.Seek(bytesToSkip, SeekOrigin.Current);
                    }
                }
            }
            catch
            {
                return false;
            }

            return false;
        }

        /// <summary>
        /// 从 JPEG 数据流中读取一个 16 位无符号大端整数。
        /// </summary>
        /// <param name="reader">当前 JPEG 二进制读取器。</param>
        /// <returns>按“高字节在前、低字节在后”组合后的整数值。</returns>
        private static int ReadUInt16BigEndian(BinaryReader reader)
        {
            int high = reader.ReadByte();
            int low = reader.ReadByte();
            return (high << 8) | low;
        }

        /// <summary>
        /// 判断指定 JPEG marker 是否属于携带宽高信息的 SOF(Start Of Frame) 标记。
        /// </summary>
        /// <param name="marker">去掉 0xFF 前缀后的 JPEG marker 值。</param>
        /// <returns>属于支持的 SOF 标记时返回 true，否则返回 false。</returns>
        /// <remarks>
        /// JPEG 有多种 SOF 类型，例如基线 DCT、渐进 DCT 等。
        /// 这些 SOF 段都包含 sample precision、height、width，因此都可以用于快速读取尺寸。
        /// </remarks>
        private static bool IsStartOfFrame(int marker)
        {
            switch (marker)
            {
                case 0xC0:
                case 0xC1:
                case 0xC2:
                case 0xC3:
                case 0xC5:
                case 0xC6:
                case 0xC7:
                case 0xC9:
                case 0xCA:
                case 0xCB:
                case 0xCD:
                case 0xCE:
                case 0xCF:
                    return true;
                default:
                    return false;
            }
        }
    }
}
