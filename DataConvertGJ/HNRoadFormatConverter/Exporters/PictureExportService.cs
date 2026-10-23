using HNRoadFormatConverter.Entitys;
using HNRoadFormatConverter.MyEntitys;
using HNRoadFormatConverter.Services.ImageProcessing;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace HNRoadFormatConverter.Exporters
{
    /// <summary>
    /// 各规范共用的图片复制与分包逻辑。
    /// 这里只放“如何复制图片、如何按批次建目录”的通用行为；
    /// 具体规范的命名规则仍由调用方在 PicAndMile.ResultPicName 中提前准备好。
    /// </summary>
    public static class PictureExportService
    {
        public const int DefaultBatchSize = 5000;

        /// <summary>按中间成果判断是否输出路面图；原工程有图片不代表本次选择了图片成果。</summary>
        public static bool HasRoadImageOutput(ProjectInfo project, CityModelItem standard)
        {
            // 2026 格式直接根据原工程生成图片，不依赖中间图片模板。
            return standard == CityModelItem.农养国省道路况检测数据提交格式_2026年
                || (project.ConvertPath != null
                    && Directory.Exists(Path.Combine(project.ConvertPath.FullName, "Images")));
        }

        private static string GetFrontImageRootName(CityModelItem standard)
        {
            switch (standard)
            {
                case CityModelItem.河南省单位一农村路定制:
                    return "景观图像";
                case CityModelItem.湖南省单位一定制:
                case CityModelItem.农养国省道路况检测数据提交格式_2026年:
                    return "前方图像";
                default:
                    return "ViewImages";
            }
        }

        /// <summary>未选中的图片成果没有模板目录，直接跳过；已有模板结构异常时仍报出具体路径。</summary>
        public static DirectoryInfo FindImageDirectory(
            DirectoryInfo outputRoot, ProjectInfo project, CityModelItem standard, bool road)
        {
            string rootName = road ? "Images" : GetFrontImageRootName(standard);
            // 输出目录可能保留上一次的图片，选择状态必须以本次中间成果为准。
            if (project.ConvertPath == null
                || !Directory.Exists(Path.Combine(project.ConvertPath.FullName, rootName))) return null;
            string rootPath = Path.Combine(outputRoot.FullName, rootName);
            if (!Directory.Exists(rootPath))
                throw new DirectoryNotFoundException("图片中间目录未复制到结果目录，请检查：" + rootPath);

            DirectoryInfo root = new DirectoryInfo(rootPath);
            DirectoryInfo result;
            switch (standard)
            {
                case CityModelItem.河南省单位一农村路定制:
                    DirectoryInfo date = root.GetDirectories(project._DataDate).FirstOrDefault();
                    result = date?.GetDirectories(project.ConvertProName + "_" + project._DataTime,
                        SearchOption.AllDirectories).FirstOrDefault();
                    break;
                case CityModelItem.湖南省单位一定制:
                case CityModelItem.农养国省道路况检测数据提交格式_2026年:
                    result = road
                        ? root.GetDirectories("0", SearchOption.AllDirectories).FirstOrDefault()
                        : root.GetDirectories().FirstOrDefault()?.GetDirectories().FirstOrDefault();
                    break;
                default:
                    result = root.GetDirectories(project._DataDate + project._DataTime,
                        SearchOption.AllDirectories).FirstOrDefault();
                    break;
            }

            if (result == null)
                throw new InvalidOperationException("图片中间目录结构不完整，请检查：" + rootPath);
            return result;
        }

        /// <summary>关闭图片导出时只删除存在的目录，兼容仅导出单项指标的中间成果。</summary>
        public static void RemoveImageDirectories(DirectoryInfo outputRoot, CityModelItem standard)
        {
            foreach (string name in new[] { "Images", GetFrontImageRootName(standard) })
            {
                string path = Path.Combine(outputRoot.FullName, name);
                if (Directory.Exists(path)) Directory.Delete(path, true);
            }
        }

        public static List<List<PicAndMile>> SplitByBatchSize(
            List<PicAndMile> pictures,
            int batchSize = DefaultBatchSize)
        {
            List<List<PicAndMile>> batches = new List<List<PicAndMile>>();
            if (pictures == null || pictures.Count == 0)
            {
                return batches;
            }

            if (batchSize <= 0)
            {
                batchSize = DefaultBatchSize;
            }

            for (int start = 0; start < pictures.Count; start += batchSize)
            {
                int count = Math.Min(batchSize, pictures.Count - start);
                batches.Add(pictures.GetRange(start, count));
            }

            return batches;
        }

        public static void ExportStandardBatches(
            DirectoryInfo targetRoot,
            List<List<PicAndMile>> batches,
            CityModelItem standard,
            string suffix,
            IProgress<int> progress)
        {
            if (targetRoot == null || batches == null)
            {
                return;
            }

            foreach (List<PicAndMile> batch in batches) RoadImageExportService.ValidatePictures(batch);

            for (int batchIndex = 0; batchIndex < batches.Count; batchIndex++)
            {
                string directoryName = GetStandardBatchDirectoryName(standard, batchIndex);
                ExportBatch(targetRoot, batches[batchIndex], directoryName, suffix, progress);
            }
        }

        public static void ExportHunanBatches(
            DirectoryInfo targetRoot,
            List<List<PicAndMile>> batches)
        {
            if (targetRoot == null || batches == null)
            {
                return;
            }

            foreach (List<PicAndMile> batch in batches) RoadImageExportService.ValidatePictures(batch);

            for (int batchIndex = 0; batchIndex < batches.Count; batchIndex++)
            {
                string targetDirectory = Path.Combine(targetRoot.FullName, "0", batchIndex.ToString());
                Directory.CreateDirectory(targetDirectory);

                foreach (PicAndMile picture in batches[batchIndex])
                {
                    RoadImageExportService.ExportPicture(picture, Path.Combine(targetDirectory, picture.ResultPicName + ".jpg"));
                }
            }
        }

        private static string GetStandardBatchDirectoryName(CityModelItem standard, int batchIndex)
        {
            switch (standard)
            {
                case CityModelItem.湖南省单位一定制:
                    return batchIndex.ToString("0");
                default:
                    return (batchIndex + 1).ToString("00");
            }
        }

        private static void ExportBatch(
            DirectoryInfo targetRoot,
            List<PicAndMile> pictures,
            string directoryName,
            string suffix,
            IProgress<int> progress)
        {
            string targetDirectory = Path.Combine(targetRoot.FullName, directoryName);
            Directory.CreateDirectory(targetDirectory);

            foreach (PicAndMile picture in pictures)
            {
                string targetPath = Path.Combine(targetDirectory, picture.ResultPicName + suffix);
                if (RoadImageExportService.ExportPicture(picture, targetPath))
                {
                    progress?.Report(1);
                }
            }
        }

    }
}
