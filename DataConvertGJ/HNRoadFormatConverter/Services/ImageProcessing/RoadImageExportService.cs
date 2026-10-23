using HNRoadFormatConverter.Entitys;
using System;
using System.Collections.Generic;
using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace HNRoadFormatConverter.Services.ImageProcessing
{
    /// <summary>统一路面图写出入口：先按原图坐标裁有效区域，再应用工程镜像，不缩放。</summary>
    public static class RoadImageExportService
    {
        public static void ValidatePictures(IEnumerable<PicAndMile> pictures)
        {
            if (pictures == null) return;
            foreach (PicAndMile picture in pictures)
            {
                if (picture.RoadCrop == null && picture.RoadMirror == null) continue;
                // 预检仅读取图片头，实际裁剪时还会校验一次，防止检查后源文件被替换。
                using (FileStream input = File.OpenRead(picture.PicPath))
                {
                    BitmapDecoder decoder = BitmapDecoder.Create(input,
                        BitmapCreateOptions.PreservePixelFormat | BitmapCreateOptions.IgnoreColorProfile,
                        BitmapCacheOption.OnDemand);
                    picture.RoadCrop?.ValidateImageWidth(picture.PicPath, decoder.Frames[0].PixelWidth);
                }
            }
        }

        public static bool ExportPicture(PicAndMile picture, string targetPath)
        {
            if (string.IsNullOrWhiteSpace(picture.PicPath) || !File.Exists(picture.PicPath))
            {
                if (picture.RoadCrop != null || picture.RoadMirror != null)
                    throw new FileNotFoundException($"路面原图不存在：{picture.PicPath}", picture.PicPath);
                return false;
            }
            if (string.Equals(Path.GetFullPath(picture.PicPath), Path.GetFullPath(targetPath), StringComparison.OrdinalIgnoreCase))
                throw new IOException("导出目标不能覆盖原始图片：" + picture.PicPath);

            if (picture.RoadCrop == null && picture.RoadMirror == null)
            {
                File.Copy(picture.PicPath, targetPath, true);
                return true;
            }

            BitmapSource source;
            using (FileStream input = File.OpenRead(picture.PicPath))
            {
                BitmapDecoder decoder = BitmapDecoder.Create(input,
                    BitmapCreateOptions.PreservePixelFormat | BitmapCreateOptions.IgnoreColorProfile,
                    BitmapCacheOption.OnLoad);
                source = decoder.Frames[0];
                picture.RoadCrop?.ValidateImageWidth(picture.PicPath, source.PixelWidth);
                source.Freeze();
            }
            bool needsCrop = picture.RoadCrop != null
                && (picture.RoadCrop.LeftPixel != 0 || picture.RoadCrop.RightPixel != source.PixelWidth);
            if (!needsCrop && picture.RoadMirror == null)
            {
                // 全幅有效区域无需重新编码，但仍须检查实际图宽。
                File.Copy(picture.PicPath, targetPath, true);
                return true;
            }

            BitmapSource result = source;
            if (needsCrop)
            {
                result = new CroppedBitmap(source,
                    new Int32Rect(picture.RoadCrop.LeftPixel, 0, picture.RoadCrop.Width, source.PixelHeight));
                result.Freeze();
            }
            if (picture.RoadMirror != null)
            {
                result = new TransformedBitmap(result, new ScaleTransform(
                    picture.RoadMirror.Horizontal ? -1 : 1, picture.RoadMirror.Vertical ? -1 : 1));
                result.Freeze();
            }
            JpegBitmapEncoder encoder = new JpegBitmapEncoder { QualityLevel = 95 };
            encoder.Frames.Add(BitmapFrame.Create(result));

            // 只替换完整写出的结果图；失败时保留已有结果，绝不覆盖原图。
            string temporaryPath = targetPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (FileStream output = new FileStream(temporaryPath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    encoder.Save(output);
                    output.Flush();
                }
                if (File.Exists(targetPath)) File.Replace(temporaryPath, targetPath, null);
                else File.Move(temporaryPath, targetPath);
            }
            finally
            {
                if (File.Exists(temporaryPath)) File.Delete(temporaryPath);
            }
            return true;
        }
    }
}
