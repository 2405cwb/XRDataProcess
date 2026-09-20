using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

namespace XRDataProcess
{
    /// <summary>
    /// 安全读取 YuGuang DLL：显式传入接收容量，像素按实际行布局写入 Bitmap。
    /// </summary>
    internal static class YuGuangBitmapBuffer
    {
        [DllImport("YuGuang.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern int YG_GetLastErrorCode();

        internal static string GetLoadErrorMessage()
        {
            switch (YG_GetLastErrorCode())
            {
                case 1: return "图像路径或读取参数无效。";
                case 2: return "无法打开图像，请检查文件是否存在、是否有读取权限。";
                case 3: return "JPEG 图像损坏、内容不完整或解码失败。";
                case 4: return "图像尺寸超出支持范围（最大宽 15756、高 8064，且总字节数必须在缓冲区容量内）。";
                case 5: return "不支持此图像的颜色空间，请使用灰度或 RGB 彩色 JPEG。";
                default: return "图像读取失败，请检查文件。";
            }
        }

        internal static void CopyToBitmap(Bitmap bitmap, int channels, Func<IntPtr, int, int> readBuffer)
        {
            if (bitmap == null) throw new ArgumentNullException("bitmap");
            if (readBuffer == null) throw new ArgumentNullException("readBuffer");
            if (channels != 1 && channels != 3)
                throw new ArgumentException("余光图像仅支持灰度或三通道彩色格式。", "channels");

            PixelFormat format = channels == 3 ? PixelFormat.Format24bppRgb : PixelFormat.Format8bppIndexed;
            if (bitmap.PixelFormat != format)
                throw new ArgumentException("余光图像的通道数与位图格式不一致。", "bitmap");

            int alignedWidth = checked((bitmap.Width + 3) / 4 * 4);
            int capacity = checked(alignedWidth * bitmap.Height * channels);
            // 与现有 DLL 的静态缓冲区容量保持一致，拒绝超出原生接口范围的数据。
            if (capacity > 15756 * 8064)
                throw new ArgumentException("图像尺寸超出现有余光 DLL 的缓冲区容量。", "bitmap");

            byte[] buffer = new byte[capacity];
            GCHandle handle = GCHandle.Alloc(buffer, GCHandleType.Pinned);
            try
            {
                // 禁止将 Bitmap.Scan0 直接交给 DLL；传入临时数组容量并检查返回状态。
                if (readBuffer(handle.AddrOfPinnedObject(), capacity) != 1)
                    throw new InvalidOperationException("余光图像不存在或接收缓冲区容量不足，请重新加载图像。");
            }
            finally
            {
                handle.Free();
            }

            int rowBytes = checked(bitmap.Width * channels);
            // 现有 DLL 的彩色解码结果紧密排列；灰度解码结果每行按四字节补齐。
            int sourceStride = channels == 3 ? rowBytes : alignedWidth;
            BitmapData data = bitmap.LockBits(new Rectangle(0, 0, bitmap.Width, bitmap.Height),
                ImageLockMode.WriteOnly, format);
            try
            {
                if (Math.Abs((long)data.Stride) < rowBytes)
                    throw new InvalidOperationException("位图行缓冲区不足，无法复制余光图像。");
                for (int y = 0; y < bitmap.Height; y++)
                {
                    int offset = checked(y * sourceStride);
                    if (channels == 3)
                    {
                        // 原图和调整后的图像均为 RGB，Bitmap 的内存像素顺序为 BGR。
                        for (int x = 0; x < rowBytes; x += 3)
                        {
                            byte red = buffer[offset + x];
                            buffer[offset + x] = buffer[offset + x + 2];
                            buffer[offset + x + 2] = red;
                        }
                    }
                    Marshal.Copy(buffer, offset, IntPtr.Add(data.Scan0, checked(y * data.Stride)), rowBytes);
                }
            }
            finally
            {
                bitmap.UnlockBits(data);
            }
        }
    }
}
