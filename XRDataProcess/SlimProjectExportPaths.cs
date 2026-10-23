using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace XRDataProcess
{
    /// <summary>简易工程写出前统一检查源目录及批量工程之间的路径冲突。</summary>
    internal static class SlimProjectExportPaths
    {
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern SafeFileHandle CreateFile(string name, uint access, uint share,
            IntPtr security, uint creation, uint flags, IntPtr template);
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern uint GetFinalPathNameByHandle(SafeFileHandle handle,
            StringBuilder path, uint length, uint flags);

        internal static string Normalize(string path)
        {
            string full = Path.GetFullPath(path);
            // 解析现有目录的目录联接/符号链接，防止别名指向原工程。
            if (Directory.Exists(full))
            {
                using (SafeFileHandle handle = CreateFile(full, 0, 7, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero))
                {
                    if (handle.IsInvalid) throw new IOException("无法检查目录：" + full,
                        new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error()));
                    var buffer = new StringBuilder(32768);
                    uint length = GetFinalPathNameByHandle(handle, buffer, (uint)buffer.Capacity, 0);
                    if (length == 0 || length >= buffer.Capacity) throw new IOException("无法解析目录：" + full);
                    full = buffer.ToString();
                    if (full.StartsWith(@"\\?\UNC\", StringComparison.OrdinalIgnoreCase)) full = @"\\" + full.Substring(8);
                    else if (full.StartsWith(@"\\?\", StringComparison.Ordinal)) full = full.Substring(4);
                }
            }
            string root = Path.GetPathRoot(full);
            return full.Length > root.Length ? full.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) : full;
        }

        private static bool IsInsideOrSame(string path, string directory)
        {
            string prefix = directory.EndsWith(@"\") ? directory : directory + @"\";
            return string.Equals(path, directory, StringComparison.OrdinalIgnoreCase)
                || path.StartsWith(prefix, StringComparison.OrdinalIgnoreCase);
        }

        internal static void Validate(IEnumerable<string> projectDirectories, string outputDirectory)
        {
            if (string.IsNullOrWhiteSpace(outputDirectory) || !Directory.Exists(outputDirectory))
                throw new IOException("请选择一个存在的输出目录。");
            string output = Normalize(outputDirectory);
            var sources = new List<string>();
            var targets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string sourcePath in projectDirectories)
            {
                if (!Directory.Exists(sourcePath)) throw new DirectoryNotFoundException("源工程目录不存在：" + sourcePath);
                sources.Add(Normalize(sourcePath));
                string target = Path.Combine(output, new DirectoryInfo(sourcePath).Name);
                if (!targets.Add(target)) throw new IOException("本次导出包含同名工程，会写入同一个目录。请分别导出：" + target);
            }
            foreach (string source in sources)
            {
                string parent = Directory.GetParent(source)?.FullName;
                if (string.Equals(output, parent, StringComparison.OrdinalIgnoreCase) || IsInsideOrSame(output, source))
                    throw new IOException("不能选择工程的上级目录、工程目录或其内部目录。请另选独立的输出目录。"
                        + "\r\n\r\n工程目录：" + source + "\r\n所选目录：" + output);
                foreach (string target in targets)
                    if (IsInsideOrSame(target, source) || IsInsideOrSame(source, target))
                        throw new IOException("导出目标与已打开工程冲突，请选择其他目录：\r\n" + target + "\r\n源工程：" + source);
            }
            foreach (string target in targets)
                if (Directory.Exists(target) || File.Exists(target))
                    throw new IOException("输出目录中已存在同名工程，请选择新的输出目录，避免覆盖或混入旧结果：\r\n" + target);

        }
    }
}
