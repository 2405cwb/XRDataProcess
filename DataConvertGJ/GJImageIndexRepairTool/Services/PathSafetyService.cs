using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;

namespace GJImageIndexRepairTool.Services
{
    internal static class PathSafetyService
    {
        public static string NormalizeDirectory(string path)
        {
            if (string.IsNullOrWhiteSpace(path))
                throw new InvalidDataException("目录路径为空。");
            string fullPath = Path.GetFullPath(path);
            string pathRoot = Path.GetPathRoot(fullPath);
            if (PathsEqual(fullPath, pathRoot))
                return pathRoot;
            return fullPath.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        }

        public static bool IsSameOrUnderDirectory(string path, string root)
        {
            string fullPath = Path.GetFullPath(path);
            string fullRoot = NormalizeDirectory(root);
            string prefix = EndsWithSeparator(fullRoot) ? fullRoot : fullRoot + Path.DirectorySeparatorChar;
            return PathsEqual(fullPath, fullRoot) || fullPath.StartsWith(prefix, StringComparison.OrdinalIgnoreCase);
        }

        public static void EnsurePathInsideRoot(string path, string root, string label, bool allowRoot)
        {
            string fullPath = Path.GetFullPath(path);
            string fullRoot = NormalizeDirectory(root);
            bool same = PathsEqual(fullPath, fullRoot);
            if (!IsSameOrUnderDirectory(fullPath, fullRoot) || (!allowRoot && same))
                throw new InvalidDataException(label + "路径越过允许目录：" + path);

            EnsureNoReparsePoint(fullPath, fullRoot, label);
        }

        public static void EnsureNoReparsePointInAncestors(string path, string label)
        {
            string fullPath = Path.GetFullPath(path);
            string current = File.Exists(fullPath) ? Path.GetDirectoryName(fullPath) : fullPath;
            while (!string.IsNullOrEmpty(current))
            {
                if (Directory.Exists(current) && (File.GetAttributes(current) & FileAttributes.ReparsePoint) != 0)
                    throw new InvalidDataException(label + "经过目录联接或符号链接，不能自动处理：" + current);
                string parent = Path.GetDirectoryName(current);
                if (string.IsNullOrEmpty(parent) || PathsEqual(parent, current))
                    break;
                current = parent;
            }
        }

        public static void EnsureSimpleDirectoryName(string value, string label)
        {
            if (string.IsNullOrWhiteSpace(value) || value == "." || value == ".." ||
                Path.IsPathRooted(value) || value.IndexOf(Path.DirectorySeparatorChar) >= 0 ||
                value.IndexOf(Path.AltDirectorySeparatorChar) >= 0 || value.IndexOf(':') >= 0 ||
                value.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
                throw new InvalidDataException(label + "不是安全的单级目录名：" + value);
        }

        public static void EnsureSimpleFileName(string value, string label)
        {
            if (string.IsNullOrWhiteSpace(value) || value == "." || value == ".." ||
                Path.IsPathRooted(value) || !string.Equals(Path.GetFileName(value), value, StringComparison.Ordinal) ||
                value.IndexOf(Path.DirectorySeparatorChar) >= 0 || value.IndexOf(Path.AltDirectorySeparatorChar) >= 0 ||
                value.IndexOf(':') >= 0 || value.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
                throw new InvalidDataException(label + "不是安全的文件名：" + value);
        }

        public static IEnumerable<string> EnumerateFilesSafe(
            string rootPath,
            string pattern,
            bool recursive,
            CancellationToken cancellationToken)
        {
            string root = NormalizeDirectory(rootPath);
            EnsureNoReparsePointInAncestors(root, "枚举目录");
            var pending = new Stack<DirectoryInfo>();
            pending.Push(new DirectoryInfo(root));
            while (pending.Count > 0)
            {
                cancellationToken.ThrowIfCancellationRequested();
                DirectoryInfo current = pending.Pop();
                foreach (FileInfo file in current.GetFiles(pattern))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if ((file.Attributes & FileAttributes.ReparsePoint) != 0)
                        throw new InvalidDataException("枚举文件是符号链接，不能自动处理：" + file.FullName);
                    EnsurePathInsideRoot(file.FullName, root, "枚举文件", false);
                    yield return file.FullName;
                }

                if (!recursive)
                    continue;
                foreach (DirectoryInfo child in current.GetDirectories())
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if ((child.Attributes & FileAttributes.ReparsePoint) != 0)
                        continue;
                    pending.Push(child);
                }
            }
        }

        private static void EnsureNoReparsePoint(string path, string root, string label)
        {
            string rootFull = NormalizeDirectory(root);
            string fullPath = Path.GetFullPath(path);
            if (File.Exists(fullPath) && (File.GetAttributes(fullPath) & FileAttributes.ReparsePoint) != 0)
                throw new InvalidDataException(label + "是文件符号链接，不能自动处理：" + fullPath);

            string current = File.Exists(fullPath) ? Path.GetDirectoryName(fullPath) : fullPath;
            while (!string.IsNullOrEmpty(current) && IsSameOrUnderDirectory(current, rootFull))
            {
                if (Directory.Exists(current) && (File.GetAttributes(current) & FileAttributes.ReparsePoint) != 0)
                    throw new InvalidDataException(label + "经过目录联接或符号链接，不能自动处理：" + current);
                if (PathsEqual(current, rootFull))
                    break;
                current = Path.GetDirectoryName(current);
            }
        }

        private static bool PathsEqual(string left, string right)
        {
            if (string.IsNullOrEmpty(left) || string.IsNullOrEmpty(right))
                return false;
            return string.Equals(
                left.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar),
                right.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar),
                StringComparison.OrdinalIgnoreCase);
        }

        private static bool EndsWithSeparator(string path)
        {
            return path.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal) ||
                   path.EndsWith(Path.AltDirectorySeparatorChar.ToString(), StringComparison.Ordinal);
        }
    }
}
