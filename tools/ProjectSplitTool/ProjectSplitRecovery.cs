using System;
using System.IO;
using System.Linq;

namespace ProjectSplitTool
{
    internal sealed class ProjectSplitRecovery
    {
        private const string Manifest = "task.txt";
        private const string LockFile = "task.lock";
        private const string Marker = ".split-owner";
        private const string Completed = "task.complete";
        private readonly string staging;
        private readonly string[] names;

        private ProjectSplitRecovery(string staging, string[] names)
        {
            this.staging = staging;
            this.names = names;
        }

        public static ProjectSplitRecovery Begin(string output, string[] names)
        {
            string path = Path.Combine(output, ".split-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(path);
            return new ProjectSplitRecovery(path, names);
        }

        public FileStream Lock() => new FileStream(Path.Combine(staging, LockFile), FileMode.OpenOrCreate,
            FileAccess.ReadWrite, FileShare.None);

        public void Record() => File.WriteAllLines(Path.Combine(staging, Manifest), names);
        public void MarkComplete() => File.WriteAllText(Path.Combine(staging, Completed), "");

        public string CreateSegment(string name)
        {
            string path = Path.Combine(staging, name);
            Directory.CreateDirectory(path);
            File.WriteAllText(Path.Combine(path, Marker), Path.GetFileName(staging));
            return path;
        }

        public void Publish(string name) => Directory.Move(Path.Combine(staging, name),
            Path.Combine(Path.GetDirectoryName(staging), name));

        public static System.Collections.Generic.IEnumerable<ProjectSplitRecovery> Find(string output)
        {
            foreach (string path in Directory.EnumerateDirectories(output, ".split-*"))
            {
                string folder = Path.GetFileName(path);
                if (!Guid.TryParseExact(folder.Substring(7), "N", out _) || IsLink(path)
                    || File.Exists(Path.Combine(path, Completed)))
                    continue;
                string manifest = Path.Combine(path, Manifest);
                string[] names = File.Exists(manifest) && !IsLink(manifest) ? File.ReadAllLines(manifest) : new string[0];
                if (names.Any(name => string.IsNullOrWhiteSpace(name) || name == "." || name == ".."
                    || name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 || name != Path.GetFileName(name)
                    || name.TrimEnd(' ', '.') != name))
                    names = new string[0];
                yield return new ProjectSplitRecovery(path, names);
            }
        }

        public bool CanClean => names.Length > 0;

        public string Description
        {
            get
            {
                var published = Published().Select(Path.GetFileName).ToArray();
                return Path.GetFileName(staging) + (published.Length == 0 ? "" : "\r\n已写入：" + string.Join("、", published));
            }
        }

        private System.Collections.Generic.IEnumerable<string> Published()
        {
            string output = Path.GetDirectoryName(staging);
            foreach (string name in names)
            {
                string target = Path.Combine(output, name);
                string marker = Path.Combine(target, Marker);
                if (Directory.Exists(target) && !IsLink(target) && File.Exists(marker) && !IsLink(marker)
                    && File.ReadAllText(marker) == Path.GetFileName(staging))
                    yield return target;
            }
        }

        private static bool IsLink(string path) => (File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0;

        public void Clean()
        {
            if (!CanClean || IsLink(staging))
                throw new IOException("无法确认未完成任务的归属。");

            using (Lock())
            {
                if (File.Exists(Path.Combine(staging, Completed)))
                    throw new IOException("任务已完成。");
                foreach (string target in Published())
                    Directory.Move(target, Path.Combine(staging, Path.GetFileName(target)));
            }
            Directory.Delete(staging, true);
        }

        public void Complete()
        {
            // 先移除任务目录。之后即使中断，也不会把已完成工程识别为残留。
            var published = Published().ToArray();
            Directory.Delete(staging, true);
            foreach (string target in published)
            {
                try { File.Delete(Path.Combine(target, Marker)); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
        }
    }
}
