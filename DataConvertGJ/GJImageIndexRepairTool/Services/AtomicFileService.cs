using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace GJImageIndexRepairTool.Services
{
    internal static class AtomicFileService
    {
        public static void WriteAllText(string path, string content, Encoding encoding)
        {
            string tempPath = CreateTempPath(path);
            try
            {
                using (var stream = new FileStream(tempPath, FileMode.CreateNew, FileAccess.Write, FileShare.None, 65536, FileOptions.WriteThrough))
                using (var writer = new StreamWriter(stream, encoding))
                {
                    writer.Write(content);
                    writer.Flush();
                    stream.Flush(true);
                }

                CommitTempFile(tempPath, path);
            }
            finally
            {
                if (File.Exists(tempPath))
                    File.Delete(tempPath);
            }
        }

        public static void CopyFile(string sourcePath, string destinationPath)
        {
            string tempPath = CreateTempPath(destinationPath);
            try
            {
                using (var source = new FileStream(sourcePath, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (var destination = new FileStream(tempPath, FileMode.CreateNew, FileAccess.Write, FileShare.None, 65536, FileOptions.WriteThrough))
                {
                    source.CopyTo(destination);
                    destination.Flush(true);
                }

                CommitTempFile(tempPath, destinationPath);
            }
            finally
            {
                if (File.Exists(tempPath))
                    File.Delete(tempPath);
            }
        }

        public static string CreateTempPath(string destinationPath)
        {
            string directory = Path.GetDirectoryName(destinationPath);
            Directory.CreateDirectory(directory);
            return Path.Combine(directory, "." + Path.GetFileName(destinationPath) + "." + Guid.NewGuid().ToString("N") + ".tmp");
        }

        public static void CommitTempFile(string tempPath, string destinationPath)
        {
            if (File.Exists(destinationPath))
                File.Replace(tempPath, destinationPath, null, true);
            else
                File.Move(tempPath, destinationPath);
        }

        public static string ComputeSha256(string path)
        {
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (SHA256 hash = SHA256.Create())
                return BitConverter.ToString(hash.ComputeHash(stream)).Replace("-", "");
        }
    }
}
