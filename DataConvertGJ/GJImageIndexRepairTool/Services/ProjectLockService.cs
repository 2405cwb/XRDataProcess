using System;
using System.IO;

namespace GJImageIndexRepairTool.Services
{
    internal static class ProjectLockService
    {
        private const string LockFileName = ".gjimageindexrepair.lock";

        public static FileStream Acquire(string projectPath)
        {
            string lockPath = Path.Combine(projectPath, LockFileName);
            try
            {
                return new FileStream(lockPath, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
            }
            catch (IOException ex)
            {
                throw new IOException("工程正在被另一个修复任务处理，请关闭其他实例后重试：" + projectPath, ex);
            }
        }
    }
}
