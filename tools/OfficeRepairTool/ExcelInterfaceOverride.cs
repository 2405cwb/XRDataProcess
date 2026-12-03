using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using Microsoft.Win32;

namespace OfficeRepairTool
{
    internal sealed class ExcelInterfaceOverride
    {
        internal static readonly Guid WpsLibrary = new Guid("45541000-5750-5300-4B49-4E47534F4655");
        internal static readonly Guid ExcelLibrary = new Guid("00020813-0000-0000-C000-000000000046");
        private static string InterfacePathFor(Guid? iid)
        {
            return @"Interface\" + (iid ?? ExcelProbe.ApplicationInterfaceId).ToString("B").ToUpperInvariant() + @"\TypeLib";
        }
        private static string UserPathFor(Guid? iid) { return @"Software\Classes\" + InterfacePathFor(iid); }

        [DllImport("oleaut32.dll", CharSet = CharSet.Unicode, PreserveSig = true)]
        private static extern int LoadTypeLibEx(string file, int registration, out ITypeLib library);

        internal static bool IsKnownOverride(RegistryTree user, Guid effectiveLibrary, string effectiveVersion, string wpsPath)
        {
            if (user == null || user.Children.Count != 0 || user.Values.Count != 2
                || user.Values.Any(v => v.Kind != RegistryValueKind.String || (v.Name != "" && !string.Equals(v.Name, "Version", StringComparison.OrdinalIgnoreCase))))
                return false;
            Guid id;
            return Guid.TryParse(Value(user, ""), out id) && id == WpsLibrary && Value(user, "Version") == "3.0"
                && effectiveLibrary == WpsLibrary && effectiveVersion == "3.0"
                && wpsPath.IndexOf(@"\Kingsoft\WPS Office\", StringComparison.OrdinalIgnoreCase) >= 0
                && wpsPath.EndsWith(@"\etapi.dll", StringComparison.OrdinalIgnoreCase);
        }

        internal static RegistryTree Inspect(string excel, Action<string> rejected, Guid? iid = null)
        {
            // 仅修复已验证的 64 位客户模式。不同位数和未知注册交给技术人员。
            if (!Environment.Is64BitProcess) { rejected("不是 64 位检测进程。"); return null; }
            RegistryTree saved = ReadUser(iid);
            if (saved == null) { rejected("未找到当前用户的接口 TypeLib 键。"); return null; }
            Guid effective;
            if (!Guid.TryParse(Read(RegistryHive.ClassesRoot, InterfacePathFor(iid), ""), out effective)
                || !IsKnownOverride(saved, effective, Read(RegistryHive.ClassesRoot, InterfacePathFor(iid), "Version"),
                    Read(RegistryHive.ClassesRoot, LibraryPath(WpsLibrary, "3.0", "win32"), "")))
            {
                string values = string.Join("、", saved.Values.Select(v => (v.Name.Length == 0 ? "默认值" : v.Name) + ":" + v.Kind));
                rejected("用户接口不符合已知 WPS 覆盖特征。值名及类型：" + values + "；子键数：" + saved.Children.Count + "。");
                return null;
            }
            return HasValidSystemLibrary(excel, rejected, iid) ? saved : null;
        }

        internal static bool HasValidSystemLibrary(string excel, Action<string> rejected = null, Guid? iid = null)
        {
            Guid id;
            const string version = "1.9";
            if (!Guid.TryParse(Read(RegistryHive.LocalMachine, UserPathFor(iid), ""), out id) || id != ExcelLibrary
                || Read(RegistryHive.LocalMachine, UserPathFor(iid), "Version") != version)
                return Reject(rejected, "系统接口没有指向 Microsoft Excel 1.9 类型库。");
            string path = Read(RegistryHive.LocalMachine, @"Software\Classes\" + LibraryPath(id, version, "win64"), "").Trim('"');
            if (!CommandPath.Same(path, excel) || !WindowsPlatform.IsMicrosoftExcel(path)) return Reject(rejected, "系统 64 位类型库路径未指向已验证的 Excel。");
            // 同一类型库的用户注册也是覆盖；不允许在这种情况下写入。
            string library = @"Software\Classes\" + @"TypeLib\" + id.ToString("B") + @"\" + version;
            using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (var user = root.OpenSubKey(library))
                if (user != null) return Reject(rejected, "当前用户还注册了 Microsoft Excel 1.9 类型库，无法确认移除 WPS 覆盖后的状态。");
            return ProvidesExcelInterface(path, iid ?? ExcelProbe.ApplicationInterfaceId) || Reject(rejected, "无法从系统 Excel 文件读取所需的接口类型信息。");
        }

        private static bool Reject(Action<string> rejected, string reason)
        {
            if (rejected != null) rejected(reason);
            return false;
        }

        internal static bool EffectiveIsExcel(Guid? iid = null)
        {
            Guid id;
            return Guid.TryParse(Read(RegistryHive.ClassesRoot, InterfacePathFor(iid), ""), out id)
                && id == ExcelLibrary && Read(RegistryHive.ClassesRoot, InterfacePathFor(iid), "Version") == "1.9";
        }

        private static bool ProvidesExcelInterface(string file, Guid iid)
        {
            const int RegKindNone = 2;
            ITypeLib library = null;
            ITypeInfo info = null;
            try
            {
                if (LoadTypeLibEx(file, RegKindNone, out library) != 0 || library == null) return false;
                IntPtr attributes;
                library.GetLibAttr(out attributes);
                try
                {
                    var attr = (System.Runtime.InteropServices.ComTypes.TYPELIBATTR)
                        Marshal.PtrToStructure(attributes, typeof(System.Runtime.InteropServices.ComTypes.TYPELIBATTR));
                    if (attr.guid != ExcelLibrary || attr.wMajorVerNum != 1 || attr.wMinorVerNum != 9) return false;
                }
                finally { library.ReleaseTLibAttr(attributes); }
                // 核对文件确实包含要恢复的接口。
                library.GetTypeInfoOfGuid(ref iid, out info);
                return info != null;
            }
            catch (COMException) { return false; }
            finally
            {
                if (info != null) Marshal.ReleaseComObject(info);
                if (library != null) Marshal.ReleaseComObject(library);
            }
        }

        internal sealed class RepairItem
        {
            public string Name;
            public Guid InterfaceId;
            public RegistryTree Original;
            public string BackupFile;
            public Func<RegistryTree> Inspect;
            public Action<string> Backup;
            public Action Remove;
            public Func<RegistryTree> ReadUser;
            public Action<RegistryTree> Restore;
        }

        internal static bool TryRepair(RepairOutcome outcome, RegistryTree saved, string file,
            Func<RegistryTree> inspect, Action<string> backup, Action remove, Func<ProbeResult> verify,
            Func<RegistryTree> readUser, Action<RegistryTree> restore, Action<string, string> report)
        {
            return TryRepairBatch(outcome, new[] { new RepairItem {
                Name = "_Application", Original = saved, BackupFile = file, Inspect = inspect,
                Backup = backup, Remove = remove, ReadUser = readUser, Restore = restore
            } }, verify, report, false);
        }

        internal static bool TryRepairBatch(RepairOutcome outcome, RepairItem[] items, Func<ProbeResult> verify,
            Action<string, string> report, bool requireTemplate)
        {
            var attempted = new System.Collections.Generic.List<RepairItem>();
            outcome.RuleId = "WPS_EXCEL_INTERFACE_REPAIR_FAILED";
            try
            {
                foreach (var item in items)
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(item.BackupFile));
                    item.Backup(item.BackupFile);
                    if (string.IsNullOrEmpty(outcome.Backup)) outcome.Backup = item.BackupFile;
                    else outcome.AdditionalBackups.Add(item.BackupFile);
                }
                // 备份必须全部完成；第一次写入前复核全部目标。
                foreach (var item in items) CheckUnchanged(item);
                report("自动修复", "正在恢复 Excel 出表接口");
                for (int i = 0; i < items.Length; i++)
                {
                    var item = items[i];
                    if (i != 0) CheckUnchanged(item);
                    attempted.Add(item);
                    item.Remove();
                }
                ProbeResult retry = verify();
                report("Excel 复验", retry.Message);
                if (retry.TemplateOpenHResult.HasValue) report("报表模板", retry.TemplateOpenMessage);
                if (!retry.Success || (requireTemplate && (retry.TemplateOpenHResult != 0 || retry.ReturnedWorkbookHResult != 0)))
                {
                    if (!string.IsNullOrWhiteSpace(retry.TemplateOpenMessage)) throw new IOException(retry.TemplateOpenMessage);
                    string code = retry.ApplicationInterfaceHResult.HasValue
                        ? "（0x" + retry.ApplicationInterfaceHResult.Value.ToString("X8") + "）" : "";
                    throw new IOException("Excel 出表接口复验未通过" + code + "：" + retry.Message);
                }
                outcome.RuleId = requireTemplate ? "WPS_EXCEL_WORKBOOK_INTERFACES_REPAIRED" : "WPS_EXCEL_INTERFACE_REPAIRED";
                report("自动修复", requireTemplate ? "已恢复 Excel 报表接口，模板验证通过。" : "已恢复 Excel 出表接口");
                return true;
            }
            catch (Exception ex)
            {
                outcome.Message = ex.Message;
                bool restored = false, incomplete = false;
                for (int i = attempted.Count - 1; i >= 0; i--)
                {
                    var item = attempted[i];
                    try
                    {
                        RegistryTree now = item.ReadUser();
                        if (now == null)
                        {
                            item.Restore(item.Original);
                            restored = true;
                        }
                        else if (RegistryTree.Fingerprint(now) != RegistryTree.Fingerprint(item.Original))
                        {
                            incomplete = true;
                            outcome.Message += " " + item.Name + " 注册已变化，未覆盖新设置。";
                        }
                    }
                    catch (Exception restoreError)
                    {
                        incomplete = true;
                        outcome.Message += " " + item.Name + " 恢复未完成：" + restoreError.Message;
                    }
                }
                if (!incomplete && restored) outcome.Message += " 已恢复修复前设置。";
                report("自动修复", outcome.Message);
                return false;
            }
        }

        private static void CheckUnchanged(RepairItem item)
        {
            if (RegistryTree.Fingerprint(item.Inspect()) != RegistryTree.Fingerprint(item.Original))
                throw new IOException(item.Name + " 接口注册或 Office 状态已改变，未继续修改。");
        }


        internal static RegistryTree ReadUser(Guid? iid = null)
        {
            using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (var key = root.OpenSubKey(UserPathFor(iid)))
                return RegistryTree.Read(key);
        }

        internal static void Backup(string file, Guid? iid = null)
        {
            string reg = Path.Combine(Environment.SystemDirectory, "reg.exe");
            var result = ChildProcess.Run(reg, "export " + ChildProcess.Quote(@"HKCU\" + UserPathFor(iid)) + " " + ChildProcess.Quote(file) + " /reg:64", 15000);
            if (result.ExitCode != 0 || !File.Exists(file)) throw new IOException("接口注册备份失败，未修改。");
            string text = File.ReadAllText(file);
            if (!text.Contains("Windows Registry Editor Version 5.00")
                || text.IndexOf("[HKEY_CURRENT_USER\\" + UserPathFor(iid) + "]", StringComparison.OrdinalIgnoreCase) < 0
                || text.IndexOf(WpsLibrary.ToString("B"), StringComparison.OrdinalIgnoreCase) < 0)
                throw new IOException("接口注册备份校验失败，未修改。");
        }

        internal static void Remove(Guid? iid = null)
        {
            // 不删除 Interface 父键或 WPS 类型库；也不递归删除任何子键。
            using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
                root.DeleteSubKey(UserPathFor(iid), true);
        }

        internal static void Restore(RegistryTree saved, Guid? iid = null)
        {
            if (ReadUser(iid) != null) throw new IOException("用户接口注册已被其他程序修改，请保留备份。");
            using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (var key = root.CreateSubKey(UserPathFor(iid))) saved.Write(key);
            if (RegistryTree.Fingerprint(ReadUser(iid)) != RegistryTree.Fingerprint(saved))
                throw new IOException("接口注册恢复校验失败，请保留备份。");
        }

        private static string LibraryPath(Guid id, string version, string architecture)
        {
            return @"TypeLib\" + id.ToString("B") + @"\" + version + @"\0\" + architecture;
        }

        private static string Value(RegistryTree tree, string name)
        {
            return (string)tree.Values.First(v => string.Equals(v.Name, name, StringComparison.OrdinalIgnoreCase)).Value;
        }

        private static string Read(RegistryHive hive, string path, string name)
        {
            using (var root = RegistryKey.OpenBaseKey(hive, RegistryView.Registry64))
            using (var key = root.OpenSubKey(path))
                return key == null ? "" : Convert.ToString(key.GetValue(name, ""));
        }
    }
}
