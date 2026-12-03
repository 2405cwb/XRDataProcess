using System;
using System.IO;
using System.Text;

namespace OfficeRepairTool
{
    internal sealed class RepairOutcome
    {
        public bool Success;
        public string Message;
        public string Backup;
        public readonly System.Collections.Generic.List<string> AdditionalBackups = new System.Collections.Generic.List<string>();
        public string RuleId;
    }
    internal sealed class RepairService
    {
        private readonly IRepairPlatform platform;
        private readonly RuleEngine engine = new RuleEngine();
        public RepairService(IRepairPlatform platform) { this.platform = platform; }

        public RepairOutcome Run(EnvironmentInfo original, string backupDirectory, Action<string, string> report, Action<string, string> detail = null)
        {
            Decision decision = engine.Evaluate(original);
            report("调用检查", decision.Message);
            var outcome = new RepairOutcome { Message = decision.Message, RuleId = decision.RuleId };
            if (!decision.CanProbe) return outcome;
            if (original.OfficeRunning)
            {
                outcome.RuleId = "OFFICE_RUNNING";
                string names = WindowsPlatform.OfficeProcessNames(original.OfficeProcesses);
                if (names.Length != 0)
                {
                    report("运行中的 Office", names);
                    if (detail != null)
                        foreach (var process in original.OfficeProcesses)
                            detail("进程详情", process.Name + " PID=" + process.Id + " 会话=" + (process.SessionId.HasValue ? process.SessionId.Value.ToString() : "未知"));
                }
                outcome.Message = names.Length == 0
                    ? "请保存文件并关闭 Excel 和 WPS，再重新检测。"
                    : "仍在运行：" + names + "。请保存文件并退出相关程序后重新检测。";
                return outcome;
            }
            // 授权记录只作提示。不能因旧记录或宽限状态而跳过真实 Excel 启动/读写验证。
            RegistryTree saved = null;
            bool attempted = false;
            try
            {
                var windows = platform as WindowsPlatform;
                if (windows != null && CanPreflightWorkbookRepair(decision, windows.TemplatePath, Environment.Is64BitProcess))
                {
                    // 这两条覆盖可只读确认。先预检和备份，再启动 Excel 复验，避免探测进程拦住写入。
                    var repaired = RepairWorkbookInterfaces(original, backupDirectory, outcome, report, detail, ExcelProbe.IsCityPciTemplate(windows.TemplatePath));
                    if (repaired != null)
                    {
                        if (detail != null && !string.IsNullOrEmpty(repaired.WorkbookDiagnostics))
                            detail("工作簿复验", repaired.WorkbookDiagnostics);
                        outcome.Success = true;
                        outcome.Message = "Excel 报表接口已恢复，模板验证通过。请测试出表。";
                        return outcome;
                    }
                    if (outcome.RuleId == "WPS_EXCEL_INTERFACE_REPAIR_FAILED") return outcome;
                }
                if (decision.Action == ActionKind.RemoveWpsOverride)
                {
                    // 修复前重新读取，避免检测期间 Office/WPS 更新或客户设置变化造成误删。
                    EnvironmentInfo current = platform.Inspect();
                    if (!Unchanged(original, current) || current.OfficeRunning
                        || engine.Evaluate(current).Action != ActionKind.RemoveWpsOverride)
                        throw new IOException("电脑状态已改变，请关闭 Office/WPS 后重新检测。");
                    saved = platform.ReadUser();
                    if (saved == null || RegistryTree.Fingerprint(saved) != original.UserFingerprint)
                        throw new IOException("注册信息已改变，未执行修复，请重新检测。");
                    Directory.CreateDirectory(backupDirectory);
                    outcome.Backup = Path.Combine(backupDirectory, "Excel-user-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + "-" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".reg");
                    platform.ExportUser(outcome.Backup);
                    // 备份完成后仍要检查，确保将要删除的内容与备份前一致。
                    current = platform.Inspect();
                    if (!Unchanged(original, current) || current.OfficeRunning) throw new IOException("备份期间电脑状态改变，未执行修复。");
                    report("自动修复", "备份完成，正在恢复 Excel 调用");
                    attempted = true;
                    platform.RemoveUser();
                    current = platform.Inspect();
                    if (current.UserFingerprint != "missing" || current.MachineFingerprint != original.MachineFingerprint
                        || !CommandPath.Same(CommandPath.Executable(current.EffectiveCommand), original.Installs[0].Path))
                        throw new IOException("修复后注册验证失败。");
                    report("自动修复", "已恢复 Excel 调用");
                }
                else report("自动修复", "无需修改");

                report("Excel 验证", "正在启动 Excel 并检查表格读写");
                ProbeResult probe = platform.Probe(original.Installs[0].Path);
                report("Excel 验证", probe.Message);
                if (!probe.ReadWriteSucceeded) throw new IOException(probe.Message);
                if (probe.ApplicationInterfaceHResult != 0)
                {
                    int? code = probe.ApplicationInterfaceHResult;
                    bool typeLibrary = code == ExcelProbe.CantLoadTypeLibrary || code == ExcelProbe.TypeLibraryNotRegistered;
                    outcome.RuleId = typeLibrary ? "EXCEL_TYPELIB_FAILED" : "EXCEL_APPLICATION_INTERFACE_FAILED";
                    string suffix = code.HasValue ? "（0x" + code.Value.ToString("X8") + "）" : "";
                    report("二维出表接口", (typeLibrary ? "Excel 类型库加载失败" : "Excel _Application 接口验证未通过") + suffix);
                    if (detail != null && platform is WindowsPlatform && code.HasValue)
                    {
                        try { detail("Excel 类型库注册", WindowsPlatform.DescribeApplicationTypeLibrary()); }
                        catch (Exception diagnosticError) { detail("Excel 类型库注册", "无法读取：" + diagnosticError.Message); }
                    }
                    bool fixedOverride = false;
                    if (code == ExcelProbe.CantLoadTypeLibrary && !attempted && platform is WindowsPlatform)
                    {
                        string excel = original.Installs[0].Path;
                        Func<RegistryTree> inspect = () =>
                        {
                            var current = platform.Inspect();
                            Action<string> blocked = reason => { if (detail != null) detail("接口修复预检", reason); };
                            if (current.OfficeRunning)
                            {
                                blocked("接口检测后仍有 Office 进程：" + string.Join("、", current.OfficeProcesses.ConvertAll(
                                    p => p.Name + " PID=" + p.Id + " 会话=" + (p.SessionId.HasValue ? p.SessionId.Value.ToString() : "未知"))));
                                return null;
                            }
                            if (!Unchanged(original, current))
                            {
                                blocked("Excel 安装或启动注册在检测期间发生变化。");
                                return null;
                            }
                            return ExcelInterfaceOverride.Inspect(excel, blocked);
                        };
                        RegistryTree userOverride = inspect();
                        if (userOverride != null)
                        {
                            string file = Path.Combine(backupDirectory, "Excel-interface-" + Guid.NewGuid().ToString("N") + ".reg");
                            if (!ExcelInterfaceOverride.TryRepair(outcome, userOverride, file, inspect,
                                filePath => ExcelInterfaceOverride.Backup(filePath), () => ExcelInterfaceOverride.Remove(), () =>
                                {
                                    if (!ExcelInterfaceOverride.EffectiveIsExcel() || !ExcelInterfaceOverride.HasValidSystemLibrary(excel))
                                        throw new IOException("修复后未恢复到 Microsoft Excel 接口。");
                                    var result = platform.Probe(excel);
                                    if (result.Success && (!ExcelInterfaceOverride.EffectiveIsExcel() || ExcelInterfaceOverride.ReadUser() != null))
                                        throw new IOException("复验期间接口注册发生变化，请导出结果。");
                                    probe = result;
                                    return result;
                                }, () => ExcelInterfaceOverride.ReadUser(), tree => ExcelInterfaceOverride.Restore(tree), report))
                                return outcome;
                            fixedOverride = true;
                        }
                    }
                    if (!fixedOverride) throw new IOException(typeLibrary
                        ? "Excel 类型库异常" + suffix + "，不满足自动修复条件。请导出结果交技术人员。"
                        : "二维出表接口验证未通过" + suffix + "，请导出结果交技术人员。");
                }
                report("二维出表接口", "Excel _Application 接口正常");
                if (probe.TemplateOpenHResult.HasValue)
                {
                    report("报表模板", probe.TemplateOpenMessage);
                    if (detail != null && !string.IsNullOrEmpty(probe.WorkbookDiagnostics))
                        detail("工作簿验证", probe.WorkbookDiagnostics);
                    if (probe.TemplateOpenHResult != 0)
                    {
                        outcome.RuleId = "EXCEL_TEMPLATE_OPEN_FAILED";
                        if (detail != null && platform is WindowsPlatform &&
                            (probe.TemplateOpenHResult == ExcelProbe.CantLoadTypeLibrary || probe.TemplateOpenHResult == ExcelProbe.TypeLibraryNotRegistered))
                        {
                            try
                            {
                                detail("Workbooks 注册", WindowsPlatform.DescribeTypeLibrary(ExcelProbe.WorkbooksInterfaceId));
                                detail("_Workbook 注册", WindowsPlatform.DescribeTypeLibrary(ExcelProbe.WorkbookInterfaceId));
                                if (windows != null && ExcelProbe.IsCityPciTemplate(windows.TemplatePath))
                                    detail("_Worksheet 注册", WindowsPlatform.DescribeTypeLibrary(ExcelProbe.WorksheetInterfaceId));
                            }
                            catch (Exception diagnosticError) { detail("工作簿接口注册", "无法读取：" + diagnosticError.Message); }
                        }
                        if (attempted) throw new IOException(probe.TemplateOpenMessage);
                        outcome.Message = "报表模板打开失败，请导出结果。";
                        return outcome;
                    }
                }
                outcome.Success = true;
                outcome.Message = original.License == LicenseState.Licensed
                    ? "检查完成，请打开内业软件测试出表。"
                    : "Excel 启动及读写正常，请测试出表。授权状态请在 Excel“文件 → 账户”核实。";
                return outcome;
            }
            catch (Exception ex)
            {
                outcome.Message = ex.Message;
                if (attempted && saved != null)
                {
                    // 自动回退只允许恢复到空的用户级位置，绝不覆盖并发产生的新注册。
                    try
                    {
                        var now = platform.ReadUser();
                        if (RegistryTree.Fingerprint(now) == RegistryTree.Fingerprint(saved))
                            outcome.Message += " 原设置保持不变。";
                        else if (now == null)
                        {
                            platform.RestoreUser(saved);
                            outcome.Message += " 已恢复修复前设置，请导出结果交技术人员。";
                        }
                        else outcome.Message += " 注册信息发生变化，未覆盖新设置，请保留备份交技术人员。";
                    }
                    catch (Exception restoreError) { outcome.Message += " 自动恢复未完成：" + restoreError.Message; }
                    report("自动修复", outcome.Message);
                }
                return outcome;
            }
        }
        internal static bool CanPreflightWorkbookRepair(Decision decision, string template, bool is64Bit)
        {
            return is64Bit && decision.CanProbe && decision.Action == ActionKind.None && decision.RuleId == "REGISTRATION_OK"
                && !string.IsNullOrWhiteSpace(template) && string.Equals(Path.GetExtension(template), ".xlsx", StringComparison.OrdinalIgnoreCase)
                && File.Exists(template);
        }

        private ProbeResult RepairWorkbookInterfaces(EnvironmentInfo original, string folder, RepairOutcome outcome,
            Action<string, string> report, Action<string, string> detail, bool checkPciSheet)
        {
            string excel = original.Installs[0].Path;
            var items = new System.Collections.Generic.List<ExcelInterfaceOverride.RepairItem>();
            Func<Guid, string, ExcelInterfaceOverride.RepairItem> candidate = (iid, name) =>
            {
                Action<string> blocked = reason => { if (detail != null) detail(name + " 修复预检", reason); };
                Func<RegistryTree> inspect = () =>
                {
                    var current = platform.Inspect();
                    if (current.OfficeRunning)
                    {
                        blocked("仍有 Office 进程：" + WindowsPlatform.OfficeProcessNames(current.OfficeProcesses));
                        return null;
                    }
                    if (!Unchanged(original, current) || !ExcelInterfaceOverride.EffectiveIsExcel())
                    {
                        blocked("Excel 调用路径或 _Application 注册已变化。");
                        return null;
                    }
                    return ExcelInterfaceOverride.Inspect(excel, blocked, iid);
                };
                RegistryTree originalKey = inspect();
                if (originalKey == null) return null;
                return new ExcelInterfaceOverride.RepairItem {
                    Name = name, Original = originalKey, Inspect = inspect, InterfaceId = iid,
                    BackupFile = Path.Combine(folder, "Excel-" + name + "-" + Guid.NewGuid().ToString("N") + ".reg"),
                    Backup = file => ExcelInterfaceOverride.Backup(file, iid),
                    Remove = () => ExcelInterfaceOverride.Remove(iid),
                    ReadUser = () => ExcelInterfaceOverride.ReadUser(iid),
                    Restore = tree => ExcelInterfaceOverride.Restore(tree, iid)
                };
            };
            var workbook = candidate(ExcelProbe.WorkbookInterfaceId, "_Workbook");
            var workbooks = candidate(ExcelProbe.WorkbooksInterfaceId, "Workbooks");
            if (workbook != null && workbooks != null)
            {
                items.Add(workbook);
                items.Add(workbooks);
            }
            if (checkPciSheet)
            {
                var worksheet = candidate(ExcelProbe.WorksheetInterfaceId, "_Worksheet");
                if (worksheet != null) items.Add(worksheet);
            }
            if (items.Count == 0) return null;

            Action checkRegistration = () =>
            {
                foreach (var item in items)
                    if (!ExcelInterfaceOverride.EffectiveIsExcel(item.InterfaceId) || ExcelInterfaceOverride.ReadUser(item.InterfaceId) != null
                        || !ExcelInterfaceOverride.HasValidSystemLibrary(excel, null, item.InterfaceId))
                        throw new IOException("工作簿接口未恢复到 Microsoft Excel 注册。");
            };
            ProbeResult result = null;
            bool repaired = ExcelInterfaceOverride.TryRepairBatch(outcome, items.ToArray(), () =>
            {
                checkRegistration();
                result = platform.Probe(excel);
                if (result.Success && result.TemplateOpenHResult == 0) checkRegistration();
                return result;
            }, report, true);
            return repaired ? result : null;
        }


        private static bool Unchanged(EnvironmentInfo a, EnvironmentInfo b)
        {
            return a.UserFingerprint == b.UserFingerprint && a.MachineFingerprint == b.MachineFingerprint
                && a.EffectiveCommand == b.EffectiveCommand && b.Installs.Count == 1
                && CommandPath.Same(a.Installs[0].Path, b.Installs[0].Path);
        }
    }
}
