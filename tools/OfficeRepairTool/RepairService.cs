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
        public string RuleId;
    }
    internal sealed class RepairService
    {
        private readonly IRepairPlatform platform;
        private readonly RuleEngine engine = new RuleEngine();
        public RepairService(IRepairPlatform platform) { this.platform = platform; }

        public RepairOutcome Run(EnvironmentInfo original, string backupDirectory, Action<string, string> report)
        {
            Decision decision = engine.Evaluate(original);
            report("调用检查", decision.Message);
            var outcome = new RepairOutcome { Message = decision.Message, RuleId = decision.RuleId };
            if (!decision.CanProbe) return outcome;
            if (original.OfficeRunning)
            {
                outcome.Message = "请保存文件并关闭 Excel 和 WPS，再点击“开始检测并修复”。";
                return outcome;
            }
            // 授权记录只作提示。不能因旧记录或宽限状态而跳过真实 Excel 启动/读写验证。
            RegistryTree saved = null;
            bool attempted = false;
            try
            {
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
                if (!probe.Success) throw new IOException(probe.Message);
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
        private static bool Unchanged(EnvironmentInfo a, EnvironmentInfo b)
        {
            return a.UserFingerprint == b.UserFingerprint && a.MachineFingerprint == b.MachineFingerprint
                && a.EffectiveCommand == b.EffectiveCommand && b.Installs.Count == 1
                && CommandPath.Same(a.Installs[0].Path, b.Installs[0].Path);
        }
    }
}
