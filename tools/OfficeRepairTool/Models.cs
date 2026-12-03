using System;
using System.Collections.Generic;
using System.Linq;

namespace OfficeRepairTool
{
    internal enum LicenseState { Unknown, Licensed, Unlicensed, Grace }
    internal enum ActionKind { None, RemoveWpsOverride }

    internal sealed class OfficeInstall
    {
        public string Path;
        public string Version;
    }

    internal sealed class OfficeProcessInfo
    {
        public string Name;
        public int Id;
        public int? SessionId;
    }

    internal sealed class EnvironmentInfo
    {
        public List<OfficeInstall> Installs = new List<OfficeInstall>();
        public string UserCommand = "";
        public string MachineCommand = "";
        public string EffectiveCommand = "";
        public string UserFingerprint = "";
        public string MachineFingerprint = "";
        public bool OfficeRunning;
        public List<OfficeProcessInfo> OfficeProcesses = new List<OfficeProcessInfo>();
        public List<string> InstalledProductIds = new List<string>();
        public bool UsesModernLicensing;
        public LicenseState License;
        public string LicenseNote = "尚未检查";
    }

    internal sealed class Decision
    {
        public string RuleId;
        public string Message;
        public ActionKind Action;
        public bool CanProbe;
    }

    // 每种故障独立实现一个规则。规则只判断，不访问注册表、不执行修复。
    // 新增规则时先写测试，再加入 RuleEngine 的有序列表，避免影响已验证的分支。
    internal interface IDiagnosticRule
    {
        Decision Evaluate(EnvironmentInfo info);
    }

    internal sealed class RuleEngine
    {
        private readonly IDiagnosticRule[] rules = {
            new MissingOfficeRule(), new MultipleOfficeRule(), new WpsOverrideRule(), new RegistrationRule()
        };
        public Decision Evaluate(EnvironmentInfo info)
        {
            return rules.Select(r => r.Evaluate(info)).First(d => d != null);
        }
    }

    internal sealed class MissingOfficeRule : IDiagnosticRule
    {
        public Decision Evaluate(EnvironmentInfo e)
        {
            return e.Installs.Count == 0 ? new Decision { RuleId = "OFFICE_NOT_FOUND",
                Message = "未找到 Microsoft Excel，请安装或修复 Office。" } : null;
        }
    }

    internal sealed class MultipleOfficeRule : IDiagnosticRule
    {
        public Decision Evaluate(EnvironmentInfo e)
        {
            // 多个版本并不等于一定冲突。没有明确选版策略前，不自动卸载、切换或删除注册。
            return e.Installs.Count > 1 ? new Decision { RuleId = "MULTIPLE_OFFICE",
                Message = "发现多个 Excel 安装位置，请导出结果交给技术人员确认使用版本。" } : null;
        }
    }

    internal sealed class WpsOverrideRule : IDiagnosticRule
    {
        public Decision Evaluate(EnvironmentInfo e)
        {
            if (!CommandPath.IsWps(e.UserCommand)) return null;
            bool machineIsExcel = CommandPath.Same(CommandPath.Executable(e.MachineCommand), e.Installs[0].Path);
            if (!machineIsExcel || !CommandPath.IsWps(e.EffectiveCommand))
                return new Decision { RuleId = "WPS_COMPLEX", Message = "发现 WPS 注册，但系统 Excel 注册不完整或情况不一致，请交技术人员处理。" };
            return new Decision { RuleId = "WPS_USER_OVERRIDE", Action = ActionKind.RemoveWpsOverride,
                Message = "发现 WPS 覆盖，准备备份并恢复 Excel 调用。", CanProbe = true };
        }
    }

    internal sealed class RegistrationRule : IDiagnosticRule
    {
        public Decision Evaluate(EnvironmentInfo e)
        {
            string expected = e.Installs[0].Path;
            bool ok = CommandPath.Same(CommandPath.Executable(e.EffectiveCommand), expected);
            return new Decision { RuleId = ok ? "REGISTRATION_OK" : "REGISTRATION_OTHER",
                CanProbe = ok, Message = ok ? "Excel 调用路径正常，无需修改。" : "Excel 调用路径异常，请导出结果交给技术人员处理。" };
        }
    }
}
