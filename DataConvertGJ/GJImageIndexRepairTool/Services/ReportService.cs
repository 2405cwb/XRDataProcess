using GJImageIndexRepairTool.Models;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace GJImageIndexRepairTool.Services
{
    public sealed class ReportService
    {
        public void ExportProjectReport(string path, IEnumerable<ProjectScanResult> projects)
        {
            var lines = new List<string>();
            lines.Add("工程名,方向,起点,终点,状态,里程来源,路面状态,路面数量,路面间隔,景观状态,景观数量,景观间隔,问题摘要");

            foreach (ProjectScanResult project in projects)
            {
                var roadSets = project.ImageSets.Where(t => t.Kind == ImageSetKind.Road).ToList();
                var streetSets = project.ImageSets.Where(t => t.Kind == ImageSetKind.Street).ToList();
                lines.Add(string.Join(",", new[]
                {
                    Csv(project.ProjectName),
                    Csv(GetDirectionText(project.Direction)),
                    Csv(MileFormatService.FormatDisplay(project.StartMileMeters)),
                    Csv(MileFormatService.FormatDisplay(project.EndMileMeters)),
                    Csv(GetStatusText(project.Status)),
                    Csv(project.MileSource),
                    Csv(GetAggregateStatusText(roadSets)),
                    Csv(roadSets.Sum(t => t.ImageFileCount).ToString()),
                    Csv(GetIntervalsText(roadSets)),
                    Csv(GetAggregateStatusText(streetSets)),
                    Csv(streetSets.Sum(t => t.ImageFileCount).ToString()),
                    Csv(GetIntervalsText(streetSets)),
                    Csv(project.Summary)
                }));
            }

            File.WriteAllLines(path, lines, new UTF8Encoding(true));
        }

        public void ExportRepairReport(string path, IEnumerable<ProjectRepairSummary> projects)
        {
            using (var stream = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.Read))
            using (var writer = new StreamWriter(stream, new UTF8Encoding(true)))
            {
                writer.WriteLine("工程名,工程路径,事务ID,事务状态,需人工确认,错误,工程清单路径");
                foreach (ProjectRepairSummary project in projects)
                {
                    writer.WriteLine(string.Join(",", new[]
                    {
                        Csv(project.ProjectName),
                        Csv(project.ProjectPath),
                        Csv(project.TransactionId),
                        Csv(GetTransactionStatusText(project.Status)),
                        Csv(project.RequiresManualConfirmation ? "是" : "否"),
                        Csv(project.Error),
                        Csv(project.ProjectManifestPath)
                    }));
                }
            }
        }

        public string GetStatusText(RepairStatus status)
        {
            switch (status)
            {
                case RepairStatus.Normal:
                    return "正常";
                case RepairStatus.Repairable:
                    return "可修复";
                case RepairStatus.Repaired:
                    return "已修复";
                case RepairStatus.NeedConfirm:
                    return "需人工确认";
                case RepairStatus.CannotRepair:
                    return "无法修复";
                case RepairStatus.Skipped:
                    return "已跳过";
                default:
                    return "未知";
            }
        }

        public string GetDirectionText(ProjectDirection direction)
        {
            switch (direction)
            {
                case ProjectDirection.Up:
                    return "上行";
                case ProjectDirection.Down:
                    return "下行";
                default:
                    return "未知";
            }
        }

        public string GetTransactionStatusText(string status)
        {
            if (string.Equals(status, TransactionStatuses.Completed, StringComparison.OrdinalIgnoreCase))
                return "成功";
            if (string.Equals(status, TransactionStatuses.RolledBack, StringComparison.OrdinalIgnoreCase))
                return "已回滚";
            if (string.Equals(status, TransactionStatuses.Prepared, StringComparison.OrdinalIgnoreCase))
                return "已准备";
            if (string.Equals(status, TransactionStatuses.InProgress, StringComparison.OrdinalIgnoreCase))
                return "执行中";
            if (string.Equals(status, TransactionStatuses.RollingBack, StringComparison.OrdinalIgnoreCase))
                return "回滚中";
            if (string.Equals(status, TransactionStatuses.Failed, StringComparison.OrdinalIgnoreCase))
                return "失败";
            if (string.Equals(status, "Pending", StringComparison.OrdinalIgnoreCase))
                return "等待处理";
            if (string.Equals(status, "Cancelled", StringComparison.OrdinalIgnoreCase))
                return "已取消，未处理";
            if (string.Equals(status, "Skipped", StringComparison.OrdinalIgnoreCase))
                return "已跳过";
            return status ?? "";
        }

        private string Csv(string value)
        {
            if (value == null)
                value = "";

            return "\"" + value.Replace("\"", "\"\"") + "\"";
        }

        private string GetAggregateStatusText(IList<ImageSetScanResult> sets)
        {
            if (sets == null || sets.Count == 0)
                return "";

            return GetStatusText(GetAggregateStatus(sets));
        }

        public RepairStatus GetAggregateStatus(IList<ImageSetScanResult> sets)
        {
            if (sets.Any(t => t.Status == RepairStatus.CannotRepair))
                return RepairStatus.CannotRepair;
            if (sets.Any(t => t.Status == RepairStatus.NeedConfirm))
                return RepairStatus.NeedConfirm;
            if (sets.Any(t => t.Status == RepairStatus.Repairable))
                return RepairStatus.Repairable;
            if (sets.Any(t => t.Status == RepairStatus.Repaired))
                return RepairStatus.Repaired;
            if (sets.All(t => t.Status == RepairStatus.Skipped))
                return RepairStatus.Skipped;
            return RepairStatus.Normal;
        }

        private string GetIntervalsText(IList<ImageSetScanResult> sets)
        {
            if (sets == null || sets.Count == 0)
                return "";

            return string.Join("/", sets.Select(t => t.IntervalMeters).Where(t => t > 0).Distinct().OrderBy(t => t).Select(t => t + "m"));
        }
    }
}
