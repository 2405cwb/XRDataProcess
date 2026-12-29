using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace XRDataProcess
{
    public partial class SingleProject
    {
        private List<string> _gpsSyncInputs = new List<string>();
        private string GetGpsSyncFolder(string kind)
        {
            string folder = Path.Combine(_DataDir.FullName, kind + "Img", "SYN");
            // 兼容旧版失败后留下的目录。只读取，不把原始目录再移动或改名。
            return !Directory.Exists(folder) && Directory.Exists(folder + "_ERROR") ? folder + "_ERROR" : folder;
        }

        // 仅由批量窗口在用户明确同意后调用。原始文件保持不变，成果文件先备份再写入。
        internal Task ApplyEmergencyGpsRecoveryAsync(GpsMatchingResult result, bool userApproved)
        {
            var plan = result.EmergencyPlan;
            return Task.Run(() => {
                if (!userApproved)
                {
                    result.AddDetail("未同意应急估算恢复，原匹配文件保持不变。");
                    result.EmergencyPlan = null;
                    return;
                }
                bool writing = false;
                try
                {
                    if (plan == null || plan.OriginalOutputs == null) throw new IOException("应急候选已失效，请重新检测。");
                    foreach (var input in plan.SourceHashes)
                        if (!File.Exists(input.Key) || GpsEmergencyPlan.Hash(input.Key) != input.Value)
                            throw new IOException("原始数据已变化，取消应急恢复，请重新检测。");
                    foreach (var output in plan.OriginalOutputs)
                        if (output.Value == null ? File.Exists(output.Key) : !File.Exists(output.Key) || !File.ReadAllBytes(output.Key).SequenceEqual(output.Value))
                            throw new IOException("原匹配结果已变化，取消应急恢复，请重新检测。");
                    string backup = Path.Combine(_DataDir.FullName, "GpsEmergencyBackup", DateTime.Now.ToString("yyyyMMdd-HHmmss") + "-" + Guid.NewGuid().ToString("N").Substring(0, 8));
                    Directory.CreateDirectory(backup);
                    foreach (var output in plan.OriginalOutputs)
                        if (output.Value != null) File.WriteAllBytes(Path.Combine(backup, Path.GetFileName(output.Key)), output.Value);
                    string note = string.Format("应急估算恢复（用户已确认）。同步来源：{0}；GPS 来源：{1}；时间偏移：{2:F3} 秒；拟合 RMS：{3:F2} 米，最大误差：{4:F2} 米（不是定位精度）。原始轨迹 {5:F2} 米，恢复后轨迹 {6:F2} 米。请核对图像与轨迹，并联系售后检查设备授时模块。备份：{7}",
                        result.SyncSource, result.GpsSource, plan.OffsetSeconds, plan.RmsMeters, plan.MaxMeters, plan.RawLength, plan.MappedLength, backup);
                    File.WriteAllLines(Path.Combine(backup, "说明.txt"), new[] { note, "未备份的成果文件原先不存在。原始 trigger/gps 未修改。" }, Encoding.UTF8);
                    writing = true;
                    File.WriteAllLines(Path.Combine(_DataDir.FullName, "GPSTime2Dmi.txt"), plan.SyncLines);
                    File.WriteAllLines(Path.Combine(_DataDir.FullName, "GPSInfo.txt"), plan.GpsLines);
                    File.WriteAllLines(Path.Combine(_DataDir.FullName, "GPS2Mile.txt"), plan.MappedLines);
                    string lengthCheck;
                    if (!TryCheckProjectTrack(Path.Combine(_DataDir.FullName, "GPS2Mile.txt"), _ProjectInfo._EndDmi, out lengthCheck, plan.PauseStarts))
                        throw new IOException(lengthCheck);
                    result.LengthCheck = lengthCheck;
                    note += Environment.NewLine + lengthCheck;
                    // 高精度成果未按估算时间重建，不能保留旧文件让下游误用。
                    string high = Path.Combine(_DataDir.FullName, "HighGps2Mile.txt");
                    if (File.Exists(high)) File.Delete(high);
                    File.WriteAllLines(Path.Combine(_DataDir.FullName, "GenerateGPSMessage.txt"), new[] { note });
                    result.MatchedRows = plan.MappedLines.Length;
                    result.AddDetail(note); result.Success = true; result.EmergencyUsed = true;
                }
                catch (Exception ex)
                {
                    result.Success = false;
                    result.AddDetail("应急恢复未完成：" + ex.Message);
                    if (writing) foreach (var output in plan.OriginalOutputs)
                    {
                        try { if (output.Value == null) { if (File.Exists(output.Key)) File.Delete(output.Key); } else File.WriteAllBytes(output.Key, output.Value); }
                        catch (Exception restore) { result.AddDetail("恢复原文件失败：" + output.Key + "；" + restore.Message); }
                    }
                }
                finally { result.EmergencyPlan = null; }
            });
        }
    }
}
