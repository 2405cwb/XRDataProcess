using System;
using System.Globalization;
using System.IO;
using System.Threading.Tasks;

namespace XRDataProcess
{
    public partial class SingleProject
    {
        private string _gpsDiagnosticOutput;
        private string GpsMatchOutput(string name) => Path.Combine(_gpsDiagnosticOutput ?? _DataDir.FullName, name);

        internal Task<GpsDiagnosticRun> PreviewGpsMatchAsync(GpsDiagnosticSource source, string gpsPath)
        {
            return Task.Run(() =>
            {
                string scratch = Path.Combine(Path.GetTempPath(), "XR-GpsDiagnostics-" + Guid.NewGuid().ToString("N"));
                var result = new GpsMatchingResult { ProjectPath = _DataDir.FullName };
                var run = new GpsDiagnosticRun(result, source?.Name ?? "按二维规则", gpsPath);
                var previousSyncInputs = _gpsSyncInputs;
                double previousCorrection = GPSInfo._GGACorrection;
                Directory.CreateDirectory(scratch);
                _gpsSyncInputs = new System.Collections.Generic.List<string>();
                _gpsDiagnosticOutput = scratch;
                _gpsMatchingResult = result;
                try
                {
                    MappingGPS2MileCore(result, source, gpsPath);
                    foreach (string name in GpsDiagnosticRun.OutputNames)
                    {
                        string path = GpsMatchOutput(name);
                        if (File.Exists(path)) run.Outputs.Add(name, File.ReadAllLines(path));
                    }
                    if (result.EmergencyPlan != null)
                    {
                        run.EmergencyOutputs["GPSTime2Dmi.txt"] = result.EmergencyPlan.SyncLines;
                        run.EmergencyOutputs["GPSInfo.txt"] = result.EmergencyPlan.GpsLines;
                        run.EmergencyOutputs["GPS2Mile.txt"] = result.EmergencyPlan.MappedLines;
                    }
                    run.SyncInputs = _gpsSyncInputs.ToArray();
                }
                catch (Exception ex)
                {
                    result.Success = false;
                    result.AddDetail("试算失败：" + ex.Message);
                }
                finally
                {
                    _gpsMatchingResult = null;
                    _gpsDiagnosticOutput = null;
                    _gpsSyncInputs = previousSyncInputs;
                    GPSInfo._GGACorrection = previousCorrection;
                    try { Directory.Delete(scratch, true); }
                    catch (IOException ex) { result.AddDetail("清理临时目录失败：" + ex.Message); }
                    catch (UnauthorizedAccessException ex) { result.AddDetail("清理临时目录失败：" + ex.Message); }
                }
                return run;
            });
        }

        internal DateTime GpsDiagnosticDate =>
            DateTime.TryParseExact(_ProjectInfo._DataDate, "yyyyMMdd", CultureInfo.InvariantCulture,
                DateTimeStyles.None, out DateTime date) ? date : DateTime.MinValue;

        internal string GpsDiagnosticProjectSummary =>
            string.Format("{0}   {1}   起终桩号 {2} → {3}   工程里程 {4} m   设备类型 {5}   路线 {6}",
                _DataDir.Name, _ProjectInfo._DataDate, _ProjectInfo._StartMile, _ProjectInfo._EndMile,
                _ProjectInfo._EndDmi, _Setting.equipType == 1 ? "二三维" : "模块化", _ProjectInfo._RoadCode);
    }
}
