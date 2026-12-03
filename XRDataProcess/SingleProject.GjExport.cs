using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Farmework.Other.enumTools;

namespace XRDataProcess
{
    internal static class GjDiseaseArea
    {
        internal static double Calculated(RoadDiseaseType disease)
        {
            // 保留原始累计面积，DR 仍自行加权，避免重复乘权重。
            return disease.totalarea * disease.weight;
        }
    }

    public partial class SingleProject
    {
        private delegate bool GjInitialize(int interval, bool disease, bool iri, bool rut, bool bump, bool mpd);
        private delegate void GjWriter(string path, ProjectInfo info, DirectoryInfo dir, string name);

        // 每个成果独立初始化，不能让未勾选的数据成为其他成果的前置条件。
        internal void ExportSelectedGj(string outputRoot, string name, HashSet<string> selection)
        {
            // 国检转换固定使用规范区间，不继承报表的资产分段设置。
            using (AssetLedgerService.SegmentationScope(false))
            {
                ExportSelectedGjCore(outputRoot, name, selection);
            }
        }

        private void ExportSelectedGjCore(string outputRoot, string name, HashSet<string> selection)
        {
            bool rural = _Setting.ParmStyle == StandardParmType.RuralRoadlowLevel;
            bool small = _Setting.SelectDrawDis == 1;
            bool national = _Setting.gjStandardNew == hnEnumTools.CityModelItem.农养国省道路况检测数据提交格式_2026年;
            bool henan = _Setting.gjStandardNew == hnEnumTools.CityModelItem.河南省单位一农村路定制;
            if (national && rural) throw new InvalidOperationException("低等级农村公路不支持农养国省道 2026 格式。");

            GjInitialize init;
            Func<double, bool, bool> initRaw;
            var writers = new Dictionary<string, GjWriter>();
            if (rural && small)
            {
                init = (i, d, a, r, b, m) => MyExcelVillageDegreeSmall.InitProData(_DataDir, _ProjectInfo, i, d, a, false, r, b, a || b, m);
                initRaw = (i, height) => MyExcelVillageDegreeSmall.InitProDataD(_DataDir, _ProjectInfo, i, false, false, false, false, height, height);
                writers["DR"] = (p, info, dir, n) => MyExcelVillageDegreeSmall.Convent_Damage2023(p, info, dir, 10, n);
                writers["LBIFile"] = MyExcelVillageDegreeSmall.Convent_Lbi2023;
                writers["IRI"] = MyExcelVillageDegreeSmall.Convent_Iri2023;
                writers["RIFile"] = _Setting.isGDIriCalculate ? (GjWriter)MyExcelVillageDegreeSmall.Convent_GdLP2023 : MyExcelVillageDegreeSmall.Convent_LP2023;
            }
            else if (rural)
            {
                init = (i, d, a, r, b, m) => MyExcelVillageDegree.InitProData(_DataDir, _ProjectInfo, i, d, a, false, r, b, a || b, m);
                initRaw = (i, height) => MyExcelVillageDegree.InitProDataD(_DataDir, _ProjectInfo, i, false, false, false, false, height, height);
                writers["DR"] = (p, info, dir, n) => MyExcelVillageDegree.Convent_Damage2024_AnHui(p, info, dir, 10, n, ".txt");
                writers["LBIFile"] = (p, info, dir, n) => MyExcelVillageDegree.Convent_Lbi2024_1(p, info, dir, n, ".txt");
                writers["IRI"] = (p, info, dir, n) => MyExcelVillageDegree.Convent_Iri2023(p, info, dir, n, ".txt");
                writers["RIFile"] = (p, info, dir, n) =>
                {
                    if (_Setting.isGDIriCalculate) MyExcelVillageDegree.Convent_GdLP2023(p, info, dir, n, ".txt");
                    else MyExcelVillageDegree.Convent_LP2023(p, info, dir, n, ".txt");
                };
            }
            else if (small)
            {
                init = (i, d, a, r, b, m) => MyExcelDegreeSmall2018.InitProData(_DataDir, _ProjectInfo, i, d, a, false, r, b, a || b, m);
                initRaw = (i, height) => MyExcelDegreeSmall2018.InitProDataD(_DataDir, _ProjectInfo, i, false, false, false, false, height, true);
                writers["DR"] = MyExcelDegreeSmall2018.Convent_DamageStandard;
                writers["LBIFile"] = MyExcelDegreeSmall2018.Convent_Lbi2023;
                writers["IRI"] = MyExcelDegreeSmall2018.Convent_Iri2023;
                writers["RD"] = MyExcelDegreeSmall2018.Convent_Rut_Standard;
                writers["PB"] = MyExcelDegreeSmall2018.Convent_Bump2024;
                writers["MPD"] = MyExcelDegreeSmall2018.Convent_Mpd2024_Standard;
                writers["RIFile"] = MyExcelDegreeSmall2018.Convent_LP2023;
                writers["RDFile"] = MyExcelDegreeSmall2018.Convent_TP2024_ChongQing;
                writers["TTFile"] = MyExcelDegreeSmall2018.Convent_TT2024_Standard;
                if (national)
                {
                    writers["LBIFile"] = (p, info, dir, n) => MyExcelDegreeSmall2018.Convent_Lbi2024_HuNan(p, info, dir, n, ".txt");
                    writers["IRI"] = (p, info, dir, n) => MyExcelDegreeSmall2018.Convent_Iri2024_HuNan(p, info, dir, n, ".txt");
                    writers["RD"] = (p, info, dir, n) => MyExcelDegreeSmall2018.Convent_Rut2024_HuNan(p, info, dir, n, ".txt");
                    writers["PB"] = (p, info, dir, n) => MyExcelDegreeSmall2018.Convent_Bump2024_HuNan(p, info, dir, n, ".txt");
                }
            }
            else
            {
                init = (i, d, a, r, b, m) => MyExcelDegree2018.InitProData(_DataDir, _ProjectInfo, i, d, a, false, r, b, a || b, m);
                initRaw = (i, height) => MyExcelDegree2018.InitProDataD(_DataDir, _ProjectInfo, i, false, false, false, false, height, true);
                writers["DR"] = (p, info, dir, n) => MyExcelDegree2018.Convent_DamageStandard(p, info, dir, 10, n);
                writers["LBIFile"] = MyExcelDegree2018.Convent_Standard;
                writers["IRI"] = (p, info, dir, n) => MyExcelDegree2018.Convent_Iri2024_Standard(p, info, dir, n, ".txt");
                writers["RD"] = MyExcelDegree2018.Convent_Rut_Standard;
                writers["PB"] = MyExcelDegree2018.Convent_Bump2024;
                writers["MPD"] = MyExcelDegree2018.Convent_Mpd2024_Standard;
                writers["RIFile"] = MyExcelDegree2018.Convent_LPStandard;
                writers["RDFile"] = MyExcelDegree2018.Convent_TP2024_ChongQing;
                writers["TTFile"] = MyExcelDegree2018.Convent_TT2024_Standard;
                if (national)
                {
                    writers["LBIFile"] = (p, info, dir, n) => MyExcelDegree2018.Convent_Lbi2024_HuNan(p, info, dir, n, ".txt");
                    writers["IRI"] = (p, info, dir, n) => MyExcelDegree2018.Convent_Iri2024_HuNan(p, info, dir, n, ".txt");
                    writers["RD"] = (p, info, dir, n) => MyExcelDegree2018.Convent_Rut2024_HuNan(p, info, dir, n, ".txt");
                    writers["PB"] = (p, info, dir, n) => MyExcelDegree2018.Convent_Bump2024_HuNan(p, info, dir, n, ".txt");
                }
            }

            if (henan)
            {
                if (!rural) throw new InvalidOperationException("河南省农村路定制仅支持低等级农村公路。");
                if (small) writers["DR"] = (p, info, dir, n) => MyExcelVillageDegreeSmall.Convent_Damage2024(p, info, dir, 10, n);
                else
                {
                    writers["DR"] = (p, info, dir, n) => MyExcelVillageDegree.Convent_Damage2024_HeNan(p, info, dir, 10, n, ".csv");
                    writers["IRI"] = (p, info, dir, n) => MyExcelVillageDegree.Convent_Iri2024_HeNan(p, info, dir, n, ".csv");
                    writers["LBIFile"] = (p, info, dir, n) => MyExcelVillageDegree.Convent_Lbi2024_HeNan(p, info, dir, n, ".csv");
                    if (!_Setting.isGDIriCalculate)
                        writers["RIFile"] = (p, info, dir, n) => MyExcelVillageDegree.Convent_LP2024_HeNan(p, info, dir, n, ".csv");
                }
            }

            bool oldMark = _Setting.banMarkSign;
            int oldExcel = _Setting.ExcelType;
            int oldRut = _Setting.OutRut;
            try
            {
                // 通用报表模板的 GPS 前置检查不适用于独立国检成果。
                _Setting.ExcelType = 0;
                if (!_ProjectInfo._IsRut) _Setting.OutRut = 0;
                foreach (string key in new[] { "DR", "LBIFile", "IRI", "RD", "PB", "MPD", "RIFile", "RDFile", "TTFile" })
                {
                    if (!selection.Contains(key)) continue;
                    if (!writers.ContainsKey(key)) throw new InvalidOperationException("当前模式不支持输出 " + key);
                    if (key == "DR" && !File.Exists(Path.Combine(_DataDir.FullName, "RoadImg", "Camera0", "Road2Mile.txt")))
                        throw new FileNotFoundException("DR：缺失路面图像里程对应文件 Road2Mile.txt。");
                    if ((key == "IRI" || key == "PB" || key == "MPD" || key == "RIFile") && !_ProjectInfo._IsIRIMTD)
                        throw new InvalidOperationException(key + "：工程未启用平整度/纹理数据，请取消该项或补充数据。");
                    if ((key == "RD" || key == "RDFile") && !_ProjectInfo._IsRut)
                        throw new InvalidOperationException(key + "：工程未启用车辙数据，请取消该项或补充数据。");
                    if (key == "TTFile" && !Enumerable.Range(0, 3).Any(side => File.Exists(Path.Combine(_DataDir.FullName, "IRIMTD", "Laser" + side, "lasval.txt"))))
                        throw new FileNotFoundException("TTFile：缺失纹理高程源文件 Laser*/lasval.txt。");
                    _Setting.banMarkSign = key != "DR";
                    bool gd = rural && key == "RIFile" && _Setting.isGDIriCalculate;
                    if (gd && !File.Exists(Path.Combine(_DataDir.FullName, "IRIMTD", "DAQ0", "acc1mmDatas.txt")))
                        throw new FileNotFoundException("RIFile：缺失惯导原始数据 acc1mmDatas.txt。");
                    ValidateGjMeasurementInputs(key, gd);
                    bool ready = gd || (key == "RIFile" || key == "RDFile"
                        ? initRaw(key == "RDFile" ? 0.1 : henan ? 1.0 : _Setting.IRIAlgorithmInterval, key == "RIFile")
                        : init(national && key == "LBIFile" ? 5 : 10, key == "DR", key == "IRI", key == "RD", key == "PB", key == "MPD"));
                    if (!ready) throw new InvalidOperationException(key + "：数据加载失败，请检查该项数据。原成果未替换。");
                    string folder = national ? (key == "LBIFile" ? "GPS" : key == "PB" ? "BUMP" : key == "RD" ? "RDFile" : key) : key;
                    string path = Path.Combine(outputRoot, folder);
                    Directory.CreateDirectory(path);
                    writers[key](path, _ProjectInfo, _DataDir, name);
                    // 旧写入器可能静默跳过缺失数据，不能把只有表头的文件当作成功。
                    string[] files = Directory.GetFiles(path, "*", SearchOption.AllDirectories);
                    if (files.Length == 0 || files.Any(f => !File.ReadLines(f).Skip(1).Any()))
                        throw new InvalidOperationException(key + "：没有生成有效数据，请检查该项源文件。原成果未替换。");
                }
            }
            finally
            {
                _Setting.banMarkSign = oldMark;
                _Setting.ExcelType = oldExcel;
                _Setting.OutRut = oldRut;
            }
        }

        internal void ValidateStagedGjMeasurementFiles(string stage)
        {
            foreach (string file in Directory.EnumerateFiles(stage, "*", SearchOption.AllDirectories))
            {
                string folder = Path.GetFileName(Path.GetDirectoryName(file));
                if ((folder != "IRI" && folder != "RIFile") ||
                    !(Path.GetExtension(file).Equals(".txt", StringComparison.OrdinalIgnoreCase) ||
                      Path.GetExtension(file).Equals(".csv", StringComparison.OrdinalIgnoreCase)))
                    continue;

                // 侧别校验只用于明确包含左右列的文本模板。
                string header = File.ReadLines(file).FirstOrDefault();
                if (header != null && header.Contains("\uFFFD"))
                    header = File.ReadLines(file, System.Text.Encoding.Default).FirstOrDefault();
                if (header == null || !header.Contains("左") || !header.Contains("右")) continue;
                bool permitsZeroPlaceholder = _Setting.gjStandardNew != hnEnumTools.CityModelItem.公路路面技术状况自动化检测规程;
                ValidateGjMeasurementColumns(new[] { file }, permitsZeroPlaceholder);
            }
        }

        private void ValidateGjMeasurementInputs(string output, bool gd)
        {
            string root = Path.Combine(_DataDir.FullName, "IRIMTD");
            if (output == "IRI" || output == "PB" || (output == "RIFile" && !gd))
            {
                string issue = GlobalExcel.MeasurementConfigurationIssue(root, "DAQ", true, _ProjectInfo._IsDIRIMTD, "平整度");
                if (issue != null) throw new InvalidOperationException(issue);
                foreach (int side in GlobalExcel.MeasurementSides(root, "DAQ", _ProjectInfo._IsDIRIMTD))
                {
                    string channel = Path.Combine(root, "DAQ" + side);
                    RequireGjMeasurementFile(output, Path.Combine(channel, "Speed_10m.txt"));
                    RequireGjMeasurementFile(output, Path.Combine(channel, output == "IRI" ? "IRI_10m.txt" : "Resample.txt"));
                }
            }
            if (output == "MPD")
            {
                foreach (int side in GlobalExcel.MeasurementSides(root, "Laser", _ProjectInfo._IsDIRIMTD))
                    RequireGjMeasurementFile(output, Path.Combine(root, "Laser" + side, "MPD_10m.txt"));
            }
            if (output == "RDFile")
            {
                string rutRoot = Path.Combine(_DataDir.FullName, "RUT");
                foreach (int side in GlobalExcel.MeasurementSides(rutRoot, "camera", _ProjectInfo._RutMode == 1))
                {
                    string processed = Path.Combine(rutRoot, "camera" + side, "data");
                    string camera = Path.Combine(_DataDir.FullName, "camera" + side);
                    RequireGjMeasurementFile(output, Path.Combine(camera, "rutcfg.ini"));
                    if (!Directory.Exists(processed) || !Directory.EnumerateFiles(processed, "*.dtw").Any() ||
                        !Directory.Exists(Path.Combine(camera, "data")) ||
                        !Directory.EnumerateFiles(Path.Combine(camera, "data"), "*.dat").Any())
                        throw new InvalidOperationException("RDFile：缺少车辙断面数据 " + processed);
                }
                foreach (int side in GlobalExcel.MeasurementSides(root, "DAQ", _ProjectInfo._IsDIRIMTD))
                    RequireGjMeasurementFile(output, Path.Combine(root, "DAQ" + side, "Speed_10m.txt"));
            }
            if (output == "RD")
            {
                string rutRoot = Path.Combine(_DataDir.FullName, "Rut");
                foreach (int side in GlobalExcel.MeasurementSides(rutRoot, "camera", _ProjectInfo._RutMode == 1))
                    RequireGjMeasurementFile(output, Path.Combine(rutRoot, "camera" + side, "orirut.txt"));
            }
        }

        private static void RequireGjMeasurementFile(string output, string path)
        {
            if (!GlobalExcel.HasMeasurementFile(path))
                throw new InvalidOperationException(output + "：缺少有效数据文件 " + path);
        }

        private void ValidateGjMeasurementColumns(IEnumerable<string> files, bool permitsZeroPlaceholder)
        {
            bool rightOnly = GlobalExcel.PrimaryIriSide(_ProjectInfo, _DataDir.FullName) == 1;
            bool hasRight = rightOnly || _ProjectInfo._IsDIRIMTD;
            foreach (string file in files)
            {
                int line = 1;
                foreach (string row in File.ReadLines(file).Skip(1))
                {
                    line++;
                    string[] fields = row.Split(',');
                    bool zeroPlaceholder = permitsZeroPlaceholder && !hasRight &&
                        fields.Length >= 3 && double.TryParse(fields[2], out double value) && value == 0;
                    if (fields.Length < 3 || !IsGjMeasurementValue(fields[1], !rightOnly) ||
                        (!zeroPlaceholder && !IsGjMeasurementValue(fields[2], hasRight)))
                    {
                        throw new InvalidOperationException(string.Format("{0}：第 {1} 行的侧别与工程通道不一致。", Path.GetFileName(file), line));
                    }
                }
                if (line == 1)
                    throw new InvalidOperationException(Path.GetFileName(file) + "：缺少数据行。");
            }
        }

        private static bool IsGjMeasurementValue(string text, bool expected)
        {
            if (!expected) return string.IsNullOrWhiteSpace(text);
            return double.TryParse(text, out double value) && !double.IsNaN(value) && !double.IsInfinity(value);
        }
    }
}
