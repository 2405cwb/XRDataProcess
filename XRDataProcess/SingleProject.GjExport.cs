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
            ExportSelectedGjWithSegmentation(outputRoot, name, selection, false);
        }

        internal void ExportSelectedGjWithSegmentation(string outputRoot, string name, HashSet<string> selection, bool useAssets)
        {
            using (AssetLedgerService.SegmentationScope(useAssets))
            {
                // 本次显式选择，不继承 Excel 报表设置；原始断面仍保留其采样间距。
                if (useAssets) AssetLedgerService.Rows(_ProjectInfo);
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
                writers["DR"] = (p, info, dir, n) => MyExcelDegreeSmall2018.Convent_Damage2023(p, info, dir, 10, n);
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
    }
}
