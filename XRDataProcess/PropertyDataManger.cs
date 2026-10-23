using Framework.DBHelper;
using HNDtos;
using System.Collections.Generic;

namespace XRDataProcess
{
    public class PropertyDataManger
    {
        private PropertyDataManger() { }
        public static PropertyDataManger Instance { get; } = new PropertyDataManger();
        public static List<HeFeiEntity> AllDatas { get; set; }
        public static List<RowRoad> AllGetRoads { get; set; }
        public static ProjectInfo cPorject;

        public static PropertyDataManger GetInstance(ProjectInfo project)
        {
            // 每次按工程关联的快照读取，不复用旧数据库缓存。
            var rows = AssetLedgerService.Rows(project);
            cPorject = project;
            AllGetRoads = rows;
            return Instance;
        }

        public static void updateInfo(ref List<MilePart> roadpart, Dictionary<string, int> roadTypes, Dictionary<string, int> roadGrades)
        {
            // 全部校验并补齐 DMI 后才替换原分段。
            var result = AssetLedgerService.BuildSegments(cPorject, AllGetRoads, roadTypes, roadGrades);
            roadpart = result;
        }
    }
}
