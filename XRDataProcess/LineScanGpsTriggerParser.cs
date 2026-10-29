using System;
using System.Collections.Generic;
using System.Globalization;

namespace XRDataProcess
{
    // 线阵报文：%十进制图像序号,yyyyMMdd,HHmmss,毫秒,微秒,十进制编码器毫米值,结束字段。
    internal static class LineScanGpsTriggerParser
    {
        private sealed class Trigger
        {
            public long ImageIndex;
            public DateTime Utc;
            public long Encoder;
        }

        private static bool IsRecord(string line)
        {
            return !string.IsNullOrEmpty(line) && line.Length > 1 && line[0] == '%' &&
                line[1] >= '0' && line[1] <= '9';
        }

        private static bool IsDigits(string value, int length = 0)
        {
            if (string.IsNullOrEmpty(value) || (length > 0 && value.Length != length)) return false;
            foreach (char character in value)
                if (character < '0' || character > '9') return false;
            return true;
        }

        // 未检测到线阵格式时交回旧解析器；检测到后只按本协议处理，不套用旧设备的时间和里程修正。
        public static bool TryBuildMapping(string[] lines, int endDmi, out bool detected,
            out List<string> mapping, out string error)
        {
            detected = false;
            mapping = new List<string>();
            error = null;
            foreach (string raw in lines)
                if (IsRecord(raw.Trim())) { detected = true; break; }
            if (!detected) return false;

            var triggers = new List<Trigger>();
            for (int row = 0; row < lines.Length; row++)
            {
                string line = lines[row].Trim();
                if (!IsRecord(line))
                {
                    if (line.StartsWith("%CDA") || line.StartsWith("%BDA") || line.StartsWith("%XRC"))
                    {
                        error = "触发文件混用了线阵格式与其他触发格式。";
                        return false;
                    }
                    continue;
                }
                string[] fields = line.Split(',');
                long index;
                long encoder;
                DateTime utc;
                if (fields.Length != 7 || !IsDigits(fields[0].Substring(1)) ||
                    !long.TryParse(fields[0].Substring(1), NumberStyles.None, CultureInfo.InvariantCulture, out index) || index < 1 ||
                    !IsDigits(fields[1], 8) || !IsDigits(fields[2], 6) ||
                    !IsDigits(fields[3], 3) || !IsDigits(fields[4], 3) || !IsDigits(fields[5]) ||
                    !long.TryParse(fields[5], NumberStyles.None, CultureInfo.InvariantCulture, out encoder) ||
                    !DateTime.TryParseExact(fields[1] + fields[2] + fields[3] + fields[4], "yyyyMMddHHmmssffffff",
                        CultureInfo.InvariantCulture, DateTimeStyles.None, out utc))
                {
                    error = string.Format("线阵触发记录格式错误，第 {0} 行。", row + 1);
                    return false;
                }
                var trigger = new Trigger { ImageIndex = index, Encoder = encoder, Utc = DateTime.SpecifyKind(utc, DateTimeKind.Utc) };
                // 重复上报同一图像序号时取最后一条；后续仍检查时间和编码器是否递增。
                if (triggers.Count > 0 && triggers[triggers.Count - 1].ImageIndex == index)
                    triggers[triggers.Count - 1] = trigger;
                else triggers.Add(trigger);
            }
            if (triggers.Count < 2)
            {
                error = "线阵同步失败：至少需要两条不同图像序号的有效触发记录。";
                return false;
            }
            for (int i = 1; i < triggers.Count; i++)
            {
                if (triggers[i].ImageIndex <= triggers[i - 1].ImageIndex ||
                    triggers[i].Utc <= triggers[i - 1].Utc || triggers[i].Encoder <= triggers[i - 1].Encoder)
                {
                    error = "线阵触发记录的图像序号、UTC 时间或编码器值未递增，请检查采集数据。";
                    return false;
                }
            }
            if (endDmi < 0)
            {
                error = "工程结束里程无效。";
                return false;
            }

            int segment = 1;
            // 沿用每 2 米的匹配间隔，编码器直接换算为米，首图从 1 开始不改变里程基准。
            // 开头和结尾采用相邻两条记录外推；不根据稀疏记录间距擅自扣除“停车里程”。
            for (long dmi = 0; dmi <= endDmi; dmi += 2)
                mapping.Add(Interpolate(triggers, dmi, ref segment));
            if (endDmi % 2 != 0) mapping.Add(Interpolate(triggers, endDmi, ref segment));
            return true;
        }

        private static string Interpolate(List<Trigger> triggers, long dmi, ref int segment)
        {
            double encoder = dmi * 1000.0;
            while (segment < triggers.Count - 1 && triggers[segment].Encoder < encoder) segment++;
            Trigger start = triggers[segment - 1];
            Trigger end = triggers[segment];
            double fraction = (encoder - start.Encoder) / (end.Encoder - start.Encoder);
            // DateTime 每个 tick 为 0.1 微秒；按微秒取整，保留报文原始时间精度。
            long ticks = checked((long)Math.Round((end.Utc - start.Utc).Ticks * fraction / 10.0) * 10);
            DateTime time = start.Utc.AddTicks(ticks);
            return time.ToString("HHmmssffffff", CultureInfo.InvariantCulture) + " " + dmi.ToString(CultureInfo.InvariantCulture);
        }
    }
}
