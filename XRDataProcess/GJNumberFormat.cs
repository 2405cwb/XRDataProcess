using System.Globalization;
using Farmework.Other.enumTools;

namespace XRDataProcess
{
    internal static class GJNumberFormat
    {
        // 保留原来的三位舍入规则，只去掉为零的第三位。
        internal static string TenMetreMileage(double kilometres)
        {
            string text = kilometres.ToString("f3", CultureInfo.InvariantCulture);
            return text.EndsWith("0") ? text.Substring(0, text.Length - 1) : text;
        }

        internal static string StandardMileage(double kilometres, int previousDecimals = 3)
        {
            return IsStandard2025() ? TenMetreMileage(kilometres) : kilometres.ToString("f" + previousDecimals);
        }

        internal static string StandardHeight(double millimetres)
        {
            return IsStandard2025() ? millimetres.ToString("f2", CultureInfo.InvariantCulture) : millimetres.ToString();
        }

        private static bool IsStandard2025()
        {
            return XRSetting.GetInstance().gjStandardNew == hnEnumTools.CityModelItem.公路路面技术状况自动化检测规程;
        }
    }
}
