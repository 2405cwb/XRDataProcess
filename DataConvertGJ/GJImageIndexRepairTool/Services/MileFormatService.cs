using System;
using System.Globalization;
using System.Text.RegularExpressions;

namespace GJImageIndexRepairTool.Services
{
    public static class MileFormatService
    {
        private static readonly Regex IndexMileRegex = new Regex(@"^(?<km>\d+)\+(?<meter>\d+)$", RegexOptions.Compiled);
        private static readonly Regex KmNumberRegex = new Regex(@"(?<km>\d+(?:\.\d+)?)", RegexOptions.Compiled);

        public static bool TryParseIndexMile(string text, out int meters, out int decimalDigits)
        {
            meters = 0;
            decimalDigits = 3;

            if (string.IsNullOrWhiteSpace(text))
                return false;

            Match match = IndexMileRegex.Match(text.Trim());
            if (!match.Success)
                return false;

            int km;
            if (!int.TryParse(match.Groups["km"].Value, out km))
                return false;

            string meterText = match.Groups["meter"].Value;
            decimalDigits = meterText.Length >= 6 ? 6 : 3;

            int meterPart;
            if (!int.TryParse(meterText, out meterPart))
                return false;

            if (decimalDigits >= 6)
                meterPart = (int)Math.Round(meterPart / 1000.0);

            meters = km * 1000 + meterPart;
            return true;
        }

        public static bool TryParseKmText(string text, out int meters)
        {
            meters = 0;

            if (string.IsNullOrWhiteSpace(text))
                return false;

            Match match = KmNumberRegex.Match(text.Trim());
            if (!match.Success)
                return false;

            double km;
            if (!double.TryParse(match.Groups["km"].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out km))
                return false;

            meters = (int)Math.Round(km * 1000.0);
            return true;
        }

        public static string FormatIndexMile(int meters, int decimalDigits)
        {
            if (meters < 0)
                meters = 0;

            int km = meters / 1000;
            int meter = meters % 1000;

            if (decimalDigits >= 6)
                return string.Format(CultureInfo.InvariantCulture, "{0:000}+{1:000}000", km, meter);

            return string.Format(CultureInfo.InvariantCulture, "{0:000}+{1:000}", km, meter);
        }

        public static string FormatKmFileToken(int meters)
        {
            if (meters < 0)
                meters = 0;

            return (meters / 1000.0).ToString("0.000", CultureInfo.InvariantCulture);
        }

        public static string FormatDisplay(int? meters)
        {
            if (!meters.HasValue)
                return "";

            return FormatIndexMile(meters.Value, 3);
        }
    }
}
