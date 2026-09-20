using GJImageIndexRepairTool.Models;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace GJImageIndexRepairTool.Services
{
    public sealed class IndexFileService
    {
        private static readonly Regex FileMileRegex = new Regex(@"\d+(?:\.\d+)?(?=\.jpg$)", RegexOptions.Compiled | RegexOptions.IgnoreCase);

        public List<IndexLineInfo> ReadIndexLines(string indexPath)
        {
            var result = new List<IndexLineInfo>();
            string indexDirectory = Path.GetDirectoryName(indexPath);
            string[] lines = TextFileFormatService.Read(indexPath).Lines;

            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i];
                var info = new IndexLineInfo
                {
                    LineNumber = i + 1,
                    OriginalText = line,
                    IsValid = false
                };

                string[] parts = line.Split(new[] { "->" }, StringSplitOptions.None);
                if (parts.Length != 4)
                {
                    info.ErrorMessage = "索引行格式不是 工程->桩号->目录->文件名";
                    result.Add(info);
                    continue;
                }

                int mileMeters;
                int mileDigits;
                if (!MileFormatService.TryParseIndexMile(parts[1], out mileMeters, out mileDigits))
                {
                    info.ErrorMessage = "索引桩号格式无效";
                    result.Add(info);
                    continue;
                }

                try
                {
                    if (string.IsNullOrWhiteSpace(parts[0]))
                        throw new InvalidDataException("工程名为空。");
                    PathSafetyService.EnsureSimpleDirectoryName(parts[2], "图片目录");
                    PathSafetyService.EnsureSimpleFileName(parts[3], "图片文件");
                    if (!string.Equals(Path.GetExtension(parts[3]), ".jpg", StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException("图片扩展名不是 jpg。");

                    string packageDirectory = Path.Combine(indexDirectory, parts[2]);
                    string fullImagePath = Path.Combine(packageDirectory, parts[3]);
                    PathSafetyService.EnsurePathInsideRoot(packageDirectory, indexDirectory, "图片目录", false);
                    PathSafetyService.EnsurePathInsideRoot(fullImagePath, indexDirectory, "图片文件", false);

                    info.ProjectName = parts[0];
                    info.MileText = parts[1];
                    info.MileMeters = mileMeters;
                    info.MileDecimalDigits = mileDigits;
                    info.PackageName = parts[2];
                    info.FileName = parts[3];
                    info.FullImagePath = fullImagePath;
                    info.IsValid = true;
                }
                catch (Exception ex)
                {
                    info.ErrorMessage = ex.Message;
                }
                result.Add(info);
            }

            return result;
        }

        public int GuessIntervalMeters(IEnumerable<IndexLineInfo> lines)
        {
            var validMiles = lines.Where(t => t.IsValid).Select(t => t.MileMeters).ToList();
            if (validMiles.Count < 2)
                return 0;

            return validMiles.Zip(validMiles.Skip(1), (a, b) => Math.Abs(a - b))
                .Where(t => t > 0)
                .GroupBy(t => t)
                .OrderByDescending(t => t.Count())
                .ThenByDescending(t => t.Key)
                .Select(t => t.Key)
                .FirstOrDefault();
        }

        public ImageRepairOperation BuildOperation(IndexLineInfo line, int newMileMeters)
        {
            string newMile = MileFormatService.FormatIndexMile(newMileMeters, line.MileDecimalDigits);
            string newFileName = BuildNewFileName(line.FileName, line.MileMeters, newMileMeters);
            string newFullPath = Path.Combine(Path.GetDirectoryName(line.FullImagePath), newFileName);

            return new ImageRepairOperation
            {
                LineNumber = line.LineNumber,
                OldMileText = line.MileText,
                NewMileText = newMile,
                OldMileMeters = line.MileMeters,
                NewMileMeters = newMileMeters,
                OldFileName = line.FileName,
                NewFileName = newFileName,
                OldFullPath = line.FullImagePath,
                NewFullPath = newFullPath,
                OldIndexLine = line.OriginalText,
                NewIndexLine = string.Join("->", new[] { line.ProjectName, newMile, line.PackageName, newFileName })
            };
        }

        public string BuildNewFileName(string oldFileName, int oldMileMeters, int newMileMeters)
        {
            string newToken = MileFormatService.FormatKmFileToken(newMileMeters);
            MatchCollection matches = FileMileRegex.Matches(oldFileName ?? "");
            if (matches.Count == 0)
                return oldFileName;

            Match last = matches[matches.Count - 1];
            return oldFileName.Substring(0, last.Index) + newToken + oldFileName.Substring(last.Index + last.Length);
        }

        public bool TryParseFileNameMile(string fileName, out int mileMeters)
        {
            mileMeters = 0;

            MatchCollection matches = FileMileRegex.Matches(fileName ?? "");
            if (matches.Count == 0)
                return false;

            Match last = matches[matches.Count - 1];
            return MileFormatService.TryParseKmText(last.Value, out mileMeters);
        }
    }
}
