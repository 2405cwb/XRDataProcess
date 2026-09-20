using GJImageIndexRepairTool.Models;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;

namespace GJImageIndexRepairTool.Services
{
    public sealed class OperationDetailService
    {
        private static readonly string[] Headers =
        {
            "Kind", "SegmentTime", "LineNumber", "OldMileText", "NewMileText",
            "OldMileMeters", "NewMileMeters", "OldFileName", "NewFileName",
            "OldFullPath", "NewFullPath", "TemporaryFullPath", "OldIndexLine", "NewIndexLine"
        };

        public void WriteOperations(string path, IEnumerable<ImageRepairOperation> operations)
        {
            WriteOperations(path, operations, CancellationToken.None);
        }

        public void WriteOperations(string path, IEnumerable<ImageRepairOperation> operations, CancellationToken cancellationToken)
        {
            string tempPath = AtomicFileService.CreateTempPath(path);
            try
            {
                using (var stream = new FileStream(tempPath, FileMode.CreateNew, FileAccess.Write, FileShare.None, 65536, FileOptions.WriteThrough))
                using (var writer = new StreamWriter(stream, new UTF8Encoding(true), 65536, true))
                {
                    WriteRecord(writer, Headers);
                    foreach (ImageRepairOperation operation in operations)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        WriteRecord(writer, ToFields(operation));
                    }

                    writer.Flush();
                    stream.Flush(true);
                }

                AtomicFileService.CommitTempFile(tempPath, path);
            }
            finally
            {
                if (File.Exists(tempPath))
                    File.Delete(tempPath);
            }
        }

        public List<ImageRepairOperation> ReadOperations(string path)
        {
            var operations = new List<ImageRepairOperation>();
            using (var reader = new StreamReader(path, Encoding.UTF8, true))
            {
                List<string> header = ReadRecord(reader);
                ValidateHeader(header);

                List<string> fields;
                while ((fields = ReadRecord(reader)) != null)
                {
                    if (fields.Count == 1 && fields[0].Length == 0)
                        continue;
                    if (fields.Count != Headers.Length)
                        throw new InvalidDataException("操作明细 CSV 字段数不正确。");
                    operations.Add(FromFields(fields));
                }
            }

            return operations;
        }

        private static string[] ToFields(ImageRepairOperation operation)
        {
            return new[]
            {
                operation.Kind,
                operation.SegmentTime,
                operation.LineNumber.ToString(CultureInfo.InvariantCulture),
                operation.OldMileText,
                operation.NewMileText,
                operation.OldMileMeters.ToString(CultureInfo.InvariantCulture),
                operation.NewMileMeters.ToString(CultureInfo.InvariantCulture),
                operation.OldFileName,
                operation.NewFileName,
                operation.OldFullPath,
                operation.NewFullPath,
                operation.TemporaryFullPath,
                operation.OldIndexLine,
                operation.NewIndexLine
            };
        }

        private static ImageRepairOperation FromFields(IList<string> fields)
        {
            return new ImageRepairOperation
            {
                Kind = fields[0],
                SegmentTime = fields[1],
                LineNumber = ParseInt(fields[2], "LineNumber"),
                OldMileText = fields[3],
                NewMileText = fields[4],
                OldMileMeters = ParseInt(fields[5], "OldMileMeters"),
                NewMileMeters = ParseInt(fields[6], "NewMileMeters"),
                OldFileName = fields[7],
                NewFileName = fields[8],
                OldFullPath = fields[9],
                NewFullPath = fields[10],
                TemporaryFullPath = fields[11],
                OldIndexLine = fields[12],
                NewIndexLine = fields[13]
            };
        }

        private static int ParseInt(string value, string fieldName)
        {
            int result;
            if (!int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out result))
                throw new InvalidDataException("操作明细字段无效：" + fieldName);
            return result;
        }

        private static void ValidateHeader(IList<string> header)
        {
            if (header == null || header.Count != Headers.Length)
                throw new InvalidDataException("操作明细 CSV 表头无效。");

            for (int i = 0; i < Headers.Length; i++)
            {
                if (!string.Equals(header[i], Headers[i], StringComparison.Ordinal))
                    throw new InvalidDataException("操作明细 CSV 表头不兼容：" + header[i]);
            }
        }

        private static void WriteRecord(TextWriter writer, IEnumerable<string> fields)
        {
            bool first = true;
            foreach (string field in fields)
            {
                if (!first)
                    writer.Write(',');
                writer.Write('"');
                writer.Write((field ?? "").Replace("\"", "\"\""));
                writer.Write('"');
                first = false;
            }
            writer.WriteLine();
        }

        private static List<string> ReadRecord(TextReader reader)
        {
            var fields = new List<string>();
            var field = new StringBuilder();
            bool inQuotes = false;
            bool hasData = false;

            while (true)
            {
                int value = reader.Read();
                if (value < 0)
                {
                    if (!hasData && fields.Count == 0 && field.Length == 0)
                        return null;
                    if (inQuotes)
                        throw new InvalidDataException("操作明细 CSV 引号未闭合。");
                    fields.Add(field.ToString());
                    return fields;
                }

                hasData = true;
                char ch = (char)value;
                if (inQuotes)
                {
                    if (ch == '"')
                    {
                        if (reader.Peek() == '"')
                        {
                            reader.Read();
                            field.Append('"');
                        }
                        else
                        {
                            inQuotes = false;
                        }
                    }
                    else
                    {
                        field.Append(ch);
                    }
                    continue;
                }

                if (ch == '"' && field.Length == 0)
                    inQuotes = true;
                else if (ch == ',')
                {
                    fields.Add(field.ToString());
                    field.Length = 0;
                }
                else if (ch == '\r' || ch == '\n')
                {
                    if (ch == '\r' && reader.Peek() == '\n')
                        reader.Read();
                    fields.Add(field.ToString());
                    return fields;
                }
                else
                    field.Append(ch);
            }
        }
    }
}
