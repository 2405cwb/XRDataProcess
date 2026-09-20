using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace GJImageIndexRepairTool.Services
{
    internal sealed class TextFileSnapshot
    {
        public Encoding Encoding { get; set; }
        public byte[] Preamble { get; set; }
        public string NewLine { get; set; }
        public bool EndsWithNewLine { get; set; }
        public string[] Lines { get; set; }
    }

    internal static class TextFileFormatService
    {
        public static TextFileSnapshot Read(string path)
        {
            byte[] bytes = File.ReadAllBytes(path);
            int offset;
            byte[] preamble;
            Encoding encoding = DetectEncoding(bytes, out offset, out preamble);
            string text = encoding.GetString(bytes, offset, bytes.Length - offset);
            string newLine = DetectNewLine(text);
            bool endsWithNewLine = text.EndsWith("\r\n", StringComparison.Ordinal) ||
                                   text.EndsWith("\n", StringComparison.Ordinal) ||
                                   text.EndsWith("\r", StringComparison.Ordinal);
            string[] lines = SplitLines(text, endsWithNewLine);
            return new TextFileSnapshot
            {
                Encoding = encoding,
                Preamble = preamble,
                NewLine = newLine,
                EndsWithNewLine = endsWithNewLine,
                Lines = lines
            };
        }

        public static void Write(string path, TextFileSnapshot format, IEnumerable<string> lines)
        {
            var builder = new StringBuilder();
            bool first = true;
            foreach (string line in lines)
            {
                if (!first)
                    builder.Append(format.NewLine);
                builder.Append(line ?? "");
                first = false;
            }
            if (format.EndsWithNewLine && !first)
                builder.Append(format.NewLine);

            byte[] body = format.Encoding.GetBytes(builder.ToString());
            using (var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None, 65536, FileOptions.WriteThrough))
            {
                if (format.Preamble != null && format.Preamble.Length > 0)
                    stream.Write(format.Preamble, 0, format.Preamble.Length);
                stream.Write(body, 0, body.Length);
                stream.Flush(true);
            }
        }

        private static Encoding DetectEncoding(byte[] bytes, out int offset, out byte[] preamble)
        {
            if (StartsWith(bytes, new byte[] { 0xEF, 0xBB, 0xBF }))
            {
                offset = 3;
                preamble = new byte[] { 0xEF, 0xBB, 0xBF };
                return new UTF8Encoding(false, true);
            }
            if (StartsWith(bytes, new byte[] { 0xFF, 0xFE }))
            {
                offset = 2;
                preamble = new byte[] { 0xFF, 0xFE };
                return new UnicodeEncoding(false, false, true);
            }
            if (StartsWith(bytes, new byte[] { 0xFE, 0xFF }))
            {
                offset = 2;
                preamble = new byte[] { 0xFE, 0xFF };
                return new UnicodeEncoding(true, false, true);
            }

            offset = 0;
            preamble = new byte[0];
            var utf8 = new UTF8Encoding(false, true);
            try
            {
                utf8.GetString(bytes);
                return utf8;
            }
            catch (DecoderFallbackException)
            {
                return Encoding.Default;
            }
        }

        private static bool StartsWith(byte[] value, byte[] prefix)
        {
            if (value.Length < prefix.Length)
                return false;
            for (int i = 0; i < prefix.Length; i++)
            {
                if (value[i] != prefix[i])
                    return false;
            }
            return true;
        }

        private static string DetectNewLine(string text)
        {
            int crlf = text.IndexOf("\r\n", StringComparison.Ordinal);
            int lf = text.IndexOf('\n');
            int cr = text.IndexOf('\r');
            if (crlf >= 0 && (lf < 0 || crlf <= lf) && (cr < 0 || crlf <= cr))
                return "\r\n";
            if (lf >= 0 && (cr < 0 || lf < cr))
                return "\n";
            if (cr >= 0)
                return "\r";
            return Environment.NewLine;
        }

        private static string[] SplitLines(string text, bool endsWithNewLine)
        {
            if (text.Length == 0)
                return new string[0];
            var lines = new List<string>();
            int start = 0;
            for (int i = 0; i < text.Length; i++)
            {
                if (text[i] != '\r' && text[i] != '\n')
                    continue;
                lines.Add(text.Substring(start, i - start));
                if (text[i] == '\r' && i + 1 < text.Length && text[i + 1] == '\n')
                    i++;
                start = i + 1;
            }
            if (start < text.Length || !endsWithNewLine)
                lines.Add(text.Substring(start));
            return lines.ToArray();
        }
    }
}
