using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

public static class SolidWorksStringReferenceScanner
{
    private static readonly Regex ReferenceRegex = new Regex(
        @"(?i)([A-Za-z]:\\[^""<>|]+?\.SLD(?:PRT|ASM)|[^\\/:*?""<>|\r\n\t]+?\.SLD(?:PRT|ASM))",
        RegexOptions.Compiled);

    public static string[] FindReferences(string filePath)
    {
        var results = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
        ScanAscii(filePath, results);
        ScanUtf16Le(filePath, results);
        return new List<string>(results).ToArray();
    }

    private static void ScanAscii(string filePath, SortedSet<string> results)
    {
        using (var stream = File.OpenRead(filePath))
        {
            var current = new StringBuilder();
            int value;
            while ((value = stream.ReadByte()) >= 0)
            {
                if (value >= 32 && value <= 126)
                {
                    current.Append((char)value);
                    if (current.Length > 4096)
                    {
                        Flush(current, results);
                    }
                }
                else
                {
                    Flush(current, results);
                }
            }

            Flush(current, results);
        }
    }

    private static void ScanUtf16Le(string filePath, SortedSet<string> results)
    {
        var bytes = File.ReadAllBytes(filePath);
        var current = new StringBuilder();

        for (int i = 0; i < bytes.Length - 1; i += 2)
        {
            int value = bytes[i];
            int high = bytes[i + 1];

            if (high == 0 && value >= 32 && value <= 126)
            {
                current.Append((char)value);
                if (current.Length > 4096)
                {
                    Flush(current, results);
                }
            }
            else
            {
                Flush(current, results);
            }
        }

        Flush(current, results);
    }

    private static void Flush(StringBuilder current, SortedSet<string> results)
    {
        if (current.Length < 6)
        {
            current.Clear();
            return;
        }

        string text = current.ToString();
        foreach (Match match in ReferenceRegex.Matches(text))
        {
            results.Add(match.Groups[1].Value.Trim());
        }

        current.Clear();
    }
}
