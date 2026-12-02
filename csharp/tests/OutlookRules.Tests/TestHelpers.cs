using OutlookRulesReader.Core;

using Xunit;

namespace OutlookRulesReader.Tests;

public static class TestHelpers
{
    public static readonly string ResourcesPath = Path.Combine(AppContext.BaseDirectory, "Resources");

    /// <summary>Reads a sample file by its name, searching Resources recursively like Swift's Bundle.module.</summary>
    public static byte[] GetData(string name, string fileExtension = "rwz")
    {
        string path = FindResource(name, fileExtension);
        return File.ReadAllBytes(path);
    }

    public static string FindResource(string name, string fileExtension = "rwz")
    {
        return Directory.EnumerateFiles(ResourcesPath, $"{name}.{fileExtension}", SearchOption.AllDirectories)
            .First();
    }

    public static IEnumerable<(string Name, string Path)> EnumerateResources()
    {
        return Directory
            .EnumerateFiles(ResourcesPath, "*.rwz", SearchOption.AllDirectories)
            .Select(path => (Name: Path.GetFileNameWithoutExtension(path), Path: path))
            .OrderBy(entry => entry.Name, StringComparer.Ordinal);
    }

    /// <summary>Like ExportTests.summary(of:) in the Swift tests.</summary>
    public static List<string> Summary(OutlookRules file)
    {
        return file.Rules.Select(rule =>
        {
            string identifiers = string.Join(",", rule.Elements.Select(element => ((uint)element.Identifier).ToString("x")));
            return $"{rule.Name}|{rule.Enabled}|{(uint)rule.EventFlags}|{identifiers}";
        }).ToList();
    }

    public static byte[] Replace(byte[] data, byte[] pattern, byte[] replacement)
    {
        int index = IndexOf(data, pattern, 0);
        Assert.True(index >= 0, "pattern not found");
        Assert.True(IndexOf(data, pattern, index + 1) < 0, "pattern found more than once");
        var result = new byte[data.Length - pattern.Length + replacement.Length];
        Array.Copy(data, result, index);
        Array.Copy(replacement, 0, result, index, replacement.Length);
        Array.Copy(data, index + pattern.Length, result, index + replacement.Length, data.Length - index - pattern.Length);
        return result;
    }

    public static int IndexOf(byte[] data, byte[] pattern, int start)
    {
        for (int i = start; i <= data.Length - pattern.Length; i++)
        {
            bool match = true;
            for (int j = 0; j < pattern.Length && match; j++)
            {
                match = data[i + j] == pattern[j];
            }

            if (match)
            {
                return i;
            }
        }

        return -1;
    }
}
