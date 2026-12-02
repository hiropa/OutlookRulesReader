using OutlookRulesReader.Core;
using Xunit.Abstractions;

using Xunit;

namespace OutlookRulesReader.Tests;

/// <summary>
/// Every sample file is read, written back in its own format and byte-compared, and written in every other
/// format, where only rules the format can't store are left out (spec section 9.4).
/// </summary>
public class RoundTripTests
{
    private static readonly OutlookRulesVersion[] WritableVersions =
    {
        OutlookRulesVersion.Outlook2010, OutlookRulesVersion.Outlook2007, OutlookRulesVersion.Outlook2003,
        OutlookRulesVersion.Outlook2002, OutlookRulesVersion.Outlook2000, OutlookRulesVersion.Outlook98,
    };

    private readonly ITestOutputHelper output;

    public RoundTripTests(ITestOutputHelper output)
    {
        this.output = output;
    }

    public static IEnumerable<object[]> Resources()
    {
        return TestHelpers.EnumerateResources().Select(entry => new object[] { entry.Name, entry.Path });
    }

    [Theory]
    [MemberData(nameof(Resources))]
    public void TestRoundTrip(string name, string path)
    {
        byte[] data = File.ReadAllBytes(path);
        var rules = new OutlookRules(data);

        byte[] rewritten = rules.GetData();
        output.WriteLine(
            $"{name}: {data.Length} bytes, {rules.Rules.Count} rules, version {rules.Rules.FirstOrDefault()?.SourceVersion?.ToString() ?? "?"}");
        Assert.Equal(data, rewritten);

        var reread = new OutlookRules(rewritten);
        Assert.Equal(TestHelpers.Summary(rules), TestHelpers.Summary(reread));

        var failures = new List<string>();
        foreach (var version in WritableVersions)
        {
            byte[] converted = rules.GetData(version);
            var convertedFile = new OutlookRules(converted);
            var expected = rules.Rules.Where(rule => rule.IsSupported(version)).ToList();
            if (!expected.Select(rule => rule.Name).SequenceEqual(convertedFile.Rules.Select(rule => rule.Name)))
            {
                failures.Add(
                    $"{version}: expected [{string.Join(", ", expected.Select(r => r.Name))}] " +
                    $"got [{string.Join(", ", convertedFile.Rules.Select(r => r.Name))}]");
                continue;
            }

            var rereadConverted = new OutlookRules(convertedFile.GetData());
            Assert.Equal(TestHelpers.Summary(convertedFile), TestHelpers.Summary(rereadConverted));
        }

        Assert.True(failures.Count == 0, $"{name}: " + string.Join("; ", failures));
    }

    [Fact]
    public void TestAllResourcesTested()
    {
        int count = TestHelpers.EnumerateResources().Count();
        Assert.True(count > 200, $"Only {count} resources");
        output.WriteLine($"{count} sample files round trip byte-exactly");
    }

    [Fact]
    public void TestFileWriteReadBack()
    {
        byte[] original = TestHelpers.GetData("Outlook2003All");
        string directory = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName());
        Directory.CreateDirectory(directory);
        try
        {
            string input = Path.Combine(directory, "in.rwz");
            File.WriteAllBytes(input, original);
            var rules = new OutlookRules(File.ReadAllBytes(input));

            string output = Path.Combine(directory, "out.rwz");
            rules.Write(output);
            Assert.Equal(original, File.ReadAllBytes(output));

            rules.Write(output, OutlookRulesVersion.Outlook2000);
            Assert.Equal(rules.GetData(OutlookRulesVersion.Outlook2000), File.ReadAllBytes(output));
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }
}
