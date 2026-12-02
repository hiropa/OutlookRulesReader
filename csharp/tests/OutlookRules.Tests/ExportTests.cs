using OutlookRulesReader.Core;
using OutlookRulesReader.Core.Errors;
using OutlookRulesReader.Core.Mapi;
using OutlookRulesReader.Core.Parameters;

using Xunit;

namespace OutlookRulesReader.Tests;

/// <summary>Byte-exact writing tests, ported from the Swift ExportTests.</summary>
public class ExportTests
{
    private static readonly OutlookRulesVersion[] WritableVersions =
    {
        OutlookRulesVersion.Outlook2010, OutlookRulesVersion.Outlook2007, OutlookRulesVersion.Outlook2003,
        OutlookRulesVersion.Outlook2002, OutlookRulesVersion.Outlook2000, OutlookRulesVersion.Outlook98,
    };

    private static List<string> Summary(OutlookRules file) => TestHelpers.Summary(file);

    [Fact]
    public void TestEmpty()
    {
        var file = new OutlookRules(new List<Rule>());
        byte[] expected =
        {
            0x00, 0x00, 0x14, 0x00, 0x00, 0x00, 0x14, 0x06, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x01, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x00, 0x00,
        };
        Assert.Equal(expected, file.GetData());
    }

    [Fact]
    public void TestEmptyRule()
    {
        var file = new OutlookRules(new[]
        {
            new Rule(RuleEventFlags.AfterReceived, "RULENAME"),
        });
        byte[] expected =
        {
            0x00, 0x00, 0x14, 0x00, 0x00, 0x00, 0x14, 0x06, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x01, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00,
            0x14, 0x00, 0x08, 0x52, 0x00, 0x55, 0x00, 0x4C, 0x00, 0x45, 0x00, 0x4E, 0x00, 0x41, 0x00, 0x4D,
            0x00, 0x45, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x36, 0x00, 0x00, 0x00, 0x02, 0x00, 0xFF, 0xFF, 0x00,
            0x00, 0x0C, 0x00, 0x43, 0x52, 0x75, 0x6C, 0x65, 0x45, 0x6C, 0x65, 0x6D, 0x65, 0x6E, 0x74, 0x90,
            0x01, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
            0x80, 0x64, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00,
            0x00, 0x00, 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x00, 0x00, 0x00, 0x00, 0x00,
        };
        Assert.Equal(1, new OutlookRules(expected).Rules.Count);
        Assert.Equal(expected, file.GetData());
    }

    [Fact]
    public void TestSentOnlyToMe()
    {
        var file = new OutlookRules(new[]
        {
            new Rule(RuleEventFlags.AfterReceived, "RULENAME", conditions: new[]
            {
                new RuleElement(RuleElementIdentifier.SentOnlyToMeCondition),
            }),
        });
        byte[] expected =
        {
            0x00, 0x00, 0x14, 0x00, 0x00, 0x00, 0x14, 0x06, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x01, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00,
            0x14, 0x00, 0x08, 0x52, 0x00, 0x55, 0x00, 0x4C, 0x00, 0x45, 0x00, 0x4E, 0x00, 0x41, 0x00, 0x4D,
            0x00, 0x45, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x40, 0x00, 0x00, 0x00, 0x03, 0x00, 0xFF, 0xFF, 0x00,
            0x00, 0x0C, 0x00, 0x43, 0x52, 0x75, 0x6C, 0x65, 0x45, 0x6C, 0x65, 0x6D, 0x65, 0x6E, 0x74, 0x90,
            0x01, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
            0x80, 0x64, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00,
            0x00, 0x01, 0x80, 0xC9, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x02,
            0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
        };
        Assert.Equal(expected, file.GetData());
    }

    [Fact]
    public void TestHasAttachment()
    {
        var file = new OutlookRules(new[]
        {
            new Rule(RuleEventFlags.AfterReceived, "RULENAME", conditions: new[]
            {
                new RuleElement(RuleElementIdentifier.HasAttachmentCondition),
            }),
        });
        byte[] expected =
        {
            0x00, 0x00, 0x14, 0x00, 0x00, 0x00, 0x14, 0x06, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x01, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00,
            0x14, 0x00, 0x08, 0x52, 0x00, 0x55, 0x00, 0x4C, 0x00, 0x45, 0x00, 0x4E, 0x00, 0x41, 0x00, 0x4D,
            0x00, 0x45, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x40, 0x00, 0x00, 0x00, 0x03, 0x00, 0xFF, 0xFF, 0x00,
            0x00, 0x0C, 0x00, 0x43, 0x52, 0x75, 0x6C, 0x65, 0x45, 0x6C, 0x65, 0x6D, 0x65, 0x6E, 0x74, 0x90,
            0x01, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
            0x80, 0x64, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00,
            0x00, 0x01, 0x80, 0xDE, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x02,
            0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
        };
        Assert.Equal(expected, file.GetData());
    }

    [Fact]
    public void TestWriteVersionSignatures()
    {
        (OutlookRulesVersion version, byte[] signature)[] signatures =
        {
            (OutlookRulesVersion.Outlook2010, new byte[] { 0x00, 0x00, 0x14, 0x00 }),
            (OutlookRulesVersion.Outlook2007, new byte[] { 0x80, 0x4F, 0x12, 0x00 }),
            (OutlookRulesVersion.Outlook2003, new byte[] { 0xE0, 0xC8, 0x10, 0x00 }),
            (OutlookRulesVersion.Outlook2002, new byte[] { 0x40, 0x42, 0x0F, 0x00 }),
            (OutlookRulesVersion.Outlook2000, new byte[] { 0xBD, 0xF5, 0x0E, 0x00 }),
            (OutlookRulesVersion.Outlook98, new byte[] { 0x3C, 0xD0, 0x0E, 0x00 }),
        };
        foreach ((var version, var signature) in signatures)
        {
            var file = new OutlookRules(new[]
            {
                new Rule(RuleEventFlags.AfterReceived, "RULENAME", conditions: new[]
                {
                    new RuleElement(RuleElementIdentifier.HasAttachmentCondition),
                }, actions: new[]
                {
                    new RuleElement(RuleElementIdentifier.AssignToCategoryAction, new CategoryParameter("Red", "Blue")),
                }),
            });
            byte[] data = file.GetData(version);
            Assert.Equal(signature, data.Take(4).ToArray());

            var reread = new OutlookRules(data);
            Assert.Equal(1, reread.Rules.Count);
            Assert.Equal("RULENAME", reread.Rules[0].Name);
            Assert.Equal(RuleEventFlags.AfterReceived, reread.Rules[0].EventFlags);
            Assert.Equal(1, reread.Rules[0].Conditions.Count);
            Assert.Equal(RuleElementIdentifier.HasAttachmentCondition, reread.Rules[0].Conditions[0].Identifier);
            Assert.Equal(1, reread.Rules[0].Actions.Count);
            Assert.Equal(RuleElementIdentifier.AssignToCategoryAction, reread.Rules[0].Actions[0].Identifier);
            Assert.Equal(
                new[] { "Red", "Blue" },
                (reread.Rules[0].Actions[0].Parameter as CategoryParameter)?.Categories ?? new List<string>());
        }
    }

    [Fact]
    public void TestWriteNoSignature()
    {
        var file = new OutlookRules(new[]
        {
            new Rule(RuleEventFlags.AfterReceived, "RULENAME", conditions: new[]
            {
                new RuleElement(RuleElementIdentifier.HasAttachmentCondition),
            }),
        });
        var reread = new OutlookRules(file.GetData(OutlookRulesVersion.Outlook97));
        Assert.Equal(1, reread.Rules.Count);
        Assert.Equal("RULENAME", reread.Rules[0].Name);
        Assert.Equal(RuleEventFlags.AfterReceived, reread.Rules[0].EventFlags);
        Assert.Equal(1, reread.Rules[0].Conditions.Count);
    }

    [Fact]
    public void TestWriteDefaultsToReadVersion()
    {
        byte[] data = TestHelpers.GetData("Outlook2007_AssignToCategory_Default");
        var file = new OutlookRules(data);
        byte[] written = file.GetData();
        Assert.Equal(data.Take(4).ToArray(), written.Take(4).ToArray());
        Assert.Equal(Summary(file), Summary(new OutlookRules(written)));
    }

    [Fact]
    public void TestNameWithCarriageReturnLineFeed()
    {
        foreach (var version in WritableVersions)
        {
            var file = new OutlookRules(new[]
            {
                new Rule(RuleEventFlags.AfterReceived, "Line1\r\nLine2"),
            });
            var reread = new OutlookRules(file.GetData(version));
            Assert.Equal("Line1\r\nLine2", reread.Rules[0].Name);
        }
    }

    [Fact]
    public void TestElementOrderIsPreserved()
    {
        var rule = new Rule(RuleEventFlags.AfterReceived, "RULENAME", conditions: new[]
        {
            new RuleElement(RuleElementIdentifier.HasAttachmentCondition),
        }, exceptions: new[]
        {
            new RuleElement(RuleElementIdentifier.HasAttachmentException),
        });
        rule.Elements.Insert(0, new RuleElement(RuleElementIdentifier.MarkAsReadAction));

        var reread = new OutlookRules(new OutlookRules(new[] { rule }).GetData());
        Assert.Equal(
            new[] { RuleElementIdentifier.MarkAsReadAction, RuleElementIdentifier.HasAttachmentCondition, RuleElementIdentifier.HasAttachmentException },
            reread.Rules[0].Elements
                .Select(element => element.Identifier)
                .Where(identifier => identifier != RuleElementIdentifier.EventFlags && identifier != RuleElementIdentifier.ItemType));
    }

    [Fact]
    public void TestRoundTripResources()
    {
        int tested = 0;
        foreach ((string name, string path) in TestHelpers.EnumerateResources())
        {
            byte[] data = File.ReadAllBytes(path);
            OutlookRules original;
            try
            {
                original = new OutlookRules(data);
            }
            catch (OutlookRulesException)
            {
                continue;
            }

            var expected = Summary(original);

            Assert.Equal(expected, Summary(new OutlookRules(original.GetData())));

            foreach (var version in WritableVersions)
            {
                var supported = new OutlookRules(original.Rules.Where(rule => rule.IsSupported(version)).ToList());
                Assert.Equal(
                    Summary(supported),
                    Summary(new OutlookRules(original.GetData(version))));
            }

            tested++;
        }

        Assert.True(tested > 200, $"Only round tripped {tested} files");
    }

    [Fact]
    public void TestWriteAddressParameter()
    {
        var values = new List<IDictionary<ushort, object>>
        {
            new Dictionary<ushort, object>
            {
                [(ushort)PropertyId.TagDisplayName] = "First Last",
                [(ushort)PropertyId.TagRecipientType] = 1u,
                [(ushort)PropertyId.TagAddressType] = "SMTP",
                [(ushort)PropertyId.TagEmailAddress] = "first@example.com",
            },
        };
        var rule = new Rule(RuleEventFlags.AfterReceived, "Address", conditions: new[]
        {
            new RuleElement(RuleElementIdentifier.FromCondition, new AddressParameter(values)),
        });
        var reread = new OutlookRules(new OutlookRules(new[] { rule }).GetData());
        var address = (AddressParameter)reread.Rules[0].Conditions[0].Parameter!;
        Assert.Single(address.Recipients);
        Assert.Equal("First Last", address.Recipients[0].DisplayName);
        Assert.Equal("SMTP", address.Recipients[0].AddressType);
        Assert.Equal("first@example.com", address.Recipients[0].EmailAddress);
        Assert.Equal(1u, address.Recipients[0].RecipientType);
    }
}
