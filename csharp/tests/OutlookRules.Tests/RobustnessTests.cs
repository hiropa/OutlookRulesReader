using OutlookRulesReader.Core;
using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Errors;
using OutlookRulesReader.Core.Errors;
using OutlookRulesReader.Core.Mapi;
using OutlookRulesReader.Core.Objects;
using OutlookRulesReader.Core.Parameters;
using OutlookRulesReader.Core.Text;

using Xunit;

namespace OutlookRulesReader.Tests;

/// <summary>Regression tests for malformed input, ANSI strings, dates and writing to older formats.</summary>
public class RobustnessTests
{
    [Fact]
    public void TestAnsiStringsUseWindows1252()
    {
        string name = "Caf\u00e9 \u20ac\u201cx\u201d";
        foreach (var version in new[] { OutlookRulesVersion.Outlook98, OutlookRulesVersion.Outlook2000 })
        {
            byte[] data = new OutlookRules(new[]
            {
                new Rule(RuleEventFlags.AfterReceived, name),
            }).GetData(version);
            Assert.True(TestHelpers.IndexOf(
                data, new byte[] { 0x43, 0x61, 0x66, 0xE9, 0x20, 0x80, 0x93, 0x78, 0x94 }, 0) >= 0);

            var reread = new OutlookRules(data);
            Assert.Equal(name, reread.Rules[0].Name);
            Assert.Equal(data, reread.GetData());
        }
    }

    [Fact]
    public void TestEveryAnsiByteRoundTrips()
    {
        string placeholder = new string('a', 255);
        byte[] data = new OutlookRules(new[]
        {
            new Rule(RuleEventFlags.AfterReceived, placeholder),
        }).GetData(OutlookRulesVersion.Outlook2000);
        int range = TestHelpers.IndexOf(data, new byte[255].Select(_ => (byte)0x61).ToArray(), 0);
        Assert.True(range >= 0);
        data = data[..range]
            .Concat(Enumerable.Range(1, 255).Select(i => (byte)i))
            .Concat(data[(range + 255)..])
            .ToArray();

        var file = new OutlookRules(data);
        Assert.Equal(255, file.Rules[0].StoredName.Length);
        Assert.Equal(data, file.GetData());
    }

    [Fact]
    public void TestCharactersOutsideWindows1252AreWrittenAsQuestionMarks()
    {
        byte[] data = new OutlookRules(new[]
        {
            new Rule(RuleEventFlags.AfterReceived, "a\u4e2db"),
        }).GetData(OutlookRulesVersion.Outlook2000);
        Assert.Equal("a?b", new OutlookRules(data).Rules[0].Name);
    }

    [Fact]
    public void TestUnusualValuesRoundTripExactly()
    {
        var rule = new Rule(RuleEventFlags.AfterReceived, "R", conditions: new[]
        {
            new RuleElement(RuleElementIdentifier.FromCondition, new AddressParameter(new[]
            {
                new Dictionary<ushort, object> { [(ushort)PropertyId.TagDisplayName] = "A" },
            })),
        });
        byte[] data = new OutlookRules(new[] { rule }).GetData(OutlookRulesVersion.Outlook2010);
        data = TestHelpers.Replace(
            data,
            new byte[] { 0x01, 0x52, 0x00, 0x01, 0x00, 0x00, 0x00 },
            new byte[] { 0x01, 0x52, 0x00, 0x05, 0x00, 0x00, 0x00 });
        data = TestHelpers.Replace(
            data,
            new byte[] { 0xFF, 0xFF, 0x00, 0x00, 0x0C, 0x00 },
            new byte[] { 0xFF, 0xFF, 0x07, 0x00, 0x0C, 0x00 });

        var file = new OutlookRules(data);
        Assert.True(file.Rules[0].Enabled);
        Assert.Equal(data, file.GetData());

        file.Rules[0].Enabled = true;
        Assert.Equal(data, file.GetData());
        file.Rules[0].Enabled = false;
        Assert.False(new OutlookRules(file.GetData()).Rules[0].Enabled);

        var address = new AddressParameter(new List<IDictionary<ushort, object>>(), matchAny: true)
        {
            RawMatchAny = 0xFF,
        };
        Assert.True(address.MatchAny);
        address.MatchAny = true;
        Assert.Equal(0xFFu, address.RawMatchAny);
    }

    [Fact]
    public void TestOutlook97TrailingDataIsKept()
    {
        byte[] data = TestHelpers.GetData("Outlook97_Delete").Concat(new byte[] { 0xAA, 0xBB }).ToArray();
        Assert.Equal(data, new OutlookRules(data).GetData());
    }

    [Fact]
    public void TestSingleByteCorruptionNeverCrashes()
    {
        string[] names =
        {
            "Outlook2007_Forward_Default", "Outlook2000_Print_98", "Outlook98_ReceivedInSpecificDateSpan",
            "Outlook2003All",
            "Outlook2007_MoveToFolder_Default", "Outlook98_MoveToFolder", "Outlook2007_SenderInAddressBook_Default",
        };
        foreach (string name in names)
        {
            byte[] original = TestHelpers.GetData(name);
            for (int index = 0; index < original.Length; index++)
            {
                foreach (byte b in new byte[] { 0x00, 0x7F, 0xFF })
                {
                    byte[] data = (byte[])original.Clone();
                    data[index] = b;
                    OutlookRules? file = null;
                    try
                    {
                        file = new OutlookRules(data);
                    }
                    catch (OutlookRulesException)
                    {
                    }

                    if (file is null)
                    {
                        continue;
                    }

                    Assert.True(
                        OutlookRules.EqualsData(file, new OutlookRules(file.GetData())),
                        $"{name} byte {index} = {b}");
                    _ = file.Rules.Select(rule => rule.Text).ToList();
                    DecodeEntryIds(file);
                }
            }
        }
    }

    private static void DecodeEntryIds(OutlookRules file)
    {
        foreach (var parameter in file.Rules.SelectMany(rule => rule.Elements).SelectMany(element => element.Parameters))
        {
            switch (parameter)
            {
                case FolderParameter folder:
                    _ = folder.FolderEntryId;
                    _ = folder.StoreEntryId;
                    break;
                case TemplateParameter template:
                    _ = template.MessageEntryId;
                    break;
                case AddressBookParameter addressBook:
                    _ = addressBook.EntryId;
                    break;
            }
        }
    }

    [Fact]
    public void TestTruncatedFilesThrow()
    {
        byte[] original = TestHelpers.GetData("Outlook2007_Forward_Default");
        for (int count = 0; count < original.Length - 16; count += 7)
        {
            Assert.ThrowsAny<OutlookRulesException>(
                () => _ = new OutlookRules(original.Take(count).ToArray()));
        }
    }

    [Fact]
    public void TestTrailingDataIsKept()
    {
        byte[] data = TestHelpers.GetData("Outlook2007_Forward_Default").Concat(new byte[] { 0x01, 0x02, 0x03 }).ToArray();
        Assert.Equal(data, new OutlookRules(data).GetData());
    }

    [Fact]
    public void TestRuleDataSizeMismatchThrows()
    {
        byte[] data = new OutlookRules(new[] { new Rule(RuleEventFlags.AfterReceived, "R") })
            .GetData(OutlookRulesVersion.Outlook2010);
        _ = new OutlookRules(data);

        int dataSizeOffset = 46 + 4 + 3 + 20;
        data[dataSizeOffset] += 1;
        var error = ReadError(data);
        Assert.NotNull(error);
        Assert.Equal(ReadErrorReason.DataSizeMismatch, error!.Reason);
        Assert.Equal(55u, error.DataSize);
        Assert.Equal(54, error.ActualSize);
    }

    private static OutlookRulesReadException? ReadError(byte[] data)
    {
        try
        {
            _ = new OutlookRules(data);
            return null;
        }
        catch (OutlookRulesReadException error)
        {
            return error;
        }
    }

    [Fact]
    public void TestSpecificErrors()
    {
        byte[] delete2000 = new OutlookRules(new[]
        {
            new Rule(RuleEventFlags.AfterReceived, "R", actions: new[]
            {
                new RuleElement(RuleElementIdentifier.DeleteAction),
            }),
        }).GetData(OutlookRulesVersion.Outlook2000);
        Assert.Null(ReadError(delete2000));

        byte[] unknown = TestHelpers.Replace(
            delete2000,
            new byte[] { 0x01, 0x80, 0x2D, 0x01, 0x00, 0x00 },
            new byte[] { 0x01, 0x80, 0xFF, 0x0F, 0x00, 0x00 });
        var unknownError = ReadError(unknown);
        Assert.NotNull(unknownError);
        Assert.Equal(ReadErrorReason.UnknownElement, unknownError!.Reason);
        Assert.Equal(0x0FFFu, unknownError.Identifier);

        byte[] parameter = TestHelpers.Replace(
            delete2000,
            new byte[] { 0x2D, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00 },
            new byte[] { 0x2D, 0x01, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00 });
        var parameterError = ReadError(parameter);
        Assert.NotNull(parameterError);
        Assert.Equal(ReadErrorReason.UnexpectedParameter, parameterError!.Reason);
        Assert.Equal(RuleElementIdentifier.DeleteAction, parameterError.Element);

        byte[] delete = new OutlookRules(new[]
        {
            new Rule(RuleEventFlags.AfterReceived, "R", actions: new[]
            {
                new RuleElement(RuleElementIdentifier.DeleteAction),
            }),
        }).GetData(OutlookRulesVersion.Outlook2010);

        byte[] surrogate = TestHelpers.Replace(
            delete,
            new byte[] { 0x01, 0x52, 0x00 },
            new byte[] { 0x01, 0x00, 0xD8 });
        var surrogateError = ReadError(surrogate);
        Assert.NotNull(surrogateError);
        Assert.Equal(ReadErrorReason.InvalidString, surrogateError!.Reason);

        byte[] twice = new OutlookRules(new[]
        {
            new Rule(RuleEventFlags.AfterReceived, "R"),
        }).GetData(OutlookRulesVersion.Outlook2010);
        byte[] declaration = new byte[] { 0xFF, 0xFF, 0x00, 0x00, 0x0C, 0x00 }
            .Concat(System.Text.Encoding.ASCII.GetBytes("CRuleElement")).ToArray();
        byte[] redeclared = TestHelpers.Replace(twice, new byte[] { 0x01, 0x80 }, declaration);
        var redeclaredError = ReadError(redeclared);
        Assert.NotNull(redeclaredError);
        Assert.Equal(ReadErrorReason.InvalidClassDeclaration, redeclaredError!.Reason);
    }

    [Fact]
    public void TestRuleWithUnknownElementIsKept()
    {
        byte[] original = new OutlookRules(new[]
        {
            new Rule(RuleEventFlags.AfterReceived, "Future", actions: new[]
            {
                new RuleElement(RuleElementIdentifier.DeleteAction),
            }),
            new Rule(RuleEventFlags.AfterSent, "Known", actions: new[]
            {
                new RuleElement(RuleElementIdentifier.MarkAsReadAction),
            }),
        }).GetData(OutlookRulesVersion.Outlook2010);
        byte[] data = TestHelpers.Replace(
            original,
            new byte[] { 0x01, 0x80, 0x2D, 0x01, 0x00, 0x00 },
            new byte[] { 0x01, 0x80, 0xFF, 0x0F, 0x00, 0x00 });

        var file = new OutlookRules(data);
        Assert.Equal(2, file.Rules.Count);
        Assert.Equal("Future", file.Rules[0].Name);
        Assert.NotNull(file.Rules[0].UnparsedReason);
        Assert.Equal(ReadErrorReason.UnknownElement, file.Rules[0].UnparsedReason!.Reason);
        Assert.Equal(0x0FFFu, file.Rules[0].UnparsedReason!.Identifier);
        Assert.Empty(file.Rules[0].Elements);
        Assert.Equal(RuleEventFlags.AfterReceived, file.Rules[0].EventFlags);
        Assert.Null(file.Rules[1].UnparsedReason);
        Assert.Equal(new[] { RuleElementIdentifier.MarkAsReadAction }, file.Rules[1].Actions.Select(e => e.Identifier));
        Assert.Equal(data, file.GetData());

        file.Rules.Reverse();
        var reordered = new OutlookRules(file.GetData());
        Assert.Equal(new[] { "Known", "Future" }, reordered.Rules.Select(rule => rule.Name));
        Assert.Equal(ReadErrorReason.UnknownElement, reordered.Rules[1].UnparsedReason!.Reason);
        Assert.Equal(file.GetData(), reordered.GetData());

        Assert.Equal(new[] { "Future" }, file.UnsupportedRules(OutlookRulesVersion.Outlook2007).Select(rule => rule.Name));
        Assert.Equal(
            new[] { "Known" },
            new OutlookRules(file.GetData(OutlookRulesVersion.Outlook2007)).Rules.Select(rule => rule.Name));

        file.Rules[1].Elements = new List<RuleElement> { new RuleElement(RuleElementIdentifier.DeleteAction) };
        var replaced = new OutlookRules(file.GetData());
        Assert.Null(replaced.Rules[1].UnparsedReason);
        Assert.Equal(new[] { RuleElementIdentifier.DeleteAction }, replaced.Rules[1].Actions.Select(e => e.Identifier));
    }

    [Fact]
    public void TestParameterTypes()
    {
        Assert.Equal(typeof(AddressParameter), RuleElementIdentifierInfo.ParameterType(RuleElementIdentifier.FromCondition));
        Assert.Equal(
            typeof(RetentionPolicyParameter),
            RuleElementIdentifierInfo.ParameterType(RuleElementIdentifier.ApplyRetentionPolicyAction));
        Assert.Null(RuleElementIdentifierInfo.ParameterType(RuleElementIdentifier.DeleteAction));
        Assert.Null(RuleElementIdentifierInfo.ParameterType(RuleElementIdentifier.HasAttachmentException));
    }

    [Fact]
    public void TestEquality()
    {
        byte[] data = TestHelpers.GetData("Outlook2003All");
        var first = new OutlookRules(data);
        var second = new OutlookRules(data);
        Assert.True(OutlookRules.EqualsData(first, second));

        first.Rules[0].Enabled = !first.Rules[0].Enabled;
        Assert.False(OutlookRules.EqualsData(first, second));

        var element = first.Rules[0].Conditions[0];
        var copy = new RuleElement(element.Identifier, element.Parameters.ToArray());
        Assert.True(RuleElement.EqualsElements(element, copy));
        copy.Parameters.Add(new StringParameter("x"));
        Assert.False(RuleElement.EqualsElements(element, copy));
    }

    [Fact]
    public void TestRecipients()
    {
        var file = new OutlookRules(TestHelpers.GetData("Outlook2003All"));
        var from = (AddressParameter?)file.Rules[0].Conditions
            .FirstOrDefault(element => element.Identifier == RuleElementIdentifier.FromCondition)?.Parameter;
        Assert.NotNull(from);
        Assert.Equal(1, from!.Recipients.Count);
        Assert.Equal("SMTP", from.Recipients[0].AddressType);
        Assert.Equal(1u, from.Recipients[0].RecipientType);
        Assert.NotNull(from.Recipients[0].DisplayName);
        Assert.NotNull(from.Recipients[0].EmailAddress);
        Assert.NotNull(from.Recipients[0].EntryId);
        Assert.StartsWith("AddressParameter(", from.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public void TestDebugDescription()
    {
        var rule = new Rule(RuleEventFlags.AfterReceived, "Tidy", enabled: false, conditions: new[]
        {
            new RuleElement(RuleElementIdentifier.SpecificWordsInSubjectCondition, new StringParameter("invoice")),
        }, actions: new[]
        {
            new RuleElement(RuleElementIdentifier.DeleteAction),
        });
        Assert.Equal(
            "Rule \"Tidy\", disabled\n" +
            "  Conditions:\n" +
            "    SpecificWordsInSubjectCondition: StringParameter(reserved: 0, value: \"invoice\")\n" +
            "  Actions:\n" +
            "    DeleteAction",
            rule.DebugDescription);
    }

    [Fact]
    public void TestArchiveCount()
    {
        foreach ((uint count, int size) in new[] { (0u, 2), (0xFFFEu, 2), (0xFFFFu, 6), (70_000u, 6) })
        {
            var output = new OutputDataStream();
            ArchiveCount.Write(output, count);
            Assert.Equal(size, output.Count);

            var input = new DataStream(output.Data);
            Assert.Equal(count, ArchiveCount.Read(input));
        }
    }

    [Fact]
    public void TestMoreThan65535Rules()
    {
        var rules = Enumerable.Range(0, 65_536).Select(i => new Rule(RuleEventFlags.AfterReceived, $"{i}")).ToList();
        byte[] data = new OutlookRules(rules).GetData(OutlookRulesVersion.Outlook2010);
        var reread = new OutlookRules(data);
        Assert.Equal(65_536, reread.Rules.Count);
        Assert.Equal("65535", reread.Rules.Last()?.Name);
    }

    [Fact]
    public void TestUnknownEnumValuesAreNil()
    {
        var importance = new ImportanceParameter(MessageImportance.High) { RawImportance = 99 };
        Assert.Null(importance.Importance);
        importance.Importance = null;
        Assert.Equal(99u, importance.RawImportance);
        importance.Importance = MessageImportance.Low;
        Assert.Equal(MessageImportance.Low, importance.Importance);

        var sensitivity = new SensitivityParameter(MessageSensitivity.Personal) { RawSensitivity = 99 };
        Assert.Null(sensitivity.Sensitivity);

        var followUp = new FlagForFollowUpParameter("Follow up", FollowUp.Today) { RawFollowUp = 99 };
        Assert.Null(followUp.FollowUp);

        var date = new OleDateTime();
        Assert.Equal(OleDateTimeStatus.Null, date.Status);
        date.RawStatus = 1;
        Assert.Equal(OleDateTimeStatus.Invalid, date.Status);
        date.RawStatus = 7;
        Assert.Null(date.Status);

        var stream = new DataStream(new byte[] { 0x0B, 0x00, 0x00, 0x80 });
        var property = new DocumentProperty("Field", PropertyTag.Read(stream), false);
        Assert.Equal(DocumentPropertyBoolMatchType.False, property.BoolMatchType);
        property.RawStringMatchType = 99;
        Assert.Null(property.StringMatchType);
    }

    [Fact]
    public void TestOleDatesRoundToTheNearestSecond()
    {
        Assert.Equal(
            new DateTime(2021, 2, 4, 17, 6, 0, DateTimeKind.Utc),
            new OleDateTime(44231.712500000001).Date);

        Assert.Equal(
            new DateTime(1899, 12, 29, 6, 0, 0, DateTimeKind.Utc),
            new OleDateTime(-1.25).Date);

        foreach (double timestamp in new[] { 0.0, 1.5, 44231.7125, -1.25, -2.75 })
        {
            Assert.Equal(timestamp, OleDateTime.ToOleTimestamp(new OleDateTime(timestamp).Date), 9);
        }
    }

    [Fact]
    public void TestElementMinimumVersions()
    {
        Assert.Equal(OutlookRulesVersion.Outlook97, RuleElementIdentifierInfo.MinimumVersion(RuleElementIdentifier.DeleteAction));
        Assert.Equal(OutlookRulesVersion.Outlook98, RuleElementIdentifierInfo.MinimumVersion(RuleElementIdentifier.JunkCondition));
        Assert.Equal(
            OutlookRulesVersion.Outlook2000,
            RuleElementIdentifierInfo.MinimumVersion(RuleElementIdentifier.ThroughSpecifiedAccountCondition));
        Assert.Equal(OutlookRulesVersion.Outlook2002, RuleElementIdentifierInfo.MinimumVersion(RuleElementIdentifier.RunScriptAction));
        Assert.Equal(
            OutlookRulesVersion.Outlook2007,
            RuleElementIdentifierInfo.MinimumVersion(RuleElementIdentifier.FlagForFollowUpAction));
        Assert.Equal(
            OutlookRulesVersion.Outlook2007,
            RuleElementIdentifierInfo.MinimumVersion(RuleElementIdentifier.FromAnyRSSFeedException));
        Assert.Equal(
            OutlookRulesVersion.Outlook2010,
            RuleElementIdentifierInfo.MinimumVersion(RuleElementIdentifier.ApplyRetentionPolicyAction));

        Assert.False(RuleElementIdentifierInfo.IsSupported(RuleElementIdentifier.JunkCondition, OutlookRulesVersion.Outlook97));
        Assert.True(RuleElementIdentifierInfo.IsSupported(RuleElementIdentifier.JunkCondition, OutlookRulesVersion.SignatureZero));
        Assert.False(RuleElementIdentifierInfo.IsSupported(
            RuleElementIdentifier.RelevanceInSpecificRangeCondition, OutlookRulesVersion.SignatureZero));
        Assert.True(RuleElementIdentifierInfo.IsSupported(RuleElementIdentifier.HiddenServerReplyAction, OutlookRulesVersion.Outlook2007));
        Assert.False(RuleElementIdentifierInfo.IsSupported(RuleElementIdentifier.HiddenServerReplyAction, OutlookRulesVersion.Outlook2010));
    }

    [Fact]
    public void TestWritingToOlderFormatsLeavesOutUnsupportedRules()
    {
        var file = new OutlookRules(new[]
        {
            new Rule(RuleEventFlags.AfterReceived, "Script", actions: new[]
            {
                new RuleElement(RuleElementIdentifier.RunScriptAction, new ScriptParameter("Project1.Module1.Run", "Run")),
            }),
            new Rule(RuleEventFlags.AfterReceived, "Delete", actions: new[]
            {
                new RuleElement(RuleElementIdentifier.DeleteAction),
            }),
        });

        Assert.Equal(new[] { "Script" }, file.UnsupportedRules(OutlookRulesVersion.Outlook2000).Select(rule => rule.Name));
        Assert.Equal(
            new[] { "Delete" },
            new OutlookRules(file.GetData(OutlookRulesVersion.Outlook2000)).Rules.Select(rule => rule.Name));
        Assert.Equal(new List<string>(), file.UnsupportedRules(OutlookRulesVersion.Outlook2002).Select(rule => rule.Name).ToList());
        Assert.Equal(
            new[] { "Script", "Delete" },
            new OutlookRules(file.GetData(OutlookRulesVersion.Outlook2002)).Rules.Select(rule => rule.Name));
    }

    [Fact]
    public void TestRulesAreMutable()
    {
        var file = new OutlookRules(TestHelpers.GetData("Outlook2007_Forward_Default"))
        {
            TemplateDirectory = "C:\\Templates",
        };
        file.Rules.Add(new Rule(RuleEventFlags.AfterReceived, "Added", actions: new[]
        {
            new RuleElement(RuleElementIdentifier.DeleteAction),
        }));

        var reread = new OutlookRules(file.GetData());
        Assert.Equal(file.Rules.Count, reread.Rules.Count);
        Assert.Equal("Added", reread.Rules.Last()?.Name);
        Assert.Equal("C:\\Templates", reread.TemplateDirectory);
    }

    [Fact]
    public void TestTimeParameterInitializer()
    {
        DateTime after = DateTimeOffset.FromUnixTimeSeconds(1_600_000_000).UtcDateTime;
        var rule = new Rule(RuleEventFlags.AfterReceived, "Dates", conditions: new[]
        {
            new RuleElement(RuleElementIdentifier.ReceivedInSpecificDateSpanCondition, new TimeParameter(after)),
        });
        var reread = new OutlookRules(new OutlookRules(new[] { rule }).GetData());
        var parameter = (TimeParameter)reread.Rules[0].Conditions[0].Parameter!;
        Assert.True(parameter.HasAfter);
        Assert.Equal(after, parameter.After.Date);
        Assert.False(parameter.HasBefore);
    }
}
