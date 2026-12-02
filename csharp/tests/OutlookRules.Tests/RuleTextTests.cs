using OutlookRulesReader.Core;
using OutlookRulesReader.Core.Mapi;
using OutlookRulesReader.Core.Parameters;

using Xunit;

namespace OutlookRulesReader.Tests;

/// <summary>Tests for describing rules in Outlook's Rules Wizard wording, and for reading and writing files.</summary>
public class RuleTextTests
{
    [Fact]
    public void TestEveryIdentifierHasWording()
    {
        foreach (uint raw in Enumerable.Range(0, 0x301))
        {
            if (!RuleElementIdentifierInfo.TryFromRaw((uint)raw, out RuleElementIdentifier identifier))
            {
                continue;
            }

            string template = RuleText.TextTemplate(identifier);
            Assert.False(template.Length == 0, $"{identifier}");
            int stars = template.Count(c => c == '*');
            Assert.True(stars == 0 || stars == 2, $"{identifier}: {template}");
            Assert.True(
                !(RuleElementIdentifierInfo.ParameterType(identifier) is null && template.Contains('*')),
                $"{identifier} has a placeholder but no parameter");
        }
    }

    [Fact]
    public void TestRuleText()
    {
        var rule = new Rule(RuleEventFlags.AfterReceived, "Invoices", conditions: new[]
        {
            new RuleElement(RuleElementIdentifier.FromCondition, new AddressParameter(new[]
            {
                new Dictionary<ushort, object> { [(ushort)PropertyId.TagDisplayName] = "Hugh Bellamy" },
                new Dictionary<ushort, object> { [(ushort)PropertyId.TagDisplayName] = "Accounts" },
            })),
            new RuleElement(RuleElementIdentifier.SpecificWordsInSubjectCondition, new[]
            {
                (RuleParameter)new StringParameter("invoice"),
                new StringParameter("bill"),
            }),
        }, actions: new[]
        {
            new RuleElement(RuleElementIdentifier.AssignToCategoryAction, new CategoryParameter("Finance")),
            new RuleElement(RuleElementIdentifier.StopProcessingMoreRulesAction),
        }, exceptions: new[]
        {
            new RuleElement(RuleElementIdentifier.HasAttachmentException),
            new RuleElement(RuleElementIdentifier.SpecificWordsInBodyException, new StringParameter("draft")),
            new RuleElement(RuleElementIdentifier.ImportanceException, new ImportanceParameter(MessageImportance.High)),
        });

        Assert.Equal(
            "Apply this rule after the message arrives\n" +
            "from Hugh Bellamy or Accounts\n" +
            "and with 'invoice' or 'bill' in the subject\n" +
            "assign it to the Finance category\n" +
            "and stop processing more rules\n" +
            "except if it has an attachment\n" +
            "or except if the body contains 'draft'\n" +
            "or except if it is marked as High",
            rule.Text);
    }

    [Fact]
    public void TestParameterValues()
    {
        Assert.Equal(
            "with a size between 1 KB and 2 KB",
            new RuleElement(RuleElementIdentifier.SizeInSpecificRangeCondition, new SizeParameter(1, 2)).Text);
        Assert.Equal(
            "with a size of at most 5 KB",
            new RuleElement(RuleElementIdentifier.SizeInSpecificRangeCondition, new SizeParameter(0, 5)).Text);
        Assert.Equal(
            "defer delivery by 10 minutes",
            new RuleElement(RuleElementIdentifier.DeferDeliveryAction, new DeferParameter(10)).Text);
        Assert.Equal(
            "flag message with a red flag",
            new RuleElement(RuleElementIdentifier.FlagColorAction, new FlagColorParameter(6)).Text);
        Assert.Equal(
            "flag message for Follow up Tomorrow",
            new RuleElement(RuleElementIdentifier.FlagForFollowUpAction, new FlagForFollowUpParameter("Follow up", FollowUp.Tomorrow)).Text);
        Assert.Equal(
            "flag message for Reply in 3 days",
            new RuleElement(RuleElementIdentifier.FlagAction, new FlagParameter("Reply", 3)).Text);
        Assert.Equal("run a script", new RuleElement(RuleElementIdentifier.RunScriptAction).Text);

        var after = new DateTime(2020, 10, 26, 23, 59, 0, DateTimeKind.Utc);
        Assert.Equal(
            "received after 26 Oct 2020",
            new RuleElement(RuleElementIdentifier.ReceivedInSpecificDateSpanCondition, new TimeParameter(after)).Text);
    }

    [Fact]
    public void TestSampleText()
    {
        var size = new OutlookRules(TestHelpers.GetData("Outlook2007_SizeInSpecificRange_Default"));
        Assert.Equal("at least 1 and at most 2 kilobytes", size.Rules[0].Name);
        Assert.Contains("with a size between 1 KB and 2 KB", size.Rules[0].Text, StringComparison.Ordinal);

        var dates = new OutlookRules(TestHelpers.GetData("Outlook2007_ReceivedInSpecificDateSpan_Default"));
        Assert.Contains("received after 26 Oct 2020 and before 2 Feb 2021", dates.Rules[0].Text, StringComparison.Ordinal);

        var folder = new OutlookRules(TestHelpers.GetData("Outlook2007_MoveToFolder_Default"));
        Assert.Equal(
            "Apply this rule after the message arrives\n" +
            "on this computer only\n" +
            "move it to the Personal Folders folder",
            folder.Rules[0].Text);
    }
}
