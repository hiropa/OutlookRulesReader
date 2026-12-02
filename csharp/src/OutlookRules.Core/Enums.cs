namespace OutlookRulesReader.Core;

/// <summary>When a rule runs (spec §8.1).</summary>
[Flags]
public enum RuleEventFlags : uint
{
    None = 0,
    /// <summary>Apply this rule after the message arrives.</summary>
    AfterReceived = 0x01,
    /// <summary>Apply this rule after I send the message.</summary>
    AfterSent = 0x04,
    /// <summary>Apply this rule after the server receives the message.</summary>
    AfterServerReceived = 0x08,
}

/// <summary>The kinds of item a rule applies to (spec §8.2). "message" is the only item type Outlook defines.</summary>
[Flags]
public enum RuleItemTypes : uint
{
    None = 0,
    /// <summary>"message". The only item type Outlook defines.</summary>
    Message = 0x1,
}

/// <summary>The Rules Wizard's "Update server" option (spec §4).</summary>
public enum ServerUpdateMode : uint
{
    /// <summary>Not set. Written by Outlook 2010 and later.</summary>
    NotSet = 0,
    /// <summary>Update the server copy only when the user clicks "Update Now".</summary>
    Manually = 1,
    /// <summary>Update the server copy whenever the rules change.</summary>
    Automatically = 2,
}

/// <summary>How a document property condition compares a yes/no property (spec §8.9).</summary>
public enum DocumentPropertyBoolMatchType : uint
{
    True = 0,
    False = 1,
}

/// <summary>How a document property condition compares a date property (spec §8.9).</summary>
public enum DocumentPropertyDateMatchType : uint
{
    Before = 0,
    After = 1,
}

/// <summary>How a document property condition compares a number property (spec §8.9).</summary>
public enum DocumentPropertyNumberMatchType : uint
{
    Equals = 0,
    NotEqualTo = 1,
    IsAtMost = 2,
    IsAtLeast = 3,
    IsMoreThan = 4,
    IsLessThan = 5,
}

/// <summary>How a document property condition compares a text property (spec §8.9).</summary>
public enum DocumentPropertyStringMatchType : uint
{
    Contains = 0,
    IsExactly = 1,
    DoesNotContain = 2,
}

/// <summary>Specifies the time period for which an Outlook item is marked as a task (spec §8.27).</summary>
public enum FollowUp : uint
{
    Today = 0x00000001,
    Tomorrow = 0x00000002,
    ThisWeek = 0x00000003,
    NextWeek = 0x00000004,
    /// <summary>Accepted by Outlook 2007's follow-up action, which looks up dates for values 1–6. The name is inferred from its date rule; no sample uses it.</summary>
    ThisMonth = 0x00000005,
    /// <summary>See ThisMonth.</summary>
    NextMonth = 0x00000006,
    NoDate = 0x00000007,
    Completed = 0x0000000A,
}
