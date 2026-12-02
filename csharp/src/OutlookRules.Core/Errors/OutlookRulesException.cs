namespace OutlookRulesReader.Core.Errors;

/// <summary>Base exception of the rules reader.</summary>
public class OutlookRulesException : Exception
{
    public OutlookRulesException(string message)
        : base(message)
    {
    }
}

/// <summary>Thrown when a stream ends earlier than the structure being read.</summary>
public sealed class NoSpaceException : OutlookRulesException
{
    public NoSpaceException()
        : base("The stream ended before the structure being read was complete.")
    {
    }
}

/// <summary>Why a rule's elements, or a whole stream, couldn't be read (see the Swift OutlookRulesReadError).</summary>
public enum ReadErrorReason
{
    /// <summary>The class descriptor before the first rule element names a class other than CRuleElement (spec §2.5).</summary>
    UnknownRuleClass,
    /// <summary>A rule element is preceded by an object tag other than 0xFFFF or 0x8001 (spec §2.5).</summary>
    InvalidObjectTag,
    /// <summary>The CRuleElement class descriptor appears more than once, or an element refers to it before it appears (spec §2.5).</summary>
    InvalidClassDeclaration,
    /// <summary>A rule element has an identifier that no version of Outlook defines (spec §7).</summary>
    UnknownElement,
    /// <summary>A rule element that takes no parameters declares one (spec §7).</summary>
    UnexpectedParameter,
    /// <summary>A rule has no "apply this rule" (0x0190) element.</summary>
    MissingEventFlags,
    /// <summary>A rule's DataSize doesn't match the size of its elements, so the rule was misread (spec §5.1).</summary>
    DataSizeMismatch,
    /// <summary>A length, count or offset in the stream points past the data it describes.</summary>
    LengthOutOfRange,
    /// <summary>A UTF-16 string contains an unpaired surrogate.</summary>
    InvalidString,
    /// <summary>An address holds a MAPI property of a type this library can't read (spec §8.4).</summary>
    UnsupportedPropertyType,
}

/// <summary>A rules read error, carrying the details of the Swift OutlookRulesReadError case.</summary>
public sealed class OutlookRulesReadException : OutlookRulesException
{
    public OutlookRulesReadException(ReadErrorReason reason, string? ruleClass = null, ushort? tag = null,
        uint? identifier = null, RuleElementIdentifier? element = null, uint? dataSize = null,
        int? actualSize = null, ushort? propertyType = null)
        : base(Describe(reason, ruleClass, tag, identifier, element, dataSize, actualSize, propertyType))
    {
        Reason = reason;
        RuleClass = ruleClass;
        Tag = tag;
        Identifier = identifier;
        Element = element;
        DataSize = dataSize;
        ActualSize = actualSize;
        PropertyType = propertyType;
    }

    public ReadErrorReason Reason { get; }

    public string? RuleClass { get; }

    public ushort? Tag { get; }

    public uint? Identifier { get; }

    public RuleElementIdentifier? Element { get; }

    public uint? DataSize { get; }

    public int? ActualSize { get; }

    public ushort? PropertyType { get; }

    /// <summary>Compares two errors the way the Swift error enum compares for equality.</summary>
    public bool SameError(OutlookRulesReadException? other)
    {
        if (other is null || Reason != other.Reason)
        {
            return false;
        }

        return Reason switch
        {
            ReadErrorReason.UnknownRuleClass => RuleClass == other.RuleClass,
            ReadErrorReason.InvalidObjectTag => Tag == other.Tag,
            ReadErrorReason.UnknownElement => Identifier == other.Identifier,
            ReadErrorReason.UnexpectedParameter => Element == other.Element,
            ReadErrorReason.DataSizeMismatch => DataSize == other.DataSize && ActualSize == other.ActualSize,
            ReadErrorReason.UnsupportedPropertyType => PropertyType == other.PropertyType,
            _ => true,
        };
    }

    private static string Describe(ReadErrorReason reason, string? ruleClass, ushort? tag, uint? identifier,
        RuleElementIdentifier? element, uint? dataSize, int? actualSize, ushort? propertyType)
    {
        return reason switch
        {
            ReadErrorReason.UnknownRuleClass => $"Unknown rule class: {ruleClass}",
            ReadErrorReason.InvalidObjectTag => $"Invalid object tag: 0x{tag:x4}",
            ReadErrorReason.InvalidClassDeclaration => "Invalid CRuleElement class declaration.",
            ReadErrorReason.UnknownElement => $"Unknown element: 0x{identifier:x}",
            ReadErrorReason.UnexpectedParameter => $"Unexpected parameter for element: {element}",
            ReadErrorReason.MissingEventFlags => "The rule has no \"apply this rule\" element.",
            ReadErrorReason.DataSizeMismatch => $"Data size mismatch: {dataSize} != {actualSize}",
            ReadErrorReason.LengthOutOfRange => "A length, count or offset points past the data it describes.",
            ReadErrorReason.InvalidString => "A UTF-16 string contains an unpaired surrogate.",
            ReadErrorReason.UnsupportedPropertyType => $"Unsupported property type: 0x{propertyType:x4}",
            _ => reason.ToString(),
        };
    }
}
