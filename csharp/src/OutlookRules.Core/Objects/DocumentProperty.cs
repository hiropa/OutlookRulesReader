using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Mapi;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Objects;

/// <summary>
/// One document property of a "with <selected properties> of documents or forms" condition (spec §8.9).
/// </summary>
public sealed class DocumentProperty
{
    public DocumentProperty(string field, PropertyTag propTag, DocumentPropertyStringMatchType matchType, string stringValue)
    {
        Field = field;
        RawPropTag = propTag.RawValue;
        RawStringMatchType = (uint)matchType;
        StringValue = stringValue;
        RawNumberMatchType = 0;
        NumberValue1 = 0;
        NumberValue2 = 0;
        RawBoolMatchType = 0;
        RawDateMatchType = 0;
        DateValue = new OleDateTime();
    }

    public DocumentProperty(string field, PropertyTag propTag, DocumentPropertyNumberMatchType matchType, int numberValue)
    {
        Field = field;
        RawPropTag = propTag.RawValue;
        RawNumberMatchType = (uint)matchType;
        NumberValue1 = numberValue;
        NumberValue2 = numberValue;
        RawStringMatchType = 0;
        StringValue = string.Empty;
        RawBoolMatchType = 0;
        RawDateMatchType = 0;
        DateValue = new OleDateTime();
    }

    /// <summary>Creates a property that matches a yes/no property whose value is boolValue.</summary>
    public DocumentProperty(string field, PropertyTag propTag, bool boolValue)
    {
        Field = field;
        RawPropTag = propTag.RawValue;
        RawBoolMatchType = boolValue ? (uint)DocumentPropertyBoolMatchType.True : (uint)DocumentPropertyBoolMatchType.False;
        RawStringMatchType = 0;
        StringValue = string.Empty;
        RawNumberMatchType = 0;
        NumberValue1 = 0;
        NumberValue2 = 0;
        RawDateMatchType = 0;
        DateValue = new OleDateTime();
    }

    public DocumentProperty(DataStream dataStream, OutlookRulesVersion version)
    {
        Field = Text.VersionedString.Read(dataStream, version);
        RawPropTag = dataStream.ReadUInt32();
        RawStringMatchType = dataStream.ReadUInt32();
        StringValue = Text.VersionedString.Read(dataStream, version);
        RawNumberMatchType = dataStream.ReadUInt32();
        NumberValue1 = dataStream.ReadInt32();
        NumberValue2 = dataStream.ReadInt32();
        RawBoolMatchType = dataStream.ReadUInt32();
        Unknown1 = dataStream.ReadUInt32();
        RawDateMatchType = dataStream.ReadUInt32();
        DateValue = OleDateTime.Read(dataStream);
        // Match If Missing (4 bytes), from version 970102 (spec §8.9.1). Version-0 streams don't have it.
        if (version != OutlookRulesVersion.SignatureZero)
        {
            RawMatchIfMissing = dataStream.ReadUInt32();
        }
    }

    public string Field { get; set; }

    /// <summary>The MAPI property the condition tests, decoded. Setting it replaces RawPropTag. [Inferred] The meaning of the tag comes from its match with the MAPI property tags.</summary>
    public PropertyTag PropTag
    {
        get => new((ushort)(RawPropTag >> 16), (PropertyType)(RawPropTag & 0xFFFF));
        set => RawPropTag = value.RawValue;
    }

    /// <summary>The property tag as stored: the property type in the low 16 bits and the ID in the high 16 bits. Kept so that a tag the MAPI subset doesn't recognise round-trips exactly.</summary>
    public uint RawPropTag { get; set; }

    public uint RawStringMatchType { get; set; }

    public DocumentPropertyStringMatchType? StringMatchType =>
        Enum.IsDefined(typeof(DocumentPropertyStringMatchType), RawStringMatchType)
            ? (DocumentPropertyStringMatchType)RawStringMatchType : null;

    public string StringValue { get; set; }

    public uint RawNumberMatchType { get; set; }

    public DocumentPropertyNumberMatchType? NumberMatchType =>
        Enum.IsDefined(typeof(DocumentPropertyNumberMatchType), RawNumberMatchType)
            ? (DocumentPropertyNumberMatchType)RawNumberMatchType : null;

    /// <summary>The value compared with 16-bit (PT_I2) properties (spec §8.9).</summary>
    public int NumberValue1 { get; set; }

    /// <summary>The value compared with 32-bit (PT_LONG) properties (spec §8.9).</summary>
    public int NumberValue2 { get; set; }

    public uint RawBoolMatchType { get; set; }

    public DocumentPropertyBoolMatchType? BoolMatchType =>
        Enum.IsDefined(typeof(DocumentPropertyBoolMatchType), RawBoolMatchType)
            ? (DocumentPropertyBoolMatchType)RawBoolMatchType : null;

    /// <summary>Unknown. Outlook 97 defaults it to 1 and never reads it (spec §8.9).</summary>
    public uint Unknown1 { get; set; } = 1;

    public uint RawDateMatchType { get; set; }

    public DocumentPropertyDateMatchType? DateMatchType =>
        Enum.IsDefined(typeof(DocumentPropertyDateMatchType), RawDateMatchType)
            ? (DocumentPropertyDateMatchType)RawDateMatchType : null;

    public OleDateTime DateValue { get; set; }

    /// <summary>
    /// Whether a message that does not have the property is tested against the next property instead (spec §8.9.1).
    /// Outlook 98 and later test for exactly 1, so this is true only when RawMatchIfMissing is 1. Not stored in
    /// version-0 (signature zero) streams.
    /// </summary>
    public bool MatchIfMissing
    {
        get => RawMatchIfMissing == 1;
        set => RawMatchIfMissing = value ? 1u : 0u;
    }

    /// <summary>The stored MatchIfMissing value, preserved when round-tripping.</summary>
    public uint RawMatchIfMissing { get; set; }

    public uint DataSize(OutlookRulesVersion version)
    {
        var dataStream = new OutputDataStream();
        Write(dataStream, version);
        return (uint)dataStream.Count;
    }

    public void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        Text.VersionedString.Write(dataStream, Field, version);
        dataStream.WriteUInt32(RawPropTag);
        dataStream.WriteUInt32(RawStringMatchType);
        Text.VersionedString.Write(dataStream, StringValue, version);
        dataStream.WriteUInt32(RawNumberMatchType);
        dataStream.WriteInt32(NumberValue1);
        dataStream.WriteInt32(NumberValue2);
        dataStream.WriteUInt32(RawBoolMatchType);
        dataStream.WriteUInt32(Unknown1);
        dataStream.WriteUInt32(RawDateMatchType);
        DateValue.Write(dataStream);
        // Match If Missing (4 bytes), from version 970102 (spec §8.9.1). Version-0 streams don't have it.
        if (version != OutlookRulesVersion.SignatureZero)
        {
            dataStream.WriteUInt32(RawMatchIfMissing);
        }
    }
}
