using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Mapi;
using OutlookRulesReader.Core.Objects;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "reply using <a specific template>" action (spec §8.25).</summary>
public sealed class TemplateParameter : RuleParameter
{
    public uint Reserved { get; set; }

    /// <summary>The entry ID of the message to reply with, exactly as stored. Always written back unchanged.</summary>
    public byte[] MessageEntryIdBytes { get; set; } = Array.Empty<byte>();

    /// <summary>The entry ID of the message to reply with, decoded; null if it can't be decoded.</summary>
    public EntryIdInfo? MessageEntryId
    {
        get => RawEntryID.Decode(MessageEntryIdBytes);
        set => MessageEntryIdBytes = value is null ? Array.Empty<byte>() : RawEntryID.Encode(value);
    }

    public string Name { get; set; } = string.Empty;

    public TemplateParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        MessageEntryIdBytes = RawEntryID.Read(dataStream);
        Name = Text.VersionedString.Read(dataStream, version);
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        RawEntryID.Write(dataStream, MessageEntryIdBytes);
        Text.VersionedString.Write(dataStream, Name, version);
    }
}
