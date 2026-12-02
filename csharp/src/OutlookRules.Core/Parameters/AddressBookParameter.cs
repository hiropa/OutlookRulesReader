using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Mapi;
using OutlookRulesReader.Core.Objects;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "sender is in <specified> Address Book" condition (spec §8.14).</summary>
public sealed class AddressBookParameter : RuleParameter
{
    public uint Reserved { get; set; }

    /// <summary>The address book's entry ID, exactly as stored. Always written back unchanged.</summary>
    public byte[] EntryIdBytes { get; set; } = Array.Empty<byte>();

    /// <summary>The address book's entry ID, decoded; null if it can't be decoded. Setting it replaces EntryIdBytes.</summary>
    public EntryIdInfo? EntryId
    {
        get => RawEntryID.Decode(EntryIdBytes);
        set => EntryIdBytes = value is null ? Array.Empty<byte>() : RawEntryID.Encode(value);
    }

    public string Name { get; set; } = string.Empty;

    public AddressBookParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        EntryIdBytes = RawEntryID.Read(dataStream);
        Name = Text.VersionedString.Read(dataStream, version);
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        RawEntryID.Write(dataStream, EntryIdBytes);
        Text.VersionedString.Write(dataStream, Name, version);
    }
}
