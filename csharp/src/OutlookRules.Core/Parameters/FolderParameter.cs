using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Mapi;
using OutlookRulesReader.Core.Objects;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The folder of a "move it to the <specified> folder" action (spec §8.19).</summary>
public sealed class FolderParameter : RuleParameter
{
    public uint Reserved { get; set; }

    /// <summary>The folder's entry ID, exactly as stored. Always written back unchanged.</summary>
    public byte[] FolderEntryIdBytes { get; set; } = Array.Empty<byte>();

    /// <summary>The folder's entry ID, decoded; null if it can't be decoded. Setting it replaces FolderEntryIdBytes.</summary>
    public EntryIdInfo? FolderEntryId
    {
        get => RawEntryID.Decode(FolderEntryIdBytes);
        set => FolderEntryIdBytes = value is null ? Array.Empty<byte>() : RawEntryID.Encode(value);
    }

    /// <summary>The entry ID of the store that holds the folder, exactly as stored. Always written back unchanged.</summary>
    public byte[] StoreEntryIdBytes { get; set; } = Array.Empty<byte>();

    /// <summary>The entry ID of the store that holds the folder, decoded; null if it can't be decoded.</summary>
    public EntryIdInfo? StoreEntryId
    {
        get => RawEntryID.Decode(StoreEntryIdBytes);
        set => StoreEntryIdBytes = value is null ? Array.Empty<byte>() : RawEntryID.Encode(value);
    }

    public string FolderName { get; set; } = string.Empty;

    /// <summary>
    /// The stored value of SecondaryStore, or null in formats without it. Any non-zero value means true; it is kept
    /// so that the file round-trips exactly.
    /// </summary>
    public uint? RawSecondaryStore { get; set; } = 0;

    public bool? SecondaryStore
    {
        get => RawSecondaryStore.HasValue ? RawSecondaryStore.Value != 0 : null;
        set
        {
            if (value != SecondaryStore)
            {
                RawSecondaryStore = value.HasValue ? (value.Value ? 1u : 0u) : null;
            }
        }
    }

    public FolderParameter(byte[] folderEntryIdBytes, byte[] storeEntryIdBytes, string folderName)
    {
        FolderEntryIdBytes = folderEntryIdBytes;
        StoreEntryIdBytes = storeEntryIdBytes;
        FolderName = folderName;
    }

    public FolderParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        FolderEntryIdBytes = RawEntryID.Read(dataStream);
        StoreEntryIdBytes = RawEntryID.Read(dataStream);
        FolderName = Text.VersionedString.Read(dataStream, version);
        RawSecondaryStore = HasSecondaryStore(version) ? dataStream.ReadUInt32() : null;
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        RawEntryID.Write(dataStream, FolderEntryIdBytes);
        RawEntryID.Write(dataStream, StoreEntryIdBytes);
        Text.VersionedString.Write(dataStream, FolderName, version);
        if (HasSecondaryStore(version))
        {
            dataStream.WriteUInt32(RawSecondaryStore ?? 0);
        }
    }

    /// <summary>
    /// The secondary-store field was added in version 970718 (spec §8.19), so Outlook 97's formats and the
    /// version-0 format (signature zero) don't have it.
    /// </summary>
    public static bool HasSecondaryStore(OutlookRulesVersion version)
    {
        return version != OutlookRulesVersion.Outlook97
            && version != OutlookRulesVersion.Outlook97Profile
            && version != OutlookRulesVersion.SignatureZero;
    }
}
