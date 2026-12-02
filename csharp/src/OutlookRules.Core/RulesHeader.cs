using OutlookRulesReader.Core.Errors;
using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core;

/// <summary>The header at the start of a rules stream. See spec §4.</summary>
internal sealed class RulesHeader
{
    public RulesHeader(OutlookRulesVersion version)
    {
        Version = version;
        VersionStamp = DefaultVersionStamp(version);
        WriterVersion = DefaultWriterVersion(version);
        Unknown1 = 0;
        Unknown2 = 0;
        Unknown3 = 0;
        ClearCategoriesRuleCreated = 0;
        ServerRulesOutOfDate = 0;
        ServerUpdateMode = 0;
        PromptToConvertInboxAssistantRules = 1;
        ConvertInboxAssistantRules = 1;
        ExtraData = Array.Empty<byte>();
        NumberOfRules = 0;
    }

    public RulesHeader(OutlookRulesVersion version, uint? versionStamp, uint? writerVersion, uint? unknown1,
        uint? unknown2, uint? unknown3, uint? clearCategoriesRuleCreated, uint? serverRulesOutOfDate,
        uint? serverUpdateMode, uint? promptToConvertInboxAssistantRules, uint? convertInboxAssistantRules,
        byte[]? extraData, uint numberOfRules)
    {
        Version = version;
        VersionStamp = versionStamp;
        WriterVersion = writerVersion;
        Unknown1 = unknown1;
        Unknown2 = unknown2;
        Unknown3 = unknown3;
        ClearCategoriesRuleCreated = clearCategoriesRuleCreated;
        ServerRulesOutOfDate = serverRulesOutOfDate;
        ServerUpdateMode = serverUpdateMode;
        PromptToConvertInboxAssistantRules = promptToConvertInboxAssistantRules;
        ConvertInboxAssistantRules = convertInboxAssistantRules;
        ExtraData = extraData;
        NumberOfRules = numberOfRules;
    }

    public OutlookRulesVersion Version { get; set; }

    /// <summary>The version stamp of the stream's format (spec §3.3). Absent in Outlook 97 exports; 0 in version-0 streams.</summary>
    public uint? VersionStamp { get; set; }

    /// <summary>Present from Outlook 2002. Bits 0-23 are the version stamp of the writing application; bits 24-31 are an index into the table of version stamps (spec §3.3).</summary>
    public uint? WriterVersion { get; set; }

    /// <summary>Unknown1–3 are always 0 in samples, but Outlook only preserves them, so any value is accepted (spec §4).</summary>
    public uint? Unknown1 { get; set; }

    public uint? Unknown2 { get; set; }

    public uint? Unknown3 { get; set; }

    /// <summary>Flags; bit 0x1 records that Outlook 2007 has created its "Clear categories on mail (recommended)" rule, so it isn't created again (spec §4). Formerly unknown4.</summary>
    public uint? ClearCategoriesRuleCreated { get; set; }

    /// <summary>1 when the copy of the rules on the Exchange server is out of date (spec §4).</summary>
    public uint? ServerRulesOutOfDate { get; set; }

    /// <summary>How the server copy is updated: 0 = not set, 1 = manually, 2 = automatically (spec §4).</summary>
    public uint? ServerUpdateMode { get; set; }

    /// <summary>1 to prompt to convert Exchange Inbox Assistant rules (spec §4).</summary>
    public uint? PromptToConvertInboxAssistantRules { get; set; }

    /// <summary>The last answer to that prompt: 1 = convert (spec §4).</summary>
    public uint? ConvertInboxAssistantRules { get; set; }

    /// <summary>Outlook 2002 and later: a byte count (the field once called Unknown9) followed by that many bytes,
    /// which Outlook 2002 only loads and saves (spec §4). Always empty in the samples. Null before Outlook 2002.</summary>
    public byte[]? ExtraData { get; set; }

    public uint NumberOfRules { get; set; }

    public static uint? DefaultVersionStamp(OutlookRulesVersion version)
    {
        return version switch
        {
            OutlookRulesVersion.Outlook2010 => 0x00140000,
            OutlookRulesVersion.Outlook2007 => 1200000,
            OutlookRulesVersion.Outlook2003 => 1100000,
            OutlookRulesVersion.Outlook2002 => 1000000,
            OutlookRulesVersion.Outlook2000 => 980413,
            OutlookRulesVersion.Outlook98 => 970812,
            OutlookRulesVersion.Outlook97Profile => 970102,
            OutlookRulesVersion.SignatureZero => 0,
            OutlookRulesVersion.Outlook97 => null,
            _ => null,
        };
    }

    private static uint? DefaultWriterVersion(OutlookRulesVersion version)
    {
        return version switch
        {
            OutlookRulesVersion.Outlook2010 or OutlookRulesVersion.Outlook2007 => 0x06140000,
            OutlookRulesVersion.Outlook2003 => 0x04140000,
            OutlookRulesVersion.Outlook2002 => 0x03140000,
            _ => null,
        };
    }

    /// <summary>
    /// Identifies the format of a stream from its first four bytes (spec §3). Version stamps are matched by range,
    /// as Outlook does, so later builds of a version are still recognised. An Outlook 97 export starts with its
    /// rule count and first rule name, so its first four bytes are either below 960706 or at least 0x01000000,
    /// never inside a stamp range.
    /// </summary>
    public static OutlookRulesVersion DetectVersion(uint versionStamp)
    {
        if (versionStamp == 0)
        {
            return OutlookRulesVersion.SignatureZero;
        }

        if (versionStamp is >= 960706 and < 970812)
        {
            return OutlookRulesVersion.Outlook97Profile;
        }

        if (versionStamp is >= 970812 and < 980413)
        {
            return OutlookRulesVersion.Outlook98;
        }

        if (versionStamp is >= 980413 and < 1000000)
        {
            return OutlookRulesVersion.Outlook2000;
        }

        if (versionStamp is >= 1000000 and < 1100000)
        {
            return OutlookRulesVersion.Outlook2002;
        }

        if (versionStamp is >= 1100000 and < 1200000)
        {
            return OutlookRulesVersion.Outlook2003;
        }

        if (versionStamp is >= 1200000 and < 0x00140000)
        {
            return OutlookRulesVersion.Outlook2007;
        }

        if (versionStamp is >= 0x00140000 and < 0x01000000)
        {
            return OutlookRulesVersion.Outlook2010;
        }

        return OutlookRulesVersion.Outlook97;
    }

    public static RulesHeader Read(DataStream dataStream, OutlookRulesVersion? knownVersion = null)
    {
        var version = knownVersion ?? DetectVersion(dataStream.PeekUInt32());

        if (version == OutlookRulesVersion.Outlook97)
        {
            // Outlook 97 streams have no header other than the number of rules.
            return new RulesHeader(version, null, null, null, null, null, null, null, null, null, null, null,
                Text.ArchiveCount.Read(dataStream));
        }

        // Version Stamp (4 bytes)
        uint? versionStamp = dataStream.ReadUInt32();

        // Writer Version (4 bytes)
        uint? writerVersion = version >= OutlookRulesVersion.Outlook2002 ? dataStream.ReadUInt32() : null;

        // Unknown1-3 (4 bytes each)
        uint unknown1 = dataStream.ReadUInt32();
        uint unknown2 = dataStream.ReadUInt32();
        uint unknown3 = dataStream.ReadUInt32();

        // Clear Categories Rule Created (4 bytes)
        uint clearCategoriesRuleCreated = dataStream.ReadUInt32();

        // Server Rules Out Of Date (4 bytes)
        uint serverRulesOutOfDate = dataStream.ReadUInt32();

        // Server Update Mode (4 bytes)
        uint serverUpdateMode = dataStream.ReadUInt32();

        // Prompt To Convert Inbox Assistant Rules (4 bytes)
        uint promptToConvertInboxAssistantRules = dataStream.ReadUInt32();

        // Convert Inbox Assistant Rules (4 bytes)
        uint convertInboxAssistantRules = dataStream.ReadUInt32();

        byte[]? extraData = null;
        if (version >= OutlookRulesVersion.Outlook2002)
        {
            // Extra Data Size (4 bytes), then Extra Data (variable)
            uint extraDataSize = dataStream.ReadUInt32();
            if (extraDataSize > (uint)dataStream.RemainingCount)
            {
                throw new OutlookRulesReadException(ReadErrorReason.LengthOutOfRange);
            }

            extraData = dataStream.ReadBytes((int)extraDataSize);
        }

        // Number of Rules (2 or 6 bytes)
        return new RulesHeader(version, versionStamp, writerVersion, unknown1, unknown2, unknown3,
            clearCategoriesRuleCreated, serverRulesOutOfDate, serverUpdateMode, promptToConvertInboxAssistantRules,
            convertInboxAssistantRules, extraData, Text.ArchiveCount.Read(dataStream));
    }

    /// <summary>
    /// Writes the header in the layout of the specified version. Fields that were read from a file of the same
    /// version are preserved; fields that are not present in this header (e.g. when converting between versions)
    /// use sensible defaults.
    /// </summary>
    public void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        RulesHeader source = version == Version
            ? this
            : new RulesHeader(version)
            {
                NumberOfRules = NumberOfRules,
            };

        if (version != Version)
        {
            // These settings mean the same in every version that has a header, so keep them when converting.
            source.ServerRulesOutOfDate = ServerRulesOutOfDate ?? source.ServerRulesOutOfDate;
            source.ServerUpdateMode = ServerUpdateMode ?? source.ServerUpdateMode;
            source.PromptToConvertInboxAssistantRules =
                PromptToConvertInboxAssistantRules ?? source.PromptToConvertInboxAssistantRules;
            source.ConvertInboxAssistantRules = ConvertInboxAssistantRules ?? source.ConvertInboxAssistantRules;
        }

        if (version != OutlookRulesVersion.Outlook97)
        {
            // Version Stamp (4 bytes)
            dataStream.WriteUInt32(source.VersionStamp ?? DefaultVersionStamp(version) ?? 0);

            if (version >= OutlookRulesVersion.Outlook2002)
            {
                // Writer Version (4 bytes)
                dataStream.WriteUInt32(source.WriterVersion ?? DefaultWriterVersion(version) ?? 0);
            }

            // Unknown1 (4 bytes)
            dataStream.WriteUInt32(source.Unknown1 ?? 0);

            // Unknown2 (4 bytes)
            dataStream.WriteUInt32(source.Unknown2 ?? 0);

            // Unknown3 (4 bytes)
            dataStream.WriteUInt32(source.Unknown3 ?? 0);

            // Clear Categories Rule Created (4 bytes)
            dataStream.WriteUInt32(source.ClearCategoriesRuleCreated ?? 0);

            // Server Rules Out Of Date (4 bytes)
            dataStream.WriteUInt32(source.ServerRulesOutOfDate ?? 0);

            // Server Update Mode (4 bytes)
            dataStream.WriteUInt32(source.ServerUpdateMode ?? 0);

            // Prompt To Convert Inbox Assistant Rules (4 bytes)
            dataStream.WriteUInt32(source.PromptToConvertInboxAssistantRules ?? 1);

            // Convert Inbox Assistant Rules (4 bytes)
            dataStream.WriteUInt32(source.ConvertInboxAssistantRules ?? 1);

            if (version >= OutlookRulesVersion.Outlook2002)
            {
                byte[] extraData = source.ExtraData ?? Array.Empty<byte>();

                // Extra Data Size (4 bytes), then Extra Data (variable)
                dataStream.WriteUInt32((uint)extraData.Length);
                dataStream.WriteBytes(extraData);
            }
        }

        // Number of Rules (2 or 6 bytes)
        Text.ArchiveCount.Write(dataStream, NumberOfRules);
    }
}
