using OutlookRulesReader.Core.Errors;
using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core;

/// <summary>The header of an individual rule. See spec §5.1.</summary>
public sealed class RuleHeader
{
    /// <summary>The rule's own version stamp (Outlook 2002 and later formats only). Normally the stream's stamp; a
    /// rule with an older stamp keeps that older layout inside a newer stream (spec §9.2).</summary>
    public uint? VersionStamp { get; set; }

    public string Name { get; set; } = string.Empty;

    /// <summary>Any non-zero value means enabled (spec §5.1).</summary>
    public uint RawEnabled { get; set; }

    /// <summary>1 after the rule failed while running on the client (Outlook 2000; spec §5.1).</summary>
    public uint RunError { get; set; }

    /// <summary>1 once the rule has been saved to the Exchange server's rules table (spec §5.1).</summary>
    public uint ServerRule { get; set; }

    /// <summary>Rule flags (Outlook 98 and later). See RuleFlags and spec §5.2.</summary>
    public uint? Flags { get; set; }

    /// <summary>The ID of the rule's copy on the Exchange server (Outlook 2002 and later; spec §5.1).</summary>
    public uint? ServerRuleId { get; set; }

    /// <summary>The number of bytes from the end of this field to the end of the rule (Outlook 2002 and later only).</summary>
    public uint? DataSize { get; set; }

    /// <summary>
    /// Whether NumberOfElements and the elements follow. In the Outlook 2002 and later formats, a DataSize of 0
    /// means the rule stores no element list at all, not even its count (Outlook 2003; spec §5.1).
    /// </summary>
    public bool HasElementList { get; set; } = true;

    public uint NumberOfElements { get; set; }

    public RuleHeader(string name, uint rawEnabled, uint numberOfElements, uint dataSize)
    {
        Name = name;
        RawEnabled = rawEnabled;
        DataSize = dataSize;
        NumberOfElements = numberOfElements;
    }

    /// <summary>The format the rule's contents use: the stream's, or the rule's own stamp if that is older (spec §5.1).</summary>
    public static OutlookRulesVersion ContentVersion(OutlookRulesVersion streamVersion, uint? versionStamp)
    {
        if (streamVersion < OutlookRulesVersion.Outlook2002 || versionStamp is not uint stamp)
        {
            return streamVersion;
        }

        uint stampValue = stamp & 0x00FFFFFF;
        if (stampValue < 960706)
        {
            return streamVersion;
        }

        return (OutlookRulesVersion)Math.Min((int)streamVersion, (int)RulesHeader.DetectVersion(stampValue));
    }

    /// <summary>Reads a rule header. version is the stream's version; the rule's contents use ContentVersion.</summary>
    public RuleHeader(DataStream dataStream, OutlookRulesVersion streamVersion)
    {
        if (streamVersion >= OutlookRulesVersion.Outlook2002)
        {
            // Version Stamp (4 bytes)
            VersionStamp = dataStream.ReadUInt32();
        }
        else
        {
            VersionStamp = null;
        }

        var version = ContentVersion(streamVersion, VersionStamp);

        // Name (variable)
        Name = Text.VersionedString.Read(dataStream, version);

        // Enabled (4 bytes)
        RawEnabled = dataStream.ReadUInt32();

        // Run Error (4 bytes)
        RunError = dataStream.ReadUInt32();

        // Server Rule (4 bytes)
        ServerRule = dataStream.ReadUInt32();

        // Flags (4 bytes)
        Flags = version >= OutlookRulesVersion.Outlook98 ? dataStream.ReadUInt32() : null;

        if (version >= OutlookRulesVersion.Outlook2002)
        {
            // Server Rule ID (4 bytes)
            ServerRuleId = dataStream.ReadUInt32();

            // Data Size (4 bytes)
            uint dataSize = dataStream.ReadUInt32();
            DataSize = dataSize;
            HasElementList = dataSize != 0;
        }
        else
        {
            ServerRuleId = null;
            DataSize = null;
        }

        // Number of Elements (2 or 6 bytes), absent when Data Size is 0
        NumberOfElements = HasElementList ? Text.ArchiveCount.Read(dataStream) : 0;
    }

    /// <summary>Writes the header. streamVersion is the stream's version; the rule's contents use ContentVersion.</summary>
    public void Write(OutputDataStream dataStream, OutlookRulesVersion streamVersion)
    {
        uint stamp = VersionStamp ?? RulesHeader.DefaultVersionStamp(streamVersion) ?? 0;
        if (streamVersion >= OutlookRulesVersion.Outlook2002)
        {
            dataStream.WriteUInt32(stamp);
        }

        var version = ContentVersion(streamVersion, stamp);

        // Name (variable)
        Text.VersionedString.Write(dataStream, Name, version);

        // Enabled (4 bytes)
        dataStream.WriteUInt32(RawEnabled);

        // Run Error (4 bytes)
        dataStream.WriteUInt32(RunError);

        // Server Rule (4 bytes)
        dataStream.WriteUInt32(ServerRule);

        if (version >= OutlookRulesVersion.Outlook98)
        {
            dataStream.WriteUInt32(Flags ?? 0);
        }

        if (version >= OutlookRulesVersion.Outlook2002)
        {
            dataStream.WriteUInt32(ServerRuleId ?? 0);
            dataStream.WriteUInt32(HasElementList ? DataSize ?? 0 : 0);

            if (!HasElementList)
            {
                return;
            }
        }

        Text.ArchiveCount.Write(dataStream, NumberOfElements);
    }
}

/// <summary>
/// Whether the CRuleElement class descriptor has been read or written yet in a stream, and its MFC schema number,
/// which is written back as it was read (spec §2.5).
/// </summary>
public sealed class ClassDeclaration
{
    public bool IsDeclared { get; set; }

    public uint Schema { get; set; }
}

/// <summary>The MFC CArchive object tag that precedes every rule element. See spec §2.5.</summary>
public static class ObjectTag
{
    /// <summary>wNewClassTag: a class descriptor follows.</summary>
    public const ushort NewClass = 0xFFFF;

    /// <summary>wClassTag | 1: the object's class is the first class declared in the archive.</summary>
    public const ushort FirstClass = 0x8001;

    public const string ClassName = "CRuleElement";

    /// <summary>Reads the tag, and the class descriptor if this is the first element of the stream.</summary>
    public static void Read(DataStream dataStream, ClassDeclaration classDeclared)
    {
        ushort tag = dataStream.ReadUInt16();
        switch (tag)
        {
            case NewClass:
                if (classDeclared.IsDeclared)
                {
                    throw new OutlookRulesReadException(ReadErrorReason.InvalidClassDeclaration);
                }

                classDeclared.Schema = dataStream.ReadUInt16();
                ushort classNameLength = dataStream.ReadUInt16();
                if (classNameLength > (uint)dataStream.RemainingCount)
                {
                    throw new OutlookRulesReadException(ReadErrorReason.LengthOutOfRange);
                }

                string className = ANSIEncoding.Decode(dataStream.ReadBytes(classNameLength));
                if (className != ClassName)
                {
                    throw new OutlookRulesReadException(ReadErrorReason.UnknownRuleClass, ruleClass: className);
                }

                classDeclared.IsDeclared = true;
                break;
            case FirstClass:
                if (!classDeclared.IsDeclared)
                {
                    throw new OutlookRulesReadException(ReadErrorReason.InvalidClassDeclaration);
                }

                break;
            default:
                throw new OutlookRulesReadException(ReadErrorReason.InvalidObjectTag, tag: tag);
        }
    }

    /// <summary>Writes the tag, and the class descriptor if this is the first element of the stream.</summary>
    public static void Write(OutputDataStream dataStream, ClassDeclaration classDeclared)
    {
        if (classDeclared.IsDeclared)
        {
            dataStream.WriteUInt16(FirstClass);
            return;
        }

        dataStream.WriteUInt16(NewClass);
        dataStream.WriteUInt16((ushort)classDeclared.Schema);
        dataStream.WriteUInt16((ushort)ClassName.Length);
        dataStream.WriteBytes(System.Text.Encoding.ASCII.GetBytes(ClassName));
        classDeclared.IsDeclared = true;
    }
}
