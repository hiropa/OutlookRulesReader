using OutlookRulesReader.Core.Errors;
using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core;

/// <summary>The footer at the end of a rules stream. See spec §6.</summary>
internal sealed class RulesFooter
{
    public RulesFooter()
    {
        TemplateDirectory = string.Empty;
        Timestamp = new OleDateTime();
        Unknown = 0;
        TrailingData = Array.Empty<byte>();
    }

    public RulesFooter(string templateDirectory)
    {
        TemplateDirectory = templateDirectory;
        Timestamp = new OleDateTime();
        Unknown = 0;
        TrailingData = Array.Empty<byte>();
    }

    public string TemplateDirectory { get; set; }

    /// <summary>Probably the time the rules were last saved (spec §6). Usually null.</summary>
    public OleDateTime Timestamp { get; set; }

    public uint Unknown { get; set; }

    /// <summary>Any bytes after the footer. Outlook doesn't write any, but they are kept so that the file round-trips.</summary>
    public byte[] TrailingData { get; set; }

    /// <summary>
    /// Which footer fields a stream has. Outlook 97 and later read and write each only from the version that added
    /// it: TemplateDirectory from 960723, Timestamp from 960820 and Unknown from 960925 (spec §3.4). Only the
    /// pre-release stamps of Outlook 97's own copy are older; a version-0 stream (G0s) has the whole footer, which
    /// Outlook 2003 writes, so the library keeps reading it.
    /// </summary>
    public static (bool Directory, bool Timestamp, bool Unknown) Fields(OutlookRulesVersion version, uint? versionStamp)
    {
        if (version != OutlookRulesVersion.Outlook97Profile || versionStamp is not uint stamp)
        {
            return (true, true, true);
        }

        return (stamp >= 960723, stamp >= 960820, stamp >= 960925);
    }

    public static RulesFooter Read(DataStream dataStream, OutlookRulesVersion version, uint? versionStamp = null)
    {
        var footer = new RulesFooter();
        var (directory, timestamp, unknown) = Fields(version, versionStamp);

        if (directory)
        {
            footer.TemplateDirectory = ReadTemplateDirectory(dataStream, version);
        }

        if (timestamp)
        {
            // Timestamp (12 bytes)
            footer.Timestamp = OleDateTime.Read(dataStream);
        }

        if (unknown)
        {
            // Unknown (4 bytes)
            footer.Unknown = dataStream.ReadUInt32();
        }

        // Trailing Data (variable)
        footer.TrailingData = dataStream.ReadRemainingBytes();
        return footer;
    }

    private static string ReadTemplateDirectory(DataStream dataStream, OutlookRulesVersion version)
    {
        // Template Directory Length (4 bytes). Outlook keeps this at most MAX_PATH (260), but read whatever length
        // is declared so that the fields that follow stay aligned.
        uint templateDirectoryLength = dataStream.ReadUInt32();
        if (templateDirectoryLength > (uint)dataStream.RemainingCount / (version >= OutlookRulesVersion.Outlook2002 ? 2u : 1u))
        {
            throw new OutlookRulesReadException(ReadErrorReason.LengthOutOfRange);
        }

        // Template (variable)
        if (version >= OutlookRulesVersion.Outlook2002)
        {
            return UTF16Decoding.Decode(dataStream.ReadBytes((int)templateDirectoryLength * 2));
        }

        return ANSIEncoding.Decode(dataStream.ReadBytes((int)templateDirectoryLength));
    }

    public void Write(OutputDataStream dataStream, OutlookRulesVersion version, uint? versionStamp = null)
    {
        var (directory, timestamp, unknown) = Fields(version, versionStamp);
        if (directory)
        {
            WriteTemplateDirectory(dataStream, version);
        }

        if (timestamp)
        {
            // Timestamp (12 bytes)
            Timestamp.Write(dataStream);
        }

        if (unknown)
        {
            // Unknown (4 bytes)
            dataStream.WriteUInt32(Unknown);
        }

        // Trailing Data (variable)
        dataStream.WriteBytes(TrailingData);
    }

    private void WriteTemplateDirectory(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        // The length is measured in UTF-16 code units (Outlook 2002 and above) or bytes (earlier versions).
        if (version >= OutlookRulesVersion.Outlook2002)
        {
            int length = TemplateDirectory.Length;
            var bytes = new List<byte>(TemplateDirectory.Length * 2);
            foreach (char unit in TemplateDirectory)
            {
                bytes.Add((byte)unit);
                bytes.Add((byte)((ushort)unit >> 8));
            }

            // Template Directory Length (4 bytes), then Template Directory (variable)
            dataStream.WriteUInt32((uint)length);
            dataStream.WriteBytes(bytes.ToArray());
        }
        else
        {
            byte[] bytes = ANSIEncoding.Encode(TemplateDirectory);

            // Template Directory Length (4 bytes), then Template Directory (variable)
            dataStream.WriteUInt32((uint)bytes.Length);
            dataStream.WriteBytes(bytes);
        }
    }
}
