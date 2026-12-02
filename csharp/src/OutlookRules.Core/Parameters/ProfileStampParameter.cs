using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>
/// The parameter of "on this computer only" (0x00EF): the stamp of the Outlook profile the rule belongs to
/// (spec §8.17). [Inferred] The GUID identifies the profile.
/// </summary>
public sealed class ProfileStampParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public WindowsGuid Stamp { get; set; } = new(new byte[16]);

    public ProfileStampParameter(WindowsGuid stamp)
    {
        Stamp = stamp;
    }

    public ProfileStampParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        Stamp = WindowsGuid.Read(dataStream);
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        Stamp.Write(dataStream);
    }
}
