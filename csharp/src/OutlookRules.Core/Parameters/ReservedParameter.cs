using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>
/// A parameter with nothing but the Reserved field. Outlook 2007 gives "from any RSS feed" (0x00F7) and its
/// exception (0x021B) a parameter kind whose class has no data of its own, so a stream may hold one of these even
/// though Outlook normally writes those elements with no parameter (spec §7.3).
/// </summary>
public sealed class ReservedParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public ReservedParameter()
    {
    }

    public ReservedParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
    }
}
