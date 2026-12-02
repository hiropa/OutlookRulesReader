using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>
/// The "with a relevance <in a specific range>" condition (0x00ED; spec §8.24). [Inferred] Outlook 2013 and later
/// read the values as a plain string, but the layout below is what Outlook 2000–2007 wrote.
/// </summary>
public sealed class RelevanceRangeParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public uint Minimum { get; set; }

    public uint Maximum { get; set; }

    public RelevanceRangeParameter(uint minimum = 0, uint maximum = 0)
    {
        Minimum = minimum;
        Maximum = maximum;
    }

    public RelevanceRangeParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        Minimum = dataStream.ReadUInt32();
        Maximum = dataStream.ReadUInt32();
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        dataStream.WriteUInt32(Minimum);
        dataStream.WriteUInt32(Maximum);
    }
}
