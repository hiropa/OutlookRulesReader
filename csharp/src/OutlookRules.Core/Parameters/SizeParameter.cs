using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "with a size <in a specific range>" condition (spec §8.10). Sizes are in kilobytes.</summary>
public sealed class SizeParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public uint Minimum { get; set; }

    public uint Maximum { get; set; }

    public SizeParameter(uint minimum = 0, uint maximum = 0)
    {
        Minimum = minimum;
        Maximum = maximum;
    }

    public SizeParameter(DataStream dataStream, OutlookRulesVersion version)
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
