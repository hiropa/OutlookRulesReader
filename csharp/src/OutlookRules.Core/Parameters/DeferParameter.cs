using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "defer delivery by <a number of> minutes" action (spec §8.13).</summary>
public sealed class DeferParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public uint Minutes { get; set; }

    public DeferParameter(uint minutes)
    {
        Minutes = minutes;
    }

    public DeferParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        Minutes = dataStream.ReadUInt32();
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        dataStream.WriteUInt32(Minutes);
    }
}
