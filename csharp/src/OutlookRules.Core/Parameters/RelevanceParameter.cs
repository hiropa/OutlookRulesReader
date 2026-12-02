using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "add <number> to relevance" action (0x0145; spec §8.24).</summary>
public sealed class RelevanceParameter : RuleParameter
{
    public uint Reserved { get; set; }

    /// <summary>The number to add to the message's relevance.</summary>
    public uint Value { get; set; } = 1;

    public RelevanceParameter(uint value)
    {
        Value = value;
    }

    public RelevanceParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        Value = dataStream.ReadUInt32();
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        dataStream.WriteUInt32(Value);
    }
}
