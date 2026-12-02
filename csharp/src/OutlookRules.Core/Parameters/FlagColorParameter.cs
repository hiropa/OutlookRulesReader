using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The parameter of "flag message with <a colored flag>" (0x0150, Outlook 2003). See spec §8.29.</summary>
public sealed class FlagColorParameter : RuleParameter
{
    public uint Reserved { get; set; }

    /// <summary>The flag colour, 1–6: the PR_FLAG_ICON value the action writes to the message (1 = purple … 6 = red).
    /// 0 removes the colour.</summary>
    public uint Color { get; set; }

    public FlagColorParameter(uint color)
    {
        Color = color;
    }

    public FlagColorParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        Color = dataStream.ReadUInt32();
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        dataStream.WriteUInt32(Color);
    }
}
