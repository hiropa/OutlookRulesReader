using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "flag message for <action> within <n> days" action (spec §8.21).</summary>
public sealed class FlagParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public uint Days { get; set; }

    public string Action { get; set; } = string.Empty;

    /// <summary>Always false for this action. See FlaggedForActionParameter. The stored value is kept so the file round-trips exactly.</summary>
    public uint RawIsCondition { get; set; }

    public bool IsCondition
    {
        get => RawIsCondition != 0;
        set { if (value != IsCondition) { RawIsCondition = value ? 1u : 0u; } }
    }

    public FlagParameter(string action, uint days)
    {
        Action = action;
        Days = days;
    }

    public FlagParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        Days = dataStream.ReadUInt32();
        Action = Text.VersionedString.Read(dataStream, version);
        RawIsCondition = dataStream.ReadUInt32();
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        dataStream.WriteUInt32(Days);
        Text.VersionedString.Write(dataStream, Action, version);
        dataStream.WriteUInt32(RawIsCondition);
    }
}
