using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>
/// The "flagged for <action>" condition and exception. Outlook stores it with the same layout as the flag action
/// (FlagParameter), with isCondition set (spec §8.5).
/// </summary>
public sealed class FlaggedForActionParameter : RuleParameter
{
    public uint Reserved { get; set; }

    /// <summary>The days field shared with the flag action. Unused by this condition; always 0.</summary>
    public uint Days { get; set; }

    public string Action { get; set; } = string.Empty;

    /// <summary>
    /// Always true for this condition. It makes Outlook offer "Any" and leave out "within <n> days". The stored
    /// value is kept so that the file round-trips exactly.
    /// </summary>
    public uint RawIsCondition { get; set; } = 1;

    public bool IsCondition
    {
        get => RawIsCondition != 0;
        set { if (value != IsCondition) { RawIsCondition = value ? 1u : 0u; } }
    }

    public FlaggedForActionParameter(string action)
    {
        Action = action;
    }

    public FlaggedForActionParameter(DataStream dataStream, OutlookRulesVersion version)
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
