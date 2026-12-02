using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "flag message for <follow up at this time>" action (spec §8.27).</summary>
public sealed class FlagForFollowUpParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public uint RawFollowUp { get; set; }

    /// <summary>The value of RawFollowUp, or null if it isn't a known value. Setting null leaves RawFollowUp unchanged.</summary>
    public FollowUp? FollowUp
    {
        get => Enum.IsDefined(typeof(FollowUp), RawFollowUp) ? (FollowUp)RawFollowUp : null;
        set
        {
            if (value.HasValue)
            {
                RawFollowUp = (uint)value.Value;
            }
        }
    }

    public string Action { get; set; } = string.Empty;

    public FlagForFollowUpParameter(string action, FollowUp followUp)
    {
        Action = action;
        RawFollowUp = (uint)followUp;
    }

    public FlagForFollowUpParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        RawFollowUp = dataStream.ReadUInt32();
        Action = Text.UTF16String.Read(dataStream).Value;
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        dataStream.WriteUInt32(RawFollowUp);
        new Text.UTF16String(Action).Write(dataStream);
    }
}
