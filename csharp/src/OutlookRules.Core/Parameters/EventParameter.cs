using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The parameter of the mandatory "apply this rule <after the message arrives>" element (0x0190, spec §8.1).</summary>
public sealed class EventParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public RuleEventFlags Flags { get; set; }

    public EventParameter(RuleEventFlags flags)
    {
        Flags = flags;
    }

    public EventParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        Flags = (RuleEventFlags)dataStream.ReadUInt32();
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        dataStream.WriteUInt32((uint)Flags);
    }
}
