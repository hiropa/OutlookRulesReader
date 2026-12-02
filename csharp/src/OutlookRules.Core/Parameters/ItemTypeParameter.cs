using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The parameter of the mandatory "For each <message>" element (0x0064). See spec §8.2.</summary>
public sealed class ItemTypeParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public RuleItemTypes ItemTypes { get; set; } = RuleItemTypes.Message;

    public ItemTypeParameter(RuleItemTypes itemTypes = RuleItemTypes.Message)
    {
        ItemTypes = itemTypes;
    }

    public ItemTypeParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        ItemTypes = (RuleItemTypes)dataStream.ReadUInt32();
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        dataStream.WriteUInt32((uint)ItemTypes);
    }
}
