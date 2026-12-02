using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>
/// One word or phrase for a "with <specific words> in …" condition or exception (spec §8.3). Later versions (at
/// least Outlook 2007) write one parameter per word; Outlook 97 and 98 allow a single phrase per condition.
/// </summary>
public sealed class StringParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public string Value { get; set; } = string.Empty;

    public StringParameter(string value)
    {
        Value = value;
    }

    public StringParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        Value = Text.VersionedString.Read(dataStream, version);
    }

    public override string ToDebugString() => $"{GetType().Name}(reserved: {Reserved}, value: \"{Value}\")";

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        Text.VersionedString.Write(dataStream, Value, version);
    }
}
