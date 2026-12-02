using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "display <a specific message> in the New Item Alert window" action (spec §8.20).</summary>
public sealed class MessageParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public string Message { get; set; } = string.Empty;

    public MessageParameter(string message)
    {
        Message = message;
    }

    public MessageParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        Message = Text.VersionedString.Read(dataStream, version);
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        Text.VersionedString.Write(dataStream, Message, version);
    }
}
