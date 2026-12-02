using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "uses the <form name> form" condition and its exception (spec §8.12).</summary>
public sealed class FormTypeParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public string Name { get; set; } = string.Empty;

    public string MessageClass { get; set; } = string.Empty;

    public FormTypeParameter(string name, string messageClass)
    {
        Name = name;
        MessageClass = messageClass;
    }

    public FormTypeParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        Name = Text.VersionedString.Read(dataStream, version);
        MessageClass = Text.ASCIIString.Read(dataStream).Value;
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        Text.VersionedString.Write(dataStream, Name, version);
        new Text.ASCIIString(MessageClass).Write(dataStream);
    }
}
