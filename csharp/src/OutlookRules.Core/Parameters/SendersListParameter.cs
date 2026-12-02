using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>
/// The name of the senders list that the junk mail, adult content and Exception List conditions test against
/// (spec §8.16). The list itself lives outside the file; Outlook 97 stored it in a file of its own.
/// </summary>
public sealed class SendersListParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public string Name { get; set; } = string.Empty;

    public SendersListParameter(string name)
    {
        Name = name;
    }

    public SendersListParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        Name = Text.ASCIIString.Read(dataStream).Value;
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        new Text.ASCIIString(Name).Write(dataStream);
    }
}
