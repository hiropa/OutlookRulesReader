using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "perform <a custom action>" action (spec §8.23).</summary>
public sealed class CustomActionParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public string Location { get; set; } = string.Empty;

    public string Name { get; set; } = string.Empty;

    public string Options { get; set; } = string.Empty;

    public string Value { get; set; } = string.Empty;

    public CustomActionParameter(string location, string name, string options = "", string value = "")
    {
        Location = location;
        Name = name;
        Options = options;
        Value = value;
    }

    public CustomActionParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        Location = Text.VersionedString.Read(dataStream, version);
        Name = Text.VersionedString.Read(dataStream, version);
        Options = Text.VersionedString.Read(dataStream, version);
        Value = Text.VersionedString.Read(dataStream, version);
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        Text.VersionedString.Write(dataStream, Location, version);
        Text.VersionedString.Write(dataStream, Name, version);
        Text.VersionedString.Write(dataStream, Options, version);
        Text.VersionedString.Write(dataStream, Value, version);
    }
}
