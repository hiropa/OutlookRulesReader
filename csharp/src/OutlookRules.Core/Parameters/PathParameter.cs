using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "reply using <a specific template>", "play <a sound>" and "start <application>" actions (spec §8.22).</summary>
public sealed class PathParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public string Path { get; set; } = string.Empty;

    public PathParameter(string path)
    {
        Path = path;
    }

    public PathParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        Path = Text.VersionedString.Read(dataStream, version);
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        Text.VersionedString.Write(dataStream, Path, version);
    }
}
