using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "run <a script>" action (spec §8.26).</summary>
public sealed class ScriptParameter : RuleParameter
{
    public uint Reserved { get; set; }

    /// <summary>The full name of the VBA procedure to run, such as Project1.CustomMailMessageRule (spec §8.26).</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>A second string from the same entry of Outlook's macro list. Stored but not used to run the
    /// script; observed equal to Name (spec §8.26).</summary>
    public string Function { get; set; } = string.Empty;

    public ScriptParameter(string name, string function)
    {
        Name = name;
        Function = function;
    }

    public ScriptParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        Name = Text.VersionedString.Read(dataStream, version);
        Function = Text.VersionedString.Read(dataStream, version);
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        Text.VersionedString.Write(dataStream, Name, version);
        Text.VersionedString.Write(dataStream, Function, version);
    }
}
