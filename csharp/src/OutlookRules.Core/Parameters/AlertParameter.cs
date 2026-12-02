using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The parameter of "which is an <Alert E-mail>" (0x00F3). See spec §8.18.</summary>
public sealed class AlertParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public string Name { get; set; } = string.Empty;

    public AlertParameter(string name)
    {
        Name = name;
    }

    /// <summary>Creates the parameter from the alert's display name and the text that identifies its messages.</summary>
    public AlertParameter(string displayName, string identifier)
    {
        Name = displayName + '\u0001' + identifier;
    }

    /// <summary>The alert's name as Outlook shows it: Name up to the last U+0001 (spec §8.18).</summary>
    public string DisplayName
    {
        get
        {
            int separator = Name.LastIndexOf('\u0001');
            return separator < 0 ? Name : Name[..separator];
        }
    }

    /// <summary>
    /// The text after the last U+0001 in Name, such as the alert's GUID. Outlook 2003 matches messages from the
    /// alert by looking for it in their transport headers (spec §8.18). Null if Name has no separator.
    /// </summary>
    public string? Identifier
    {
        get
        {
            int separator = Name.LastIndexOf('\u0001');
            return separator < 0 ? null : Name[(separator + 1)..];
        }
    }

    public AlertParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        Name = Text.VersionedString.Read(dataStream, version);
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        Text.VersionedString.Write(dataStream, Name, version);
    }
}
