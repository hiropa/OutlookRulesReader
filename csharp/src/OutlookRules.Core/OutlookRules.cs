using System.Text;
using OutlookRulesReader.Core.Errors;
using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core;

/// <summary>A rules file: a header, the rules, and a footer (spec §1.3).</summary>
public sealed class OutlookRules
{
    /// <summary>
    /// The rules, in the order Outlook runs them. Edit them and call GetData() to write them back with the rest of
    /// the file (template directory, server settings and header) unchanged.
    /// </summary>
    public List<Rule> Rules { get; set; } = new();

    private RulesHeader Header { get; set; }

    private RulesFooter? Footer { get; set; }

    /// <summary>The MFC schema number of the CRuleElement class descriptor, written back as it was read (spec §2.5).</summary>
    private uint ClassSchema { get; set; }

    /// <summary>
    /// Bytes after the last rule of an Outlook 97 export, which has no footer to hold them. Kept so the file
    /// round-trips exactly.
    /// </summary>
    private byte[] Outlook97TrailingData { get; set; } = Array.Empty<byte>();

    public string TemplateDirectory
    {
        get => Footer?.TemplateDirectory ?? string.Empty;
        set
        {
            if (Footer is not null)
            {
                Footer.TemplateDirectory = value;
            }
        }
    }

    /// <summary>Whether the copy of the rules on the Exchange server is out of date and should be updated (spec §4). Always false for Outlook 97 exports, which have no header.</summary>
    public bool ServerRulesOutOfDate
    {
        get => (Header.ServerRulesOutOfDate ?? 0) != 0;
        set => Header.ServerRulesOutOfDate = value ? 1u : 0u;
    }

    /// <summary>How the copy of the rules on the Exchange server is updated: the Rules Wizard's "Update server" option (spec §4).</summary>
    public ServerUpdateMode ServerUpdateMode
    {
        get => (ServerUpdateMode)(Header.ServerUpdateMode ?? 0);
        set => Header.ServerUpdateMode = (uint)value;
    }

    /// <summary>Whether Outlook prompts to convert Exchange Inbox Assistant rules into Rules Wizard rules (spec §4).</summary>
    public bool PromptToConvertInboxAssistantRules
    {
        get => (Header.PromptToConvertInboxAssistantRules ?? 1) != 0;
        set => Header.PromptToConvertInboxAssistantRules = value ? 1u : 0u;
    }

    /// <summary>The last answer to the Inbox Assistant conversion prompt: true = convert (spec §4).</summary>
    public bool ConvertInboxAssistantRules
    {
        get => (Header.ConvertInboxAssistantRules ?? 1) != 0;
        set => Header.ConvertInboxAssistantRules = value ? 1u : 0u;
    }

    public OutlookRules()
    {
        Rules = new List<Rule>();
        Header = new RulesHeader(OutlookRulesVersion.Outlook2010);
        Footer = new RulesFooter();
    }

    public OutlookRules(IEnumerable<Rule> rules)
    {
        Rules = rules.ToList();
        Header = new RulesHeader(OutlookRulesVersion.Outlook2010)
        {
            NumberOfRules = (uint)Rules.Count,
        };
        Footer = new RulesFooter();
    }

    /// <summary>Reads a rules file, such as one made with Outlook's Export Rules.</summary>
    public OutlookRules(byte[] data)
    {
        var dataStream = new DataStream(data);

        // An Outlook 97 stream with no rules is just the two-byte rule count, too short to hold a signature (spec §3).
        var version = dataStream.RemainingCount < 4 ? OutlookRulesVersion.Outlook97 : (OutlookRulesVersion?)null;
        Header = RulesHeader.Read(dataStream, version);

        // The class descriptor for CRuleElement is written before the first element of the stream.
        var classDeclared = new ClassDeclaration();
        var rules = new List<Rule>((int)Math.Min(Header.NumberOfRules, (uint)(dataStream.RemainingCount / 10)));
        var rulesVersion = RulesVersion(Header.Version, Header.VersionStamp);
        for (uint i = 0; i < Header.NumberOfRules; i++)
        {
            rules.Add(new Rule(dataStream, rulesVersion, classDeclared));
        }

        Rules = rules;
        ClassSchema = classDeclared.Schema;

        if (Header.Version != OutlookRulesVersion.Outlook97)
        {
            Footer = RulesFooter.Read(dataStream, Header.Version, Header.VersionStamp);
        }
        else
        {
            Footer = null;
            Outlook97TrailingData = dataStream.ReadRemainingBytes();
        }
    }

    /// <summary>
    /// The layout of the rules in a stream. Streams stamped 960706 to 970101, from Outlook 97's pre-release builds,
    /// have none of the fields added in 970102 or later: no rule Flags, no folder SecondaryStore and no document
    /// property MatchIfMissing, which is the layout of version-0 streams (spec §3.4). Outlook 97 reads and writes
    /// them so.
    /// </summary>
    internal static OutlookRulesVersion RulesVersion(OutlookRulesVersion version, uint? versionStamp)
    {
        if (version == OutlookRulesVersion.Outlook97Profile && versionStamp is uint stamp && stamp < 970102)
        {
            return OutlookRulesVersion.SignatureZero;
        }

        return version;
    }

    /// <summary>The rules that GetData(version) leaves out because the format can't store one of their elements (spec §9.4).</summary>
    public List<Rule> UnsupportedRules(OutlookRulesVersion version)
    {
        return Rules.Where(rule => !rule.IsSupported(version)).ToList();
    }

    /// <summary>Writes the rules to a file, in the format of version or the format they were read from.</summary>
    public void Write(string path, OutlookRulesVersion? version = null)
    {
        File.WriteAllBytes(path, GetData(version));
    }

    /// <summary>
    /// Writes the rules in the format of version, or the format they were read from. Like Outlook's Export Rules,
    /// this leaves out every rule containing an element the format can't store, since that version of Outlook would
    /// fail to load the whole file (spec §9.4). See UnsupportedRules.
    /// </summary>
    public byte[] GetData(OutlookRulesVersion? version = null)
    {
        var targetVersion = version ?? Header.Version;

        // A rule read from this format is kept as it is, even if it has an element the format doesn't define.
        var rules = Rules.Where(rule => rule.IsSupported(targetVersion) || rule.SourceVersion == targetVersion).ToList();

        var dataStream = new OutputDataStream();

        var header = Header.Version == targetVersion
            ? Header
            : new RulesHeader(targetVersion);
        header.NumberOfRules = (uint)rules.Count;
        header.Write(dataStream, targetVersion);

        // Keep the stream's own version stamp when writing the same format, so files from later builds round-trip.
        uint? versionStamp = targetVersion == Header.Version ? Header.VersionStamp : null;
        var classDeclared = new ClassDeclaration
        {
            Schema = ClassSchema,
        };
        uint writtenStamp = versionStamp ?? RulesHeader.DefaultVersionStamp(targetVersion) ?? 0;
        var rulesVersion = RulesVersion(targetVersion, writtenStamp);
        foreach (var rule in rules)
        {
            rule.Write(dataStream, rulesVersion, versionStamp, classDeclared);
        }

        if (targetVersion != OutlookRulesVersion.Outlook97)
        {
            var footer = Footer ?? new RulesFooter();
            footer.Write(dataStream, targetVersion, writtenStamp);
        }
        else if (Header.Version == OutlookRulesVersion.Outlook97)
        {
            dataStream.WriteBytes(Outlook97TrailingData);
        }

        return dataStream.Data;
    }

    /// <summary>Files compare equal when they would be written identically.</summary>
    public static bool EqualsData(OutlookRules? left, OutlookRules? right)
    {
        if (ReferenceEquals(left, right))
        {
            return true;
        }

        if (left is null || right is null)
        {
            return false;
        }

        return left.GetData().AsSpan().SequenceEqual(right.GetData());
    }

    /// <summary>Every rule with its elements and parameters, one rule per block.</summary>
    public string Description => string.Join("\n", Rules.Select(rule => rule.Description));

    public override string ToString() => Description;
}
