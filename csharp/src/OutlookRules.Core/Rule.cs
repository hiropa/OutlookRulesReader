using OutlookRulesReader.Core.Errors;
using System.Text;
using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Parameters;

namespace OutlookRulesReader.Core;

/// <summary>A rule: its name and state, and its conditions, actions and exceptions (spec §5).</summary>
public sealed class Rule
{
    /// <summary>
    /// The elements of a rule this library couldn't read, kept as they were stored so the rule can be written back.
    /// </summary>
    internal sealed class UnparsedElements
    {
        public UnparsedElements(uint numberOfElements, byte[] data, OutlookRulesReadException reason,
            OutlookRulesVersion contentVersion)
        {
            NumberOfElements = numberOfElements;
            Data = data;
            Reason = reason;
            ContentVersion = contentVersion;
        }

        public uint NumberOfElements { get; }

        /// <summary>Everything after the object tag that precedes the first element, to the end of the rule. The tag
        /// itself is written again on output, since whether it declares the CRuleElement class depends on rule order.</summary>
        public byte[] Data { get; }

        public OutlookRulesReadException Reason { get; }

        /// <summary>The layout of Data: the rule's own version, which may be older than the stream's (spec §9.2).</summary>
        public OutlookRulesVersion ContentVersion { get; }
    }

    public Rule(RuleEventFlags eventFlags, string name, string? templateName = null, bool enabled = true,
        RuleItemTypes itemTypes = RuleItemTypes.Message, IList<RuleElement>? conditions = null,
        IList<RuleElement>? actions = null, IList<RuleElement>? exceptions = null)
    {
        EventFlags = eventFlags;
        Name = name;
        TemplateName = templateName;
        RawEnabled = enabled ? 1u : 0u;
        ItemTypes = itemTypes;
        Elements = new List<RuleElement>();
        if (conditions is not null)
        {
            Elements.AddRange(conditions);
        }

        if (actions is not null)
        {
            Elements.AddRange(actions);
        }

        if (exceptions is not null)
        {
            Elements.AddRange(exceptions);
        }
    }

    /// <summary>The rule's name, without the template name.</summary>
    public string Name { get; set; }

    /// <summary>
    /// The name of the Rules Wizard template the rule was created from, such as "Build as I go". Outlook 97 stores
    /// it after the rule name, separated by a tab (spec §5.1); null if the stored name has no tab.
    /// </summary>
    public string? TemplateName { get; set; }

    public bool Enabled
    {
        get => RawEnabled != 0;
        set { if (value != Enabled) { RawEnabled = value ? 1u : 0u; } }
    }

    /// <summary>The stored Enabled value. Any non-zero value means enabled; it is kept so that the file round-trips exactly (spec §5.1).</summary>
    public uint RawEnabled { get; set; } = 1;

    /// <summary>When the rule runs: the parameter of the mandatory 0x0190 element.</summary>
    public RuleEventFlags EventFlags { get; set; }

    /// <summary>The kinds of item the rule applies to: the parameter of the mandatory 0x0064 "For each <message>" element.</summary>
    public RuleItemTypes ItemTypes { get; set; } = RuleItemTypes.Message;

    public bool IsServerRule
    {
        get => RawServerRule != 0;
        set { if (value != IsServerRule) { RawServerRule = value ? 1u : 0u; } }
    }

    /// <summary>The stored ServerRule value. Any non-zero value means true; it is kept so that the file round-trips exactly.</summary>
    public uint RawServerRule { get; set; }

    /// <summary>
    /// Rule flags (spec §5.2). Empty for rules the user creates; Outlook 2000 uses them to mark the rules its
    /// junk-mail feature creates. Added in version 970812 (Outlook 98), so not stored in Outlook 97 or signature-0
    /// files.
    /// </summary>
    public RuleFlags Flags { get; set; }

    /// <summary>All of the rule's elements, including the mandatory 0x0190 and 0x0064 elements. When the rule is
    /// written, those two are regenerated from EventFlags and ItemTypes.</summary>
    public List<RuleElement> Elements { get; set; } = new();

    /// <summary>Whether the rule failed while Outlook was running it on the client (RuleHeader RunError, spec §5.1).
    /// Outlook 2000 and later set it to 1, and disable the rule, when one of the rule's actions fails; Outlook 98
    /// stores the failing action's HRESULT instead, so any non-zero value means an error.</summary>
    public bool HasRunError
    {
        get => RunError != 0;
        set => RunError = value ? 1u : 0u;
    }

    /// <summary>The raw RunError field, preserved when round-tripping.</summary>
    public uint RunError { get; set; }

    /// <summary>The ID Outlook gave the rule's copy on the Exchange server (RuleHeader ServerRuleId, Outlook 2002
    /// and later; spec §5.1). 0 if the rule has never been saved to the server. Not stored in older formats.</summary>
    public uint ServerRuleId { get; set; }

    /// <summary>The rule's own version stamp and the format it was read from, so that a rule whose stamp differs
    /// from the stream's keeps it when written back in the same format (spec §5.1).</summary>
    public uint? VersionStamp { get; internal set; }

    public OutlookRulesVersion? SourceVersion { get; internal set; }

    /// <summary>
    /// False for a rule read with DataSize 0, which stores no element list (spec §5.5). Such a rule is written
    /// back the same way in the Outlook 2002 and later formats while it still has no elements.
    /// </summary>
    public bool HasElementList { get; internal set; } = true;

    /// <summary>The elements of a rule this library couldn't read, kept as they were stored so the rule can be written back.</summary>
    internal UnparsedElements? Unparsed { get; set; }

    /// <summary>minimumVersion when the rule was read. A rule read with an older stamp than its elements need keeps
    /// that stamp unless an element needing a newer version is added.</summary>
    public OutlookRulesVersion MinimumVersionAtRead { get; internal set; } = OutlookRulesVersion.Outlook97;

    /// <summary>
    /// Why the rule's elements couldn't be read, or null if they were. A rule from an Outlook 2002 or later format
    /// whose elements this library doesn't understand, such as one using an element added by a later version of
    /// Outlook, is kept rather than failing the whole file: it is skipped using its DataSize, as Outlook 2002 does
    /// with rules from newer versions (spec §5.5). Its Elements are empty and its elements are written back
    /// unchanged, in the same format only. Setting Elements discards the stored elements.
    /// </summary>
    public OutlookRulesReadException? UnparsedReason => Unparsed?.Reason;

    /// <summary>The oldest format that can store the rule: the newest minimumVersion of its elements (spec §9.4).</summary>
    public OutlookRulesVersion MinimumVersion
    {
        get
        {
            if (Unparsed is not null && Elements.Count == 0)
            {
                return Unparsed.ContentVersion;
            }

            return Elements.Count == 0
                ? OutlookRulesVersion.Outlook97
                : Elements.Max(element => RuleElementIdentifierInfo.MinimumVersion(element.Identifier));
        }
    }

    /// <summary>
    /// Whether a file in the format of version can store every element of the rule (spec §9.4). A rule whose
    /// elements couldn't be read can only be written in the format it was read from.
    /// </summary>
    public bool IsSupported(OutlookRulesVersion version)
    {
        if (Unparsed is not null && Elements.Count == 0)
        {
            return version == SourceVersion;
        }

        return Elements.All(element => RuleElementIdentifierInfo.IsSupported(element.Identifier, version));
    }

    /// <summary>The rule's conditions, in the order they are stored.</summary>
    public List<RuleElement> Conditions =>
        Elements.Where(element => (uint)element.Identifier >= 200 && (uint)element.Identifier < 300).ToList();

    /// <summary>The rule's actions, in the order they are stored.</summary>
    public List<RuleElement> Actions =>
        Elements.Where(element => (uint)element.Identifier >= 300 && (uint)element.Identifier < 400).ToList();

    /// <summary>The rule's exceptions, in the order they are stored.</summary>
    public List<RuleElement> Exceptions =>
        Elements.Where(element => (uint)element.Identifier >= 500 && (uint)element.Identifier < 600).ToList();

    public Rule(DataStream dataStream, OutlookRulesVersion version, ClassDeclaration classDeclared)
    {
        // Header (variable)
        var header = new RuleHeader(dataStream, version);
        (Name, TemplateName) = SplitName(header.Name);
        RawEnabled = header.RawEnabled;
        RunError = header.RunError;
        RawServerRule = header.ServerRule;
        Flags = (RuleFlags)(header.Flags ?? 0);
        ServerRuleId = header.ServerRuleId ?? 0;
        VersionStamp = header.VersionStamp;
        SourceVersion = version;
        var contentVersion = RuleHeader.ContentVersion(version, header.VersionStamp);

        // Data Size counts the Number of Elements field (2 bytes), which the header has already read, and
        // everything after it (spec §5.1). Outlook writes it exactly, so a rule whose elements end anywhere else
        // was misread.
        int elementsStart = dataStream.Position;
        if (header.DataSize is uint dataSize && header.HasElementList)
        {
            if (dataSize < 2 || (int)(dataSize - 2) > dataStream.RemainingCount)
            {
                throw new OutlookRulesReadException(ReadErrorReason.LengthOutOfRange);
            }
        }

        // Elements (variable)
        var elements = new List<RuleElement>((int)Math.Min(header.NumberOfElements, (uint)(dataStream.RemainingCount / 10)));
        var classDeclaredBefore = new ClassDeclaration
        {
            IsDeclared = classDeclared.IsDeclared,
            Schema = classDeclared.Schema,
        };
        try
        {
            for (uint i = 0; i < header.NumberOfElements; i++)
            {
                // Object Tag (2 bytes, or more for the first element of the stream)
                ObjectTag.Read(dataStream, classDeclared);

                // Element (variable)
                elements.Add(new RuleElement(dataStream, contentVersion));
            }
        }
        catch (OutlookRulesReadException error)
        {
            // Keep a rule whose elements are newer than this library, if DataSize says where it ends.
            if (header.DataSize is not uint errorDataSize || !header.HasElementList || header.NumberOfElements == 0)
            {
                throw;
            }

            if (error.Reason is not (ReadErrorReason.UnknownElement or ReadErrorReason.UnexpectedParameter
                or ReadErrorReason.UnsupportedPropertyType))
            {
                throw;
            }

            dataStream.Position = elementsStart;
            classDeclared.IsDeclared = classDeclaredBefore.IsDeclared;
            classDeclared.Schema = classDeclaredBefore.Schema;
            ObjectTag.Read(dataStream, classDeclared);
            int remaining = elementsStart + (int)(errorDataSize - 2) - dataStream.Position;
            if (remaining < 0)
            {
                throw new OutlookRulesReadException(ReadErrorReason.LengthOutOfRange);
            }

            Unparsed = new UnparsedElements(
                header.NumberOfElements,
                dataStream.ReadBytes(remaining),
                error,
                contentVersion);
            Elements = new List<RuleElement>();
            EventFlags = elements.FirstOrDefault(element => element.Identifier == RuleElementIdentifier.EventFlags)?.Parameter
                as EventParameter is { } eventParameter ? eventParameter.Flags : RuleEventFlags.None;
            if (elements.FirstOrDefault(element => element.Identifier == RuleElementIdentifier.ItemType)?.Parameter
                is ItemTypeParameter itemTypeParameter)
            {
                ItemTypes = itemTypeParameter.ItemTypes;
            }

            return;
        }

        if (header.DataSize is uint finalDataSize && header.HasElementList)
        {
            if (dataStream.Position - elementsStart != (int)(finalDataSize - 2))
            {
                throw new OutlookRulesReadException(
                    ReadErrorReason.DataSizeMismatch,
                    dataSize: finalDataSize,
                    actualSize: dataStream.Position - elementsStart + 2);
            }
        }

        Elements = elements;
        HasElementList = header.HasElementList;
        MinimumVersionAtRead = Elements.Count == 0
            ? OutlookRulesVersion.Outlook97
            : Elements.Max(element => RuleElementIdentifierInfo.MinimumVersion(element.Identifier));

        if (!header.HasElementList)
        {
            // Outlook 2003 stores the Download Options rule without elements (spec §5.1).
            EventFlags = RuleEventFlags.None;
            return;
        }

        var eventElement = Elements.FirstOrDefault(element => element.Identifier == RuleElementIdentifier.EventFlags);
        if (eventElement?.Parameter is not EventParameter eventFlags)
        {
            throw new OutlookRulesReadException(ReadErrorReason.MissingEventFlags);
        }

        EventFlags = eventFlags.Flags;

        if (Elements.FirstOrDefault(element => element.Identifier == RuleElementIdentifier.ItemType)?.Parameter
            is ItemTypeParameter readItemTypes)
        {
            ItemTypes = readItemTypes.ItemTypes;
        }
    }

    /// <summary>Splits a stored name into the rule name and the template name (spec §5.1).</summary>
    private static (string Name, string? TemplateName) SplitName(string storedName)
    {
        int tab = storedName.IndexOf('\t');
        if (tab < 0)
        {
            return (storedName, null);
        }

        return (storedName[..tab], storedName[(tab + 1)..]);
    }

    /// <summary>The name as stored in the file: the rule name, followed by a tab and the template name if there is one.</summary>
    public string StoredName => TemplateName is null ? Name : Name + "\t" + TemplateName;

    /// <summary>
    /// Writes the rule. versionStamp is the stream's version stamp, which each rule header repeats in the Outlook
    /// 2002 and later formats unless the rule has its own; null uses the default stamp for version.
    /// </summary>
    public void Write(OutputDataStream dataStream, OutlookRulesVersion version, uint? versionStamp, ClassDeclaration classDeclared)
    {
        uint ruleStamp = (SourceVersion == version ? VersionStamp : null) ?? versionStamp
            ?? RulesHeader.DefaultVersionStamp(version) ?? 0;
        if (RuleHeader.ContentVersion(version, ruleStamp) < MinimumVersion
            && (SourceVersion != version || MinimumVersion > MinimumVersionAtRead))
        {
            // The rule kept an older stamp but now has an element that needs a newer one. Raise it to the stream's,
            // as Outlook does when the user accepts its prompt that the rule needs a newer version (spec §9.2).
            ruleStamp = versionStamp ?? RulesHeader.DefaultVersionStamp(version) ?? 0;
        }

        var contentVersion = RuleHeader.ContentVersion(version, ruleStamp);

        if (Unparsed is not null && Elements.Count == 0 && SourceVersion == version)
        {
            // Elements this library couldn't read, written back as they were (spec §5.1).
            var unparsedStream = new OutputDataStream();
            ObjectTag.Write(unparsedStream, classDeclared);
            unparsedStream.WriteBytes(Unparsed.Data);

            var header = new RuleHeader(StoredName, RawEnabled, Unparsed.NumberOfElements, (uint)(2 + unparsedStream.Count));
            header.VersionStamp = ruleStamp;
            header.RunError = RunError;
            header.ServerRule = RawServerRule;
            header.Flags = (uint)Flags;
            header.ServerRuleId = ServerRuleId;
            header.Write(dataStream, version);
            dataStream.WriteBytes(unparsedStream.Data);
            return;
        }

        if (!HasElementList && Elements.Count == 0 && contentVersion >= OutlookRulesVersion.Outlook2002)
        {
            // Data Size 0, with no element list (spec §5.5)
            var header = new RuleHeader(StoredName, RawEnabled, 0, 0)
            {
                HasElementList = false,
                VersionStamp = ruleStamp,
                RunError = RunError,
                ServerRule = RawServerRule,
                Flags = (uint)Flags,
                ServerRuleId = ServerRuleId,
            };
            header.Write(dataStream, version);
            return;
        }

        // The mandatory elements are written from EventFlags and ItemTypes, reusing the parameters they were read
        // with (and so their Reserved fields) if there are any.
        var eventParameter = Elements.FirstOrDefault(element => element.Identifier == RuleElementIdentifier.EventFlags)?.Parameter
            as EventParameter ?? new EventParameter(EventFlags);
        eventParameter.Flags = EventFlags;
        var itemType = Elements.FirstOrDefault(element => element.Identifier == RuleElementIdentifier.ItemType)?.Parameter
            as ItemTypeParameter ?? new ItemTypeParameter(ItemTypes);
        itemType.ItemTypes = ItemTypes;
        var readItemTypeElement = Elements.FirstOrDefault(element => element.Identifier == RuleElementIdentifier.ItemType);

        var elements2 = new List<RuleElement>
        {
            // "Apply this rule <after the message arrives>"
            new RuleElement(RuleElementIdentifier.EventFlags, eventParameter),
        };

        // "For each <message>". A rule read without one is written without one while its item types are the default.
        bool hadItemType = Elements.Any(element => element.Identifier == RuleElementIdentifier.ItemType);
        if (readItemTypeElement is not null && readItemTypeElement.Parameters.Count == 0 && ItemTypes == RuleItemTypes.Message)
        {
            // Read with no parameter: write it the same way while the item types are the default.
            elements2.Add(readItemTypeElement);
        }
        else if (hadItemType || SourceVersion is null || ItemTypes != RuleItemTypes.Message)
        {
            elements2.Add(new RuleElement(RuleElementIdentifier.ItemType, itemType));
        }

        // The mandatory elements above are written first, so skip them here. All other elements are written in
        // their original order.
        elements2.AddRange(Elements.Where(element =>
            element.Identifier != RuleElementIdentifier.EventFlags && element.Identifier != RuleElementIdentifier.ItemType));

        // Elements (variable), each preceded by its object tag. These are written first so that the header's data
        // size is measured rather than calculated. Outlook 97 and 98 read at most one parameter per element, and
        // Outlook 2000 and later write only the first when they write version 970812 (spec §5.3). A rule read from
        // this same format is kept as it was.
        bool firstParameterOnly = contentVersion <= OutlookRulesVersion.Outlook98
            && contentVersion != OutlookRulesVersion.SignatureZero
            && SourceVersion != version;
        var elementsStream = new OutputDataStream();
        foreach (var element in elements2)
        {
            // Object Tag (2 bytes, or more for the first element of the stream)
            ObjectTag.Write(elementsStream, classDeclared);

            // Element (variable)
            element.Write(elementsStream, contentVersion, firstParameterOnly);
        }

        // Data Size counts the Number of Elements field (2 bytes) and everything after it.
        uint dataSize2 = (uint)(2 + elementsStream.Count);
        var ruleHeader = new RuleHeader(StoredName, RawEnabled, (uint)elements2.Count, dataSize2);
        ruleHeader.VersionStamp = ruleStamp;
        ruleHeader.RunError = RunError;
        ruleHeader.ServerRule = RawServerRule;
        ruleHeader.Flags = (uint)Flags;
        ruleHeader.ServerRuleId = ServerRuleId;
        ruleHeader.Write(dataStream, version);

        dataStream.WriteBytes(elementsStream.Data);
    }

    /// <summary>The rule's name, state and elements, one element per line.</summary>
    public string Description
    {
        get
        {
            var s = $"Rule \"{Name}\"";
            if (TemplateName is not null)
            {
                s += $" (template \"{TemplateName}\")";
            }

            s += Enabled ? ", enabled" : ", disabled";
            if (HasRunError)
            {
                s += ", run error";
            }

            if (UnparsedReason is not null)
            {
                s += $", elements not read ({UnparsedReason.Message})";
            }

            foreach (var (title, section) in new[]
                     {
                         ("Conditions", Conditions),
                         ("Actions", Actions),
                         ("Exceptions", Exceptions),
                     })
            {
                if (section.Count == 0)
                {
                    continue;
                }

                s += $"\n  {title}:";
                foreach (var element in section)
                {
                    s += $"\n    {element}";
                }
            }

            return s;
        }
    }

    /// <summary>
    /// The rule as Outlook's Rules Wizard describes it, one line per element: when it runs, its conditions (joined
    /// with "and"), its actions (joined with "and") and its exceptions (joined with "or").
    /// </summary>
    /// <summary>A debugging description of the rule, in the shape Swift's debugPrint produced.</summary>
    public string DebugDescription
    {
        get
        {
            var builder = new StringBuilder();
            builder.Append($"Rule \"{Name}\", {(Enabled ? "enabled" : "disabled")}\n");
            AppendElements(builder, "Conditions:", Conditions);
            AppendElements(builder, "Actions:", Actions);
            AppendElements(builder, "Exceptions:", Exceptions);
            return builder.ToString().TrimEnd('\n');
        }
    }

    private static void AppendElements(StringBuilder builder, string title, List<RuleElement> elements)
    {
        if (elements.Count == 0)
        {
            return;
        }

        builder.Append($"  {title}\n");
        foreach (var element in elements)
        {
            string parameters = string.Join(", ", element.Parameters.Select(parameter => parameter.ToDebugString()));
            builder.Append($"    {element.Identifier}{(parameters.Length == 0 ? string.Empty : ": " + parameters)}\n");
        }
    }

    public string Text => RuleText.DescribeRule(this);
}
