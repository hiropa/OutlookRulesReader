using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Mapi;
using OutlookRulesReader.Core.Objects;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>
/// People or public groups, stored as a serialized MAPI ADRLIST (spec §8.4).
/// </summary>
public sealed class AddressParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public List<AdrEntry> Lists { get; set; } = new();

    public AddressParameter(IList<IDictionary<ushort, object>> values, bool matchAny = true, bool isCc = false)
    {
        RawMatchAny = matchAny ? 1u : 0u;
        RawIsCc = isCc ? 1u : 0u;
        Values = values;
    }

    public AddressParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();

        uint numberOfValues = dataStream.ReadUInt32();
        var lists = new List<AdrEntry>((int)Math.Min(numberOfValues, (uint)(dataStream.RemainingCount / 12)));
        for (uint i = 0; i < numberOfValues; i++)
        {
            lists.Add(new AdrEntry(dataStream));
        }

        Lists = lists;
        RawMatchAny = dataStream.ReadUInt32();
        RawIsCc = dataStream.ReadUInt32();
    }

    /// <summary>
    /// The properties of each address, keyed by property ID. Setting this reuses the types and order of the
    /// existing properties, so unmodified properties are written back unchanged.
    /// </summary>
    public IList<IDictionary<ushort, object>> Values
    {
        get => Lists.Select(list => (IDictionary<ushort, object>)list.Properties).ToList();
        set
        {
            Lists = value.Select((properties, index) =>
                AdrEntry.FromProperties(properties, index < Lists.Count ? Lists[index] : null)).ToList();
        }
    }

    /// <summary>The addresses, with their common properties decoded.</summary>
    public List<Recipient> Recipients => Values.Select(values => new Recipient(values)).ToList();

    /// <summary>
    /// How the addresses are combined (spec §8.4): true = "from A or B" (Outlook's choice for conditions and
    /// exceptions), false = "forward to A and B" (its choice for actions).
    /// </summary>
    public bool MatchAny
    {
        get => RawMatchAny != 0;
        set { if (value != MatchAny) { RawMatchAny = value ? 1u : 0u; } }
    }

    /// <summary>The stored value of MatchAny. Any non-zero value means true; it is kept so the file round-trips exactly.</summary>
    public uint RawMatchAny { get; set; }

    /// <summary>True only for the "Cc the message to" action (spec §8.4).</summary>
    public bool IsCc
    {
        get => RawIsCc != 0;
        set { if (value != IsCc) { RawIsCc = value ? 1u : 0u; } }
    }

    /// <summary>The stored value of IsCc. Any non-zero value means true; it is kept so the file round-trips exactly.</summary>
    public uint RawIsCc { get; set; }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        dataStream.WriteUInt32((uint)Lists.Count);
        foreach (var list in Lists)
        {
            list.Write(dataStream);
        }

        dataStream.WriteUInt32(RawMatchAny);
        dataStream.WriteUInt32(RawIsCc);
    }

    public override string ToString()
    {
        var addresses = Recipients.Select(recipient =>
        {
            string name = recipient.DisplayName ?? "?";
            string? address = recipient.SmtpAddress ?? recipient.EmailAddress;
            if (address is null || address == name)
            {
                return $"\"{name}\"";
            }

            return $"\"{name}\" <{address}>";
        });
        return "AddressParameter(" + string.Join(MatchAny ? " or " : " and ", addresses) + (IsCc ? ", cc" : "") + ")";
    }
}

/// <summary>One address of an AddressParameter: a person or public group, as a set of MAPI properties (spec §8.4).</summary>
public sealed class Recipient
{
    public Recipient(IDictionary<ushort, object> properties)
    {
        Properties = properties;
    }

    /// <summary>Every property of the address, keyed by property ID.</summary>
    public IDictionary<ushort, object> Properties { get; }

    /// <summary>PR_DISPLAY_NAME, such as "First Last".</summary>
    public string? DisplayName => TryGet((ushort)PropertyId.TagDisplayName) as string;

    /// <summary>PR_ADDRTYPE, such as "SMTP" or "EX".</summary>
    public string? AddressType => TryGet((ushort)PropertyId.TagAddressType) as string;

    /// <summary>PR_EMAIL_ADDRESS, in the format of AddressType: an SMTP address, or an Exchange distinguished name.</summary>
    public string? EmailAddress => TryGet((ushort)PropertyId.TagEmailAddress) as string;

    /// <summary>PR_SMTP_ADDRESS, when Outlook stored it. Absent for some one-off and Exchange addresses.</summary>
    public string? SmtpAddress => TryGet((ushort)PropertyId.TagSmtpAddress) as string;

    /// <summary>PR_ENTRYID, the address's entry ID in its address book.</summary>
    public byte[]? EntryId => TryGet((ushort)PropertyId.TagEntryId) as byte[];

    /// <summary>PR_RECIPIENT_TYPE: 1 = To, 2 = Cc, 3 = Bcc.</summary>
    public uint? RecipientType => TryGet((ushort)PropertyId.TagRecipientType) as uint?;

    private object? TryGet(ushort id) => Properties.TryGetValue(id, out object? value) ? value : null;
}
