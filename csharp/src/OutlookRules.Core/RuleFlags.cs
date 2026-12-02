namespace OutlookRulesReader.Core;

/// <summary>
/// The flags in a rule's header (spec §5.2). Rules the user creates have none. Outlook 2000 sets them on the
/// rules it creates itself (junk mail, Download Options), and finds those rules again by their flag rather than by
/// name. Outlook 2003 deletes the junk-mail rules (0x08, 0x10 and 0x20) whenever it saves. Present from version
/// 970812 (Outlook 98); 0 in older formats.
/// </summary>
[Flags]
public enum RuleFlags : uint
{
    None = 0,
    /// <summary>
    /// Outlook 98 and 2000 clear all the flags when the user edits a rule with this bit or Unknown2 set, and
    /// Outlook 2003 ignores errors reading such a rule's elements. The meaning is unknown; probably an error
    /// that editing fixes.
    /// </summary>
    Unknown1 = 0x01,
    /// <summary>See Unknown1.</summary>
    Unknown2 = 0x02,
    /// <summary>The junk e-mail rule: "suspected to be junk e-mail or from Junk Senders" (0x00EB), then move it to a folder.</summary>
    JunkEmailRule = 0x08,
    /// <summary>The adult content rule: "containing adult content or from Adult Content Senders" (0x00EC), then move it to a folder.</summary>
    AdultContentRule = 0x10,
    /// <summary>
    /// The "Exception List" rule: "from senders on my Exception List" (0x00E9), then
    /// "do not search message for commercial or adult content" (0x0143).
    /// </summary>
    ExceptionListRule = 0x20,
    /// <summary>
    /// The "big item rule" of the "Download Options" dialog: don't download messages larger than a size, except
    /// from chosen senders, with high importance or with a flag. Outlook 2003 stores it with no elements
    /// (DataSize 0) at version 1100000.
    /// </summary>
    DownloadOptionsRule = 0x40,
}
