namespace OutlookRulesReader.Core;

/// <summary>
/// The format of a rules stream, identified by its signature (spec §3 and §3.3). Ordered from oldest to newest.
/// </summary>
public enum OutlookRulesVersion
{
    /// <summary>Outlook 97's Export Rules format: no signature, header or footer. The stream starts with the number of rules.</summary>
    Outlook97 = 0,
    /// <summary>
    /// A stream whose signature is 0: everything Outlook writes at version 0. Laid out like the Outlook 98/2000
    /// format, but without the rule flags, the folder's secondary-store field or the document property's
    /// match-if-missing field. Outlook 2003's Export Rules writes it when the rules were last saved by a newer
    /// Outlook whose version it doesn't know (spec §3).
    /// </summary>
    SignatureZero = 1,
    /// <summary>
    /// Signature 970102: the copy of the rules Outlook 97 keeps in the profile. Laid out like the Outlook 98
    /// format, but without the rule flags (added in 970812) or the folder's secondary-store field (added in 970718).
    /// </summary>
    Outlook97Profile = 2,
    /// <summary>Signature 970812. ANSI strings.</summary>
    Outlook98 = 3,
    /// <summary>Signature 980413. ANSI strings.</summary>
    Outlook2000 = 4,
    /// <summary>Signature 1000000. Unicode strings from here on.</summary>
    Outlook2002 = 5,
    /// <summary>Signature 1100000.</summary>
    Outlook2003 = 6,
    /// <summary>Signature 1200000.</summary>
    Outlook2007 = 7,
    /// <summary>Signature 0x00140000 (version 14). Written by Outlook 2010 and every later version, including Outlook 2019.</summary>
    Outlook2010 = 8,
}
