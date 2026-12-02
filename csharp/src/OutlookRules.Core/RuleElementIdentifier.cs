using OutlookRulesReader.Core.Errors;
using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Parameters;

namespace OutlookRulesReader.Core;

/// <summary>What a rule element is (spec §7). The number is the value Outlook stores in the file.</summary>
public enum RuleElementIdentifier : uint
{
    /// <summary>"type of messages to which this rule applies"</summary>
    EventFlags = 0x00000190,

    /// <summary>"For each <message>": the kinds of item the rule applies to. Present in every rule.</summary>
    ItemType = 0x00000064,

    /// <summary>"where my name is in the To box"</summary>
    NameInToBoxCondition = 0x000000C8,
    /// <summary>"sent only to me"</summary>
    SentOnlyToMeCondition = 0x000000C9,
    /// <summary>"where my name is not in the To box"</summary>
    NameNotInToBoxCondition = 0x000000CA,
    /// <summary>"from <people or public group>"</summary>
    FromCondition = 0x000000CB,
    /// <summary>"sent to <people or public group>"</summary>
    SentToCondition = 0x000000CC,
    /// <summary>"with <specific words> in the subject"</summary>
    SpecificWordsInSubjectCondition = 0x000000CD,
    /// <summary>"with <specific words> in the body"</summary>
    SpecificWordsInBodyCondition = 0x000000CE,
    /// <summary>"with <specific words> in the subject or body"</summary>
    SpecificWordsInSubjectOrBodyCondition = 0x000000CF,
    /// <summary>"flagged for <action>"</summary>
    FlaggedForActionCondition = 0x000000D0,
    /// <summary>"marked as <importance>"</summary>
    ImportanceCondition = 0x000000D2,
    /// <summary>"marked as <sensitivity>"</summary>
    SensitivityCondition = 0x000000D3,
    /// <summary>
    /// "where my name is in the To box and it is a meeting". Never created by the Rules Wizard, but Outlook 97's
    /// rule evaluator supports it (spec §7.6). Takes no parameters.
    /// </summary>
    NameInToBoxMeetingCondition = 0x000000D4,
    /// <summary>"where my name is not in the To box and it is a meeting". See NameInToBoxMeetingCondition.</summary>
    NameNotInToBoxMeetingCondition = 0x000000D5,
    /// <summary>"assigned to <category> category"</summary>
    AssignedToCategoryCondition = 0x000000D7,
    /// <summary>"sent to <people or public group>" as Cc recipients. Never created by the Rules Wizard, but Outlook 97's rule evaluator supports it (spec §7.6).</summary>
    SentToAsCcCondition = 0x000000DA,
    /// <summary>"sent to <people or public group>": the same test as SentToCondition. Never created by the Rules Wizard.</summary>
    SentToAlternateCondition = 0x000000DB,
    /// <summary>"which is an automatic reply"</summary>
    AutomaticReplyCondition = 0x000000DC,
    /// <summary>"which has attachment"</summary>
    HasAttachmentCondition = 0x000000DE,
    /// <summary>"with <selected properties> of documents or forms"</summary>
    WithSelectedPropertiesOfDocumentOrFormsCondition = 0x000000DF,
    /// <summary>"with a size <in a specific range>"</summary>
    SizeInSpecificRangeCondition = 0x000000E0,
    /// <summary>"received <in a specific date span>"</summary>
    ReceivedInSpecificDateSpanCondition = 0x000000E1,
    /// <summary>"where my name is in the Cc box"</summary>
    NameInCcBoxCondition = 0x000000E2,
    /// <summary>"where my name is in the To or Cc box"</summary>
    NameInToOrCcBoxCondition = 0x000000E3,
    /// <summary>"uses the <form name> form". Note: not functional in Outlook 2019.</summary>
    UsesFormCondition = 0x000000E4,
    /// <summary>"with <specific words> in the recipient's address"</summary>
    SpecificWordsInRecipientsAddressCondition = 0x000000E5,
    /// <summary>"with <specific words> in the sender's address"</summary>
    SpecificWordsInSendersAddressCondition = 0x000000E6,
    /// <summary>"the subject begins with #NET FOLDERS#". Used by the hidden "#NET FOLDERS#" rule. There is no UI text. Takes no parameters.</summary>
    NetFoldersCondition = 0x000000E7,
    /// <summary>"with <specific words> in the message header"</summary>
    SpecificWordsInMessageHeaderCondition = 0x000000E8,
    /// <summary>"from senders on my <Exception List>". Removed in Outlook 2003.</summary>
    ExceptionListCondition = 0x000000E9,
    /// <summary>An older identifier for JunkCondition, probably from pre-release Outlook 98 builds (spec §7.3).</summary>
    LegacyJunkCondition = 0x000000EA,
    /// <summary>"suspected to be junk-email or from <Junk Senders>". Removed in Outlook 2003.</summary>
    JunkCondition = 0x000000EB,
    /// <summary>"containing adult content or from <Adult Content Senders>". Removed in Outlook 2003.</summary>
    AdultCondition = 0x000000EC,
    /// <summary>"with a relevance <in a specific range>". Hidden in Outlook by default.</summary>
    RelevanceInSpecificRangeCondition = 0x000000ED,
    /// <summary>"through the <specified> account"</summary>
    ThroughSpecifiedAccountCondition = 0x000000EE,
    /// <summary>"on this computer only"</summary>
    OnThisComputerOnlyCondition = 0x000000EF,
    /// <summary>"sender is in <specified> Address Book"</summary>
    SenderInSpecifiedAddressBookCondition = 0x000000F0,
    /// <summary>"which is a meeting invitation or update"</summary>
    WhichIsAMeetingInvitationOrInviteCondition = 0x000000F1,
    /// <summary>"which is an <alert E-mail>"</summary>
    AlertCondition = 0x000000F3,
    /// <summary>"of the <specific> form type" (InfoPath).</summary>
    SpecificInfoPathFormCondition = 0x000000F4,
    /// <summary>"from RSS feeds with <specified text> in the title"</summary>
    FromRSSFeedsWithSpecifiedTextInTitleCondition = 0x000000F5,
    /// <summary>"assigned to any category"</summary>
    AssignedToAnyCategoryCondition = 0x000000F6,
    /// <summary>"from any RSS feed"</summary>
    FromAnyRSSFeedCondition = 0x000000F7,

    /// <summary>"move it to the <specified> folder"</summary>
    MoveToFolderAction = 0x0000012C,
    /// <summary>"delete it"</summary>
    DeleteAction = 0x0000012D,
    /// <summary>"forward it to <people or public group>"</summary>
    ForwardAction = 0x0000012E,
    /// <summary>"reply using <template>"</summary>
    ReplyUsingTemplateAction = 0x0000012F,
    /// <summary>"display <a specific message> in the New Item Alert window". Outlook 98: "notify me using %s".</summary>
    DisplayMessageInNewItemAlertWindowAction = 0x00000130,
    /// <summary>"flag message for <action in a number of days>"</summary>
    FlagAction = 0x00000131,
    /// <summary>"clear the Message flag"</summary>
    ClearFlagAction = 0x00000132,
    /// <summary>"assign it to the <category> category"</summary>
    AssignToCategoryAction = 0x00000133,
    /// <summary>"play <sound>"</summary>
    PlaySoundAction = 0x00000136,
    /// <summary>"mark it as <importance>"</summary>
    MarkImportanceAction = 0x00000137,
    /// <summary>"mark it as <sensitivity>"</summary>
    MarkSensitivityAction = 0x00000138,
    /// <summary>"move a copy to the <specified> folder"</summary>
    MoveCopyToFolderAction = 0x00000139,
    /// <summary>"notify me when it is read"</summary>
    NotifyReadAction = 0x0000013A,
    /// <summary>"notify me when it is delivered"</summary>
    NotifyDeliveredAction = 0x0000013B,
    /// <summary>"Cc the message to <people or public group>"</summary>
    CcAction = 0x0000013C,
    /// <summary>"defer delivery by <a number of> minutes"</summary>
    DeferDeliveryAction = 0x0000013E,
    /// <summary>"perform <a custom action>". Reported as removed in Outlook 2010, but Outlook 2010 RTM still defines and runs it.</summary>
    PerformCustomActionAction = 0x0000013F,
    /// <summary>Defined by Outlook 97 with no UI text and no parameter: a hidden or retired action.</summary>
    UnusedAction = 0x00000140,
    /// <summary>Hands the message to Net Folders. Used by the hidden "#NET FOLDERS#" rule. Client-only.</summary>
    NetFoldersAction = 0x00000141,
    /// <summary>"stop processing more rules"</summary>
    StopProcessingMoreRulesAction = 0x00000142,
    /// <summary>"do not search message for commercial or adult content". Removed in Outlook 2003.</summary>
    DoNotSearchForCommercialOrAdultContentAction = 0x00000143,
    /// <summary>"redirect it to <people or public group>"</summary>
    RedirectAction = 0x00000144,
    /// <summary>"add <number> to relevance". Hidden in Outlook by default.</summary>
    AddToRelevanceAction = 0x00000145,
    /// <summary>"have server reply using <a specific message>"</summary>
    ServerReplyAction = 0x00000146,
    /// <summary>"forward it to <people or public group> as attachment"</summary>
    ForwardAsAttachmentAction = 0x00000147,
    /// <summary>"print it"</summary>
    PrintAction = 0x00000148,
    /// <summary>"start <application>". Note: hidden in Outlook 2016.</summary>
    StartApplicationAction = 0x00000149,
    /// <summary>"permanently delete it"</summary>
    PermanentlyDeleteAction = 0x0000014A,
    /// <summary>"run <script>". Note: hidden in Outlook 2016.</summary>
    RunScriptAction = 0x0000014B,
    /// <summary>"mark as read"</summary>
    MarkAsReadAction = 0x0000014C,
    /// <summary>A hidden variant of 0x0146 that Outlook 2003 defines for another kind of rule and drops when it loads a rule (spec §7.4).</summary>
    HiddenServerReplyAction = 0x0000014D,
    /// <summary>"notify me using a .NET notification": hidden in Outlook 2003 (spec §7.4).</summary>
    DotNetNotificationAction = 0x0000014E,
    /// <summary>"display a Desktop alert"</summary>
    DisplayDesktopAlertAction = 0x0000014F,
    /// <summary>"flag message with <a colored flag>" (Outlook 2003)</summary>
    FlagColorAction = 0x00000150,
    /// <summary>"flag message for <follow up at this time>"</summary>
    FlagForFollowUpAction = 0x00000151,
    /// <summary>"clear message's categories"</summary>
    ClearCategoriesAction = 0x00000152,
    /// <summary>"apply retention policy: <retention policy>". Added in Outlook 2010; needs version 0x00140000.</summary>
    ApplyRetentionPolicyAction = 0x00000153,

    /// <summary>"except where my name is in the To box"</summary>
    NameInToBoxException = 0x000001F4,
    /// <summary>"except if sent only to me"</summary>
    SentOnlyToMeException = 0x000001F5,
    /// <summary>"except where my name is not in the To Box"</summary>
    NameNotInToBoxException = 0x000001F6,
    /// <summary>"except if from <people or public group>"</summary>
    FromException = 0x000001F7,
    /// <summary>"except if sent to <people or public group>"</summary>
    SentToException = 0x000001F8,
    /// <summary>"except if the subject contains <specific words>"</summary>
    SpecificWordsInSubjectException = 0x000001F9,
    /// <summary>"except if the body contains <specific words>"</summary>
    SpecificWordsInBodyException = 0x000001FA,
    /// <summary>"except if the subject or body contains <specific words>"</summary>
    SpecificWordsInSubjectOrBodyException = 0x000001FB,
    /// <summary>"except if it is flagged for <action>"</summary>
    FlaggedForActionException = 0x000001FC,
    /// <summary>"except if it is marked as <importance>"</summary>
    ImportanceException = 0x000001FE,
    /// <summary>"except if it is marked as <sensitivity>"</summary>
    SensitivityException = 0x000001FF,
    /// <summary>Exception form of NameInToBoxMeetingCondition.</summary>
    NameInToBoxMeetingException = 0x00000200,
    /// <summary>Exception form of NameNotInToBoxMeetingCondition.</summary>
    NameNotInToBoxMeetingException = 0x00000201,
    /// <summary>"except if it is assigned to <category> category"</summary>
    AssignedToCategoryException = 0x00000203,
    /// <summary>Exception form of SentToAsCcCondition.</summary>
    SentToAsCcException = 0x00000206,
    /// <summary>Exception form of SentToAlternateCondition.</summary>
    SentToAlternateException = 0x00000207,
    /// <summary>"except if it is an automatic reply"</summary>
    AutomaticReplyException = 0x00000208,
    /// <summary>"except if it has an attachment"</summary>
    HasAttachmentException = 0x0000020A,
    /// <summary>"except with <selected properties> of documents or forms"</summary>
    WithSelectedPropertiesOfDocumentOrFormsException = 0x0000020B,
    /// <summary>"except with a size <in a specific range>"</summary>
    SizeInSpecificRangeException = 0x0000020C,
    /// <summary>"except if received <in a specific date span>"</summary>
    ReceivedInSpecificDateSpanException = 0x0000020D,
    /// <summary>"except where my name is in the Cc box"</summary>
    NameInCcBoxException = 0x0000020E,
    /// <summary>"except if my name is in the To or Cc box"</summary>
    NameInToOrCcBoxException = 0x0000020F,
    /// <summary>"except if it uses the <form name> form"</summary>
    UsesFormException = 0x00000210,
    /// <summary>"except with <specific words> in the recipient's address"</summary>
    SpecificWordsInRecipientsAddressException = 0x00000211,
    /// <summary>"except with <specific words> in the sender's address"</summary>
    SpecificWordsInSendersAddressException = 0x00000212,
    /// <summary>"except if the message header contains <specific words>"</summary>
    SpecificWordsInMessageHeaderException = 0x00000213,
    /// <summary>"except through the <specified> account"</summary>
    ThroughSpecifiedAccountException = 0x00000214,
    /// <summary>"except if sender is <specified> Address Book"</summary>
    SenderInSpecifiedAddressBookException = 0x00000215,
    /// <summary>"except if it is a meeting invitation or update"</summary>
    WhichIsAMeetingInvitationOrInviteException = 0x00000216,
    /// <summary>"except if it is of the <specific> form type" (InfoPath).</summary>
    SpecificInfoPathFormException = 0x00000218,
    /// <summary>"except if it is from RSS Feeds with <specified text> in the title"</summary>
    FromRSSFeedsWithSpecifiedTextInTitleException = 0x00000219,
    /// <summary>"except if it is assigned to any category"</summary>
    AssignedToAnyCategoryException = 0x0000021A,
    /// <summary>"except from any RSS Feed"</summary>
    FromAnyRSSFeedException = 0x0000021B,
}
