using OutlookRulesReader.Core.Errors;
using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Parameters;

namespace OutlookRulesReader.Core;

/// <summary>
/// Information about a rule element identifier: the type of its parameters and the oldest format that can store it
/// (spec §7 and §8).
/// </summary>
public static class RuleElementIdentifierInfo
{
    /// <summary>
    /// The type of the element's parameters, or null if the element takes none (spec §7 and §8).
    /// </summary>
    public static Type? ParameterType(RuleElementIdentifier identifier)
    {
        switch (identifier)
        {
            case RuleElementIdentifier.EventFlags:
                return typeof(EventParameter);
            case RuleElementIdentifier.ItemType:
                return typeof(ItemTypeParameter);
            case RuleElementIdentifier.FromCondition:
            case RuleElementIdentifier.SentToCondition:
            case RuleElementIdentifier.SentToAsCcCondition:
            case RuleElementIdentifier.SentToAlternateCondition:
            case RuleElementIdentifier.ForwardAction:
            case RuleElementIdentifier.CcAction:
            case RuleElementIdentifier.RedirectAction:
            case RuleElementIdentifier.ForwardAsAttachmentAction:
            case RuleElementIdentifier.FromException:
            case RuleElementIdentifier.SentToException:
            case RuleElementIdentifier.SentToAsCcException:
            case RuleElementIdentifier.SentToAlternateException:
                return typeof(AddressParameter);
            case RuleElementIdentifier.SpecificWordsInSubjectCondition:
            case RuleElementIdentifier.SpecificWordsInBodyCondition:
            case RuleElementIdentifier.SpecificWordsInSubjectOrBodyCondition:
            case RuleElementIdentifier.SpecificWordsInRecipientsAddressCondition:
            case RuleElementIdentifier.SpecificWordsInSendersAddressCondition:
            case RuleElementIdentifier.SpecificWordsInMessageHeaderCondition:
            case RuleElementIdentifier.FromRSSFeedsWithSpecifiedTextInTitleCondition:
            case RuleElementIdentifier.HiddenServerReplyAction:
            case RuleElementIdentifier.SpecificWordsInSubjectException:
            case RuleElementIdentifier.SpecificWordsInBodyException:
            case RuleElementIdentifier.SpecificWordsInSubjectOrBodyException:
            case RuleElementIdentifier.SpecificWordsInRecipientsAddressException:
            case RuleElementIdentifier.SpecificWordsInSendersAddressException:
            case RuleElementIdentifier.SpecificWordsInMessageHeaderException:
            case RuleElementIdentifier.FromRSSFeedsWithSpecifiedTextInTitleException:
                return typeof(StringParameter);
            case RuleElementIdentifier.FlaggedForActionCondition:
            case RuleElementIdentifier.FlaggedForActionException:
                return typeof(FlaggedForActionParameter);
            case RuleElementIdentifier.ImportanceCondition:
            case RuleElementIdentifier.MarkImportanceAction:
            case RuleElementIdentifier.ImportanceException:
                return typeof(ImportanceParameter);
            case RuleElementIdentifier.SensitivityCondition:
            case RuleElementIdentifier.MarkSensitivityAction:
            case RuleElementIdentifier.SensitivityException:
                return typeof(SensitivityParameter);
            case RuleElementIdentifier.AssignedToCategoryCondition:
            case RuleElementIdentifier.AssignToCategoryAction:
            case RuleElementIdentifier.AssignedToCategoryException:
                return typeof(CategoryParameter);
            case RuleElementIdentifier.WithSelectedPropertiesOfDocumentOrFormsCondition:
            case RuleElementIdentifier.WithSelectedPropertiesOfDocumentOrFormsException:
                return typeof(FormParameter);
            case RuleElementIdentifier.SizeInSpecificRangeCondition:
            case RuleElementIdentifier.SizeInSpecificRangeException:
                return typeof(SizeParameter);
            case RuleElementIdentifier.ReceivedInSpecificDateSpanCondition:
            case RuleElementIdentifier.ReceivedInSpecificDateSpanException:
                return typeof(TimeParameter);
            case RuleElementIdentifier.UsesFormCondition:
            case RuleElementIdentifier.SpecificInfoPathFormCondition:
            case RuleElementIdentifier.UsesFormException:
            case RuleElementIdentifier.SpecificInfoPathFormException:
                return typeof(FormTypeParameter);
            case RuleElementIdentifier.ExceptionListCondition:
            case RuleElementIdentifier.LegacyJunkCondition:
            case RuleElementIdentifier.JunkCondition:
            case RuleElementIdentifier.AdultCondition:
                return typeof(SendersListParameter);
            case RuleElementIdentifier.RelevanceInSpecificRangeCondition:
                return typeof(RelevanceRangeParameter);
            case RuleElementIdentifier.ThroughSpecifiedAccountCondition:
            case RuleElementIdentifier.ThroughSpecifiedAccountException:
                return typeof(AccountParameter);
            case RuleElementIdentifier.OnThisComputerOnlyCondition:
                return typeof(ProfileStampParameter);
            case RuleElementIdentifier.SenderInSpecifiedAddressBookCondition:
            case RuleElementIdentifier.SenderInSpecifiedAddressBookException:
                return typeof(AddressBookParameter);
            case RuleElementIdentifier.AlertCondition:
                return typeof(AlertParameter);
            case RuleElementIdentifier.FromAnyRSSFeedCondition:
            case RuleElementIdentifier.FromAnyRSSFeedException:
                return typeof(ReservedParameter);
            case RuleElementIdentifier.MoveToFolderAction:
            case RuleElementIdentifier.MoveCopyToFolderAction:
                return typeof(FolderParameter);
            case RuleElementIdentifier.ReplyUsingTemplateAction:
            case RuleElementIdentifier.PlaySoundAction:
            case RuleElementIdentifier.StartApplicationAction:
                return typeof(PathParameter);
            case RuleElementIdentifier.DisplayMessageInNewItemAlertWindowAction:
                return typeof(MessageParameter);
            case RuleElementIdentifier.FlagAction:
                return typeof(FlagParameter);
            case RuleElementIdentifier.DeferDeliveryAction:
                return typeof(DeferParameter);
            case RuleElementIdentifier.PerformCustomActionAction:
                return typeof(CustomActionParameter);
            case RuleElementIdentifier.AddToRelevanceAction:
                return typeof(RelevanceParameter);
            case RuleElementIdentifier.ServerReplyAction:
                return typeof(TemplateParameter);
            case RuleElementIdentifier.RunScriptAction:
                return typeof(ScriptParameter);
            case RuleElementIdentifier.FlagColorAction:
                return typeof(FlagColorParameter);
            case RuleElementIdentifier.FlagForFollowUpAction:
                return typeof(FlagForFollowUpParameter);
            case RuleElementIdentifier.ApplyRetentionPolicyAction:
                return typeof(RetentionPolicyParameter);
            default:
                return null;
        }
    }

    /// <summary>
    /// The oldest format that can store this element: the first version of Outlook that defines it (spec §7.3–§7.5).
    /// An exception is defined in the same versions as its condition.
    ///
    /// Outlook 2003's own export table (spec §9.4) agrees, except that it only exports the account condition and
    /// exception (0x00EE, 0x0214) for Outlook 2002 and later, although Outlook 2000 defines them.
    /// </summary>
    public static OutlookRulesVersion MinimumVersion(RuleElementIdentifier identifier)
    {
        return identifier switch
        {
            >= (RuleElementIdentifier)0x00E7 and <= (RuleElementIdentifier)0x00E9
                or (RuleElementIdentifier)0x00EB
                or (RuleElementIdentifier)0x00EC
                or >= (RuleElementIdentifier)0x0141 and <= (RuleElementIdentifier)0x0143
                or (RuleElementIdentifier)0x0213 => OutlookRulesVersion.Outlook98,
            (RuleElementIdentifier)0x00ED
                or (RuleElementIdentifier)0x00EE
                or >= (RuleElementIdentifier)0x0144 and <= (RuleElementIdentifier)0x014A
                or (RuleElementIdentifier)0x0214 => OutlookRulesVersion.Outlook2000,
            (RuleElementIdentifier)0x00EF
                or (RuleElementIdentifier)0x00F0
                or (RuleElementIdentifier)0x014B
                or (RuleElementIdentifier)0x014C
                or (RuleElementIdentifier)0x0215 => OutlookRulesVersion.Outlook2002,
            (RuleElementIdentifier)0x00F1
                or (RuleElementIdentifier)0x00F3
                or >= (RuleElementIdentifier)0x014D and <= (RuleElementIdentifier)0x0150
                or (RuleElementIdentifier)0x0216 => OutlookRulesVersion.Outlook2003,
            >= (RuleElementIdentifier)0x00F4 and <= (RuleElementIdentifier)0x00F7
                or (RuleElementIdentifier)0x0151
                or (RuleElementIdentifier)0x0152
                or >= (RuleElementIdentifier)0x0218 and <= (RuleElementIdentifier)0x021B => OutlookRulesVersion.Outlook2007,
            (RuleElementIdentifier)0x0153 => OutlookRulesVersion.Outlook2010,
            _ => OutlookRulesVersion.Outlook97,
        };
    }

    /// <summary>
    /// Whether a file in the format of version can store this element, so that the version of Outlook that reads
    /// it can load it. Outlook fails to load a whole file that contains an element it doesn't define (spec §7.3).
    /// </summary>
    public static bool IsSupported(RuleElementIdentifier identifier, OutlookRulesVersion version)
    {
        if (identifier is RuleElementIdentifier.HiddenServerReplyAction or RuleElementIdentifier.DotNetNotificationAction
            && version >= OutlookRulesVersion.Outlook2010)
        {
            // Outlook 2010 and later no longer define these.
            return false;
        }

        // Version-0 streams are written by Outlook 2003, which keeps the Outlook 98 elements in them but drops
        // anything that needs version 980413 or later (spec §3, §9.4).
        var effectiveVersion = version == OutlookRulesVersion.SignatureZero ? OutlookRulesVersion.Outlook98 : version;
        return MinimumVersion(identifier) <= effectiveVersion;
    }

    public static bool TryFromRaw(uint raw, out RuleElementIdentifier identifier)
    {
        if (Enum.IsDefined(typeof(RuleElementIdentifier), raw))
        {
            identifier = (RuleElementIdentifier)raw;
            return true;
        }

        identifier = default;
        return false;
    }

    /// <summary>Reads the parameters an element's identifier says follow.</summary>
    public static RuleParameter ReadParameter(RuleElementIdentifier identifier, DataStream dataStream, OutlookRulesVersion version)
    {
        switch (identifier)
        {
            case RuleElementIdentifier.EventFlags:
                return new EventParameter(dataStream, version);
            case RuleElementIdentifier.ItemType:
                return new ItemTypeParameter(dataStream, version);
            case RuleElementIdentifier.FromCondition:
            case RuleElementIdentifier.SentToCondition:
            case RuleElementIdentifier.SentToAsCcCondition:
            case RuleElementIdentifier.SentToAlternateCondition:
            case RuleElementIdentifier.ForwardAction:
            case RuleElementIdentifier.CcAction:
            case RuleElementIdentifier.RedirectAction:
            case RuleElementIdentifier.ForwardAsAttachmentAction:
            case RuleElementIdentifier.FromException:
            case RuleElementIdentifier.SentToException:
            case RuleElementIdentifier.SentToAsCcException:
            case RuleElementIdentifier.SentToAlternateException:
                return new AddressParameter(dataStream, version);
            case RuleElementIdentifier.SpecificWordsInSubjectCondition:
            case RuleElementIdentifier.SpecificWordsInBodyCondition:
            case RuleElementIdentifier.SpecificWordsInSubjectOrBodyCondition:
            case RuleElementIdentifier.SpecificWordsInRecipientsAddressCondition:
            case RuleElementIdentifier.SpecificWordsInSendersAddressCondition:
            case RuleElementIdentifier.SpecificWordsInMessageHeaderCondition:
            case RuleElementIdentifier.FromRSSFeedsWithSpecifiedTextInTitleCondition:
            case RuleElementIdentifier.HiddenServerReplyAction:
            case RuleElementIdentifier.SpecificWordsInSubjectException:
            case RuleElementIdentifier.SpecificWordsInBodyException:
            case RuleElementIdentifier.SpecificWordsInSubjectOrBodyException:
            case RuleElementIdentifier.SpecificWordsInRecipientsAddressException:
            case RuleElementIdentifier.SpecificWordsInSendersAddressException:
            case RuleElementIdentifier.SpecificWordsInMessageHeaderException:
            case RuleElementIdentifier.FromRSSFeedsWithSpecifiedTextInTitleException:
                return new StringParameter(dataStream, version);
            case RuleElementIdentifier.FlaggedForActionCondition:
            case RuleElementIdentifier.FlaggedForActionException:
                return new FlaggedForActionParameter(dataStream, version);
            case RuleElementIdentifier.ImportanceCondition:
            case RuleElementIdentifier.MarkImportanceAction:
            case RuleElementIdentifier.ImportanceException:
                return new ImportanceParameter(dataStream, version);
            case RuleElementIdentifier.SensitivityCondition:
            case RuleElementIdentifier.MarkSensitivityAction:
            case RuleElementIdentifier.SensitivityException:
                return new SensitivityParameter(dataStream, version);
            case RuleElementIdentifier.AssignedToCategoryCondition:
            case RuleElementIdentifier.AssignToCategoryAction:
            case RuleElementIdentifier.AssignedToCategoryException:
                return new CategoryParameter(dataStream, version);
            case RuleElementIdentifier.WithSelectedPropertiesOfDocumentOrFormsCondition:
            case RuleElementIdentifier.WithSelectedPropertiesOfDocumentOrFormsException:
                return new FormParameter(dataStream, version);
            case RuleElementIdentifier.SizeInSpecificRangeCondition:
            case RuleElementIdentifier.SizeInSpecificRangeException:
                return new SizeParameter(dataStream, version);
            case RuleElementIdentifier.ReceivedInSpecificDateSpanCondition:
            case RuleElementIdentifier.ReceivedInSpecificDateSpanException:
                return new TimeParameter(dataStream, version);
            case RuleElementIdentifier.UsesFormCondition:
            case RuleElementIdentifier.SpecificInfoPathFormCondition:
            case RuleElementIdentifier.UsesFormException:
            case RuleElementIdentifier.SpecificInfoPathFormException:
                return new FormTypeParameter(dataStream, version);
            case RuleElementIdentifier.ExceptionListCondition:
            case RuleElementIdentifier.LegacyJunkCondition:
            case RuleElementIdentifier.JunkCondition:
            case RuleElementIdentifier.AdultCondition:
                return new SendersListParameter(dataStream, version);
            case RuleElementIdentifier.RelevanceInSpecificRangeCondition:
                return new RelevanceRangeParameter(dataStream, version);
            case RuleElementIdentifier.ThroughSpecifiedAccountCondition:
            case RuleElementIdentifier.ThroughSpecifiedAccountException:
                return new AccountParameter(dataStream, version);
            case RuleElementIdentifier.OnThisComputerOnlyCondition:
                return new ProfileStampParameter(dataStream, version);
            case RuleElementIdentifier.SenderInSpecifiedAddressBookCondition:
            case RuleElementIdentifier.SenderInSpecifiedAddressBookException:
                return new AddressBookParameter(dataStream, version);
            case RuleElementIdentifier.AlertCondition:
                return new AlertParameter(dataStream, version);
            case RuleElementIdentifier.FromAnyRSSFeedCondition:
            case RuleElementIdentifier.FromAnyRSSFeedException:
                return new ReservedParameter(dataStream, version);
            case RuleElementIdentifier.MoveToFolderAction:
            case RuleElementIdentifier.MoveCopyToFolderAction:
                return new FolderParameter(dataStream, version);
            case RuleElementIdentifier.ReplyUsingTemplateAction:
            case RuleElementIdentifier.PlaySoundAction:
            case RuleElementIdentifier.StartApplicationAction:
                return new PathParameter(dataStream, version);
            case RuleElementIdentifier.DisplayMessageInNewItemAlertWindowAction:
                return new MessageParameter(dataStream, version);
            case RuleElementIdentifier.FlagAction:
                return new FlagParameter(dataStream, version);
            case RuleElementIdentifier.DeferDeliveryAction:
                return new DeferParameter(dataStream, version);
            case RuleElementIdentifier.PerformCustomActionAction:
                return new CustomActionParameter(dataStream, version);
            case RuleElementIdentifier.AddToRelevanceAction:
                return new RelevanceParameter(dataStream, version);
            case RuleElementIdentifier.ServerReplyAction:
                return new TemplateParameter(dataStream, version);
            case RuleElementIdentifier.RunScriptAction:
                return new ScriptParameter(dataStream, version);
            case RuleElementIdentifier.FlagColorAction:
                return new FlagColorParameter(dataStream, version);
            case RuleElementIdentifier.FlagForFollowUpAction:
                return new FlagForFollowUpParameter(dataStream, version);
            case RuleElementIdentifier.ApplyRetentionPolicyAction:
                return new RetentionPolicyParameter(dataStream, version);
            default:
                throw new OutlookRulesReadException(ReadErrorReason.UnexpectedParameter, element: identifier);
        }
    }
}
