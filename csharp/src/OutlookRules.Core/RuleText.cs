using System.Globalization;
using OutlookRulesReader.Core.Parameters;

namespace OutlookRulesReader.Core;

/// <summary>Describes rules and elements in Outlook's Rules Wizard wording (spec §7).</summary>
public static class RuleText
{
    /// <summary>
    /// How Outlook's Rules Wizard words the element, with its value in asterisks, such as "from *people or public
    /// group*" (spec §7). Exceptions use the wording of their condition.
    /// </summary>
    public static string TextTemplate(RuleElementIdentifier identifier)
    {
        switch (identifier)
        {
            case RuleElementIdentifier.EventFlags: return "apply this rule *after the message arrives*";
            case RuleElementIdentifier.ItemType: return "for each *message*";
            case RuleElementIdentifier.NameInToBoxCondition: return "where my name is in the To box";
            case RuleElementIdentifier.SentOnlyToMeCondition: return "sent only to me";
            case RuleElementIdentifier.NameNotInToBoxCondition: return "where my name is not in the To box";
            case RuleElementIdentifier.FromCondition: return "from *people or public group*";
            case RuleElementIdentifier.SentToCondition: return "sent to *people or public group*";
            case RuleElementIdentifier.SpecificWordsInSubjectCondition: return "with *specific words* in the subject";
            case RuleElementIdentifier.SpecificWordsInBodyCondition: return "with *specific words* in the body";
            case RuleElementIdentifier.SpecificWordsInSubjectOrBodyCondition: return "with *specific words* in the subject or body";
            case RuleElementIdentifier.FlaggedForActionCondition: return "flagged for *action*";
            case RuleElementIdentifier.ImportanceCondition: return "marked as *importance*";
            case RuleElementIdentifier.SensitivityCondition: return "marked as *sensitivity*";
            case RuleElementIdentifier.NameInToBoxMeetingCondition: return "where my name is in the To box and it is a meeting";
            case RuleElementIdentifier.NameNotInToBoxMeetingCondition: return "where my name is not in the To box and it is a meeting";
            case RuleElementIdentifier.AssignedToCategoryCondition: return "assigned to *category* category";
            case RuleElementIdentifier.SentToAsCcCondition: return "sent to *people or public group* as Cc";
            case RuleElementIdentifier.SentToAlternateCondition: return "sent to *people or public group*";
            case RuleElementIdentifier.AutomaticReplyCondition: return "which is an automatic reply";
            case RuleElementIdentifier.HasAttachmentCondition: return "which has an attachment";
            case RuleElementIdentifier.WithSelectedPropertiesOfDocumentOrFormsCondition: return "with *selected properties* of documents or forms";
            case RuleElementIdentifier.SizeInSpecificRangeCondition: return "with a size *in a specific range*";
            case RuleElementIdentifier.ReceivedInSpecificDateSpanCondition: return "received *in a specific date span*";
            case RuleElementIdentifier.NameInCcBoxCondition: return "where my name is in the Cc box";
            case RuleElementIdentifier.NameInToOrCcBoxCondition: return "where my name is in the To or Cc box";
            case RuleElementIdentifier.UsesFormCondition: return "uses the *form name* form";
            case RuleElementIdentifier.SpecificWordsInRecipientsAddressCondition: return "with *specific words* in the recipient's address";
            case RuleElementIdentifier.SpecificWordsInSendersAddressCondition: return "with *specific words* in the sender's address";
            case RuleElementIdentifier.NetFoldersCondition: return "use Net Folders";
            case RuleElementIdentifier.SpecificWordsInMessageHeaderCondition: return "with *specific words* in the message header";
            case RuleElementIdentifier.ExceptionListCondition: return "from senders on my *Exception List*";
            case RuleElementIdentifier.LegacyJunkCondition:
            case RuleElementIdentifier.JunkCondition: return "suspected to be junk e-mail or from *Junk Senders*";
            case RuleElementIdentifier.AdultCondition: return "containing adult content or from *Adult Content Senders*";
            case RuleElementIdentifier.RelevanceInSpecificRangeCondition: return "with a relevance *in a specific range*";
            case RuleElementIdentifier.ThroughSpecifiedAccountCondition: return "through the *specified* account";
            case RuleElementIdentifier.OnThisComputerOnlyCondition: return "on this computer only";
            case RuleElementIdentifier.SenderInSpecifiedAddressBookCondition: return "sender is in *specified* Address Book";
            case RuleElementIdentifier.WhichIsAMeetingInvitationOrInviteCondition: return "which is a meeting invitation or update";
            case RuleElementIdentifier.AlertCondition: return "which is an *Alert E-mail*";
            case RuleElementIdentifier.SpecificInfoPathFormCondition: return "of the *specific* form type (InfoPath)";
            case RuleElementIdentifier.FromRSSFeedsWithSpecifiedTextInTitleCondition: return "from RSS feeds with *specified text* in the title";
            case RuleElementIdentifier.AssignedToAnyCategoryCondition: return "assigned to any category";
            case RuleElementIdentifier.FromAnyRSSFeedCondition: return "from any RSS feed";
            case RuleElementIdentifier.MoveToFolderAction: return "move it to the *specified* folder";
            case RuleElementIdentifier.DeleteAction: return "delete it";
            case RuleElementIdentifier.ForwardAction: return "forward it to *people or public group*";
            case RuleElementIdentifier.ReplyUsingTemplateAction: return "reply using *a specific template*";
            case RuleElementIdentifier.DisplayMessageInNewItemAlertWindowAction: return "display *a specific message* in the New Item Alert window";
            case RuleElementIdentifier.FlagAction: return "flag message for *action in a number of days*";
            case RuleElementIdentifier.ClearFlagAction: return "clear the Message flag";
            case RuleElementIdentifier.AssignToCategoryAction: return "assign it to the *category* category";
            case RuleElementIdentifier.PlaySoundAction: return "play *a sound*";
            case RuleElementIdentifier.MarkImportanceAction: return "mark it as *importance*";
            case RuleElementIdentifier.MarkSensitivityAction: return "mark it as *sensitivity*";
            case RuleElementIdentifier.MoveCopyToFolderAction: return "move a copy to the *specified* folder";
            case RuleElementIdentifier.NotifyReadAction: return "notify me when it is read";
            case RuleElementIdentifier.NotifyDeliveredAction: return "notify me when it is delivered";
            case RuleElementIdentifier.CcAction: return "Cc the message to *people or public group*";
            case RuleElementIdentifier.DeferDeliveryAction: return "defer delivery by *a number of* minutes";
            case RuleElementIdentifier.PerformCustomActionAction: return "perform *a custom action*";
            case RuleElementIdentifier.NetFoldersAction: return "use Net Folders";
            case RuleElementIdentifier.UnusedAction: return "unused";
            case RuleElementIdentifier.StopProcessingMoreRulesAction: return "stop processing more rules";
            case RuleElementIdentifier.DoNotSearchForCommercialOrAdultContentAction: return "do not search message for commercial or adult content";
            case RuleElementIdentifier.RedirectAction: return "redirect it to *people or public group*";
            case RuleElementIdentifier.AddToRelevanceAction: return "add *number* to relevance";
            case RuleElementIdentifier.ServerReplyAction: return "have server reply using *a specific message*";
            case RuleElementIdentifier.ForwardAsAttachmentAction: return "forward it to *people or public group* as an attachment";
            case RuleElementIdentifier.PrintAction: return "print it";
            case RuleElementIdentifier.StartApplicationAction: return "start *application*";
            case RuleElementIdentifier.PermanentlyDeleteAction: return "permanently delete it";
            case RuleElementIdentifier.RunScriptAction: return "run *a script*";
            case RuleElementIdentifier.MarkAsReadAction: return "mark it as read";
            case RuleElementIdentifier.HiddenServerReplyAction: return "have server reply using *a specific message*";
            case RuleElementIdentifier.DotNetNotificationAction: return "notify me using a .NET notification";
            case RuleElementIdentifier.DisplayDesktopAlertAction: return "display a Desktop Alert";
            case RuleElementIdentifier.FlagColorAction: return "flag message with *a colored flag*";
            case RuleElementIdentifier.FlagForFollowUpAction: return "flag message for *follow up at this time*";
            case RuleElementIdentifier.ClearCategoriesAction: return "clear message's categories";
            case RuleElementIdentifier.ApplyRetentionPolicyAction: return "apply retention policy: *retention policy*";
            case RuleElementIdentifier.NameInToBoxException: return "where my name is in the To box";
            case RuleElementIdentifier.SentOnlyToMeException: return "sent only to me";
            case RuleElementIdentifier.NameNotInToBoxException: return "where my name is not in the To box";
            case RuleElementIdentifier.FromException: return "from *people or public group*";
            case RuleElementIdentifier.SentToException: return "sent to *people or public group*";
            case RuleElementIdentifier.SpecificWordsInSubjectException: return "with *specific words* in the subject";
            case RuleElementIdentifier.SpecificWordsInBodyException: return "with *specific words* in the body";
            case RuleElementIdentifier.SpecificWordsInSubjectOrBodyException: return "with *specific words* in the subject or body";
            case RuleElementIdentifier.FlaggedForActionException: return "flagged for *action*";
            case RuleElementIdentifier.ImportanceException: return "marked as *importance*";
            case RuleElementIdentifier.SensitivityException: return "marked as *sensitivity*";
            case RuleElementIdentifier.NameInToBoxMeetingException: return "where my name is in the To box and it is a meeting";
            case RuleElementIdentifier.NameNotInToBoxMeetingException: return "where my name is not in the To box and it is a meeting";
            case RuleElementIdentifier.AssignedToCategoryException: return "assigned to *category* category";
            case RuleElementIdentifier.SentToAsCcException: return "sent to *people or public group* as Cc";
            case RuleElementIdentifier.SentToAlternateException: return "sent to *people or public group*";
            case RuleElementIdentifier.AutomaticReplyException: return "which is an automatic reply";
            case RuleElementIdentifier.HasAttachmentException: return "which has an attachment";
            case RuleElementIdentifier.WithSelectedPropertiesOfDocumentOrFormsException: return "with *selected properties* of documents or forms";
            case RuleElementIdentifier.SizeInSpecificRangeException: return "with a size *in a specific range*";
            case RuleElementIdentifier.ReceivedInSpecificDateSpanException: return "received *in a specific date span*";
            case RuleElementIdentifier.NameInCcBoxException: return "where my name is in the Cc box";
            case RuleElementIdentifier.NameInToOrCcBoxException: return "where my name is in the To or Cc box";
            case RuleElementIdentifier.UsesFormException: return "uses the *form name* form";
            case RuleElementIdentifier.SpecificWordsInRecipientsAddressException: return "with *specific words* in the recipient's address";
            case RuleElementIdentifier.SpecificWordsInSendersAddressException: return "with *specific words* in the sender's address";
            case RuleElementIdentifier.SpecificWordsInMessageHeaderException: return "with *specific words* in the message header";
            case RuleElementIdentifier.ThroughSpecifiedAccountException: return "through the *specified* account";
            case RuleElementIdentifier.SenderInSpecifiedAddressBookException: return "sender is in *specified* Address Book";
            case RuleElementIdentifier.WhichIsAMeetingInvitationOrInviteException: return "which is a meeting invitation or update";
            case RuleElementIdentifier.SpecificInfoPathFormException: return "of the *specific* form type (InfoPath)";
            case RuleElementIdentifier.FromRSSFeedsWithSpecifiedTextInTitleException: return "from RSS feeds with *specified text* in the title";
            case RuleElementIdentifier.AssignedToAnyCategoryException: return "assigned to any category";
            case RuleElementIdentifier.FromAnyRSSFeedException: return "from any RSS feed";
            default: return identifier.ToString();
        }
    }

    /// <summary>
    /// The element as Outlook's Rules Wizard words it, with its value filled in, such as "from Hugh Bellamy" or
    /// "move it to the Invoices folder". Exceptions are worded as their condition; Rule.Text adds "except".
    /// </summary>
    public static string Describe(RuleElement element)
    {
        string template = TextTemplate(element.Identifier);
        int start = template.IndexOf('*');
        if (start < 0)
        {
            return template;
        }

        int end = template.IndexOf('*', start + 1);
        if (end < 0)
        {
            return template;
        }

        string placeholder = template[(start + 1)..end];
        string? valueText = ValueText(element);
        return template[..start] + (valueText ?? placeholder) + template[(end + 1)..];
    }

    /// <summary>The element's value in words, or null if it has none to show.</summary>
    private static string? ValueText(RuleElement element)
    {
        bool isAction = (uint)element.Identifier >= 300 && (uint)element.Identifier < 400;

        if (element.Parameter is AddressParameter address)
        {
            var names = address.Recipients
                .Select(recipient => recipient.DisplayName ?? recipient.SmtpAddress ?? recipient.EmailAddress)
                .OfType<string>()
                .ToList();
            return names.Count == 0 ? null : string.Join(address.MatchAny ? " or " : " and ", names);
        }

        if (element.Parameter is StringParameter)
        {
            var words = element.Parameters.OfType<StringParameter>().Select(parameter => parameter.Value).ToList();
            return words.Count == 0 ? null : string.Join(" or ", words.Select(word => $"'{word}'"));
        }

        if (element.Parameter is FlaggedForActionParameter flaggedForAction)
        {
            return flaggedForAction.Action;
        }

        if (element.Parameter is FlagParameter flag)
        {
            return flag.Days switch
            {
                0 => flag.Action,
                1 => $"{flag.Action} in 1 day",
                _ => $"{flag.Action} in {flag.Days} days",
            };
        }

        if (element.Parameter is ImportanceParameter importance)
        {
            var importances = new[] { "Low", "Normal", "High" };
            return (uint)importance.RawImportance < (uint)importances.Length
                ? importances[importance.RawImportance]
                : $"importance {importance.RawImportance}";
        }

        if (element.Parameter is SensitivityParameter sensitivity)
        {
            var sensitivities = new[] { "Normal", "Personal", "Private", "Confidential" };
            return (uint)sensitivity.RawSensitivity < (uint)sensitivities.Length
                ? sensitivities[sensitivity.RawSensitivity]
                : $"sensitivity {sensitivity.RawSensitivity}";
        }

        if (element.Parameter is CategoryParameter category)
        {
            var categories = category.Categories;
            return categories.Count == 0 ? null : string.Join(isAction ? " and " : " or ", categories);
        }

        if (element.Parameter is SizeParameter size)
        {
            return (size.Minimum, size.Maximum) switch
            {
                (0, 0) => null,
                (_, 0) => $"of at least {size.Minimum} KB",
                (0, _) => $"of at most {size.Maximum} KB",
                _ => $"between {size.Minimum} KB and {size.Maximum} KB",
            };
        }

        if (element.Parameter is TimeParameter time)
        {
            var parts = new List<string>();
            if (time.HasAfter)
            {
                parts.Add($"after {Format(time.After.Date)}");
            }

            if (time.HasBefore)
            {
                parts.Add($"before {Format(time.Before.Date)}");
            }

            return parts.Count == 0 ? null : string.Join(" and ", parts);
        }

        if (element.Parameter is FormTypeParameter formType)
        {
            return formType.Name;
        }

        if (element.Parameter is RelevanceRangeParameter relevanceRange)
        {
            return $"between {relevanceRange.Minimum} and {relevanceRange.Maximum}";
        }

        if (element.Parameter is AccountParameter account)
        {
            return account.AccountName;
        }

        if (element.Parameter is AddressBookParameter addressBook)
        {
            return addressBook.Name;
        }

        if (element.Parameter is FolderParameter folder)
        {
            return folder.FolderName;
        }

        if (element.Parameter is PathParameter path)
        {
            return path.Path;
        }

        if (element.Parameter is MessageParameter message)
        {
            return $"'{message.Message}'";
        }

        if (element.Parameter is CustomActionParameter customAction)
        {
            return customAction.Name;
        }

        if (element.Parameter is DeferParameter defer)
        {
            return $"{defer.Minutes}";
        }

        if (element.Parameter is RelevanceParameter relevance)
        {
            return $"{relevance.Value}";
        }

        if (element.Parameter is TemplateParameter template)
        {
            return template.Name;
        }

        if (element.Parameter is ScriptParameter script)
        {
            return script.Name;
        }

        if (element.Parameter is FlagColorParameter flagColor)
        {
            // PR_FLAG_ICON values (spec §8.29).
            var colors = new[] { "no", "a purple", "an orange", "a green", "a yellow", "a blue", "a red" };
            return flagColor.Color < (uint)colors.Length ? $"{colors[flagColor.Color]} flag" : $"flag colour {flagColor.Color}";
        }

        if (element.Parameter is FlagForFollowUpParameter followUp)
        {
            string when = followUp.FollowUp switch
            {
                FollowUp.Today => "Today",
                FollowUp.Tomorrow => "Tomorrow",
                FollowUp.ThisWeek => "This Week",
                FollowUp.NextWeek => "Next Week",
                FollowUp.ThisMonth => "This Month",
                FollowUp.NextMonth => "Next Month",
                FollowUp.NoDate => "No Date",
                FollowUp.Completed => "Complete",
                null => $"follow-up {followUp.RawFollowUp}",
                _ => followUp.FollowUp.ToString() ?? string.Empty,
            };
            return $"{followUp.Action} {when}";
        }

        if (element.Parameter is RetentionPolicyParameter retentionPolicy)
        {
            return retentionPolicy.Name;
        }

        return null;
    }

    /// <summary>A date without its time, as Outlook shows it: Outlook stores "after 26 Oct" as 23:59 on 26 Oct.</summary>
    private static string Format(DateTime date)
    {
        return date.ToString("d MMM yyyy", CultureInfo.InvariantCulture);
    }

    /// <summary>
    /// The rule as Outlook's Rules Wizard describes it, one line per element: when it runs, its conditions (joined
    /// with "and"), its actions (joined with "and") and its exceptions (joined with "or"). For example:
    ///
    ///     Apply this rule after the message arrives
    ///     from Hugh Bellamy
    ///     and with 'invoice' in the subject
    ///     move it to the Invoices folder
    ///     except if it has an attachment
    /// </summary>
    public static string DescribeRule(Rule rule)
    {
        var lines = new List<string>();

        var events = new[]
        {
            (RuleEventFlags.AfterReceived, "after the message arrives"),
            (RuleEventFlags.AfterSent, "after I send the message"),
            (RuleEventFlags.AfterServerReceived, "after the server receives the message"),
        };
        var when = events.Where(@event => rule.EventFlags.HasFlag(@event.Item1)).Select(@event => @event.Item2).ToList();
        lines.Add("Apply this rule " + (when.Count == 0 ? "(never)" : string.Join(" or ", when)));

        for (int index = 0; index < rule.Conditions.Count; index++)
        {
            lines.Add((index == 0 ? "" : "and ") + rule.Conditions[index].Text);
        }

        for (int index = 0; index < rule.Actions.Count; index++)
        {
            lines.Add((index == 0 ? "" : "and ") + rule.Actions[index].Text);
        }

        for (int index = 0; index < rule.Exceptions.Count; index++)
        {
            lines.Add((index == 0 ? "except " : "or except ") + ExceptionText(rule.Exceptions[index].Text));
        }

        if (rule.UnparsedReason is not null)
        {
            lines.Add($"(elements not read: {rule.UnparsedReason.Message})");
        }

        return string.Join("\n", lines);
    }

    /// <summary>
    /// Turns a condition's wording into an exception's: "which has an attachment" becomes "if it has an attachment",
    /// "with 'x' in the subject" becomes "if the subject contains 'x'", and "from A" becomes "if from A".
    /// </summary>
    private static string ExceptionText(string condition)
    {
        if (condition.StartsWith("which ", StringComparison.Ordinal))
        {
            return "if it " + condition["which ".Length..];
        }

        if (condition.StartsWith("marked as ", StringComparison.Ordinal)
            || condition.StartsWith("assigned to ", StringComparison.Ordinal)
            || condition.StartsWith("flagged for ", StringComparison.Ordinal))
        {
            return "if it is " + condition;
        }

        if (condition.StartsWith("received ", StringComparison.Ordinal))
        {
            return "if it was " + condition;
        }

        if (condition.StartsWith("uses ", StringComparison.Ordinal))
        {
            return "if it " + condition;
        }

        if (condition.StartsWith("with a size ", StringComparison.Ordinal))
        {
            return "if it has a size " + condition["with a size ".Length..];
        }

        if (condition.StartsWith("with ", StringComparison.Ordinal))
        {
            int position = condition.LastIndexOf(" in the ", StringComparison.Ordinal);
            if (position >= 0)
            {
                string words = condition["with ".Length..position];
                string field = condition[(position + " in the ".Length)..];
                return $"if the {field} contains {words}";
            }

            return "if it has " + condition["with ".Length..];
        }

        if (condition.StartsWith("of the ", StringComparison.Ordinal))
        {
            return "if it is " + condition;
        }

        if (condition.StartsWith("where ", StringComparison.Ordinal) || condition.StartsWith("through ", StringComparison.Ordinal))
        {
            return condition;
        }

        return "if " + condition;
    }
}
