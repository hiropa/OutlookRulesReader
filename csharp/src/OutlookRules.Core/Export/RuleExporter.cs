using System.Globalization;
using System.Text;
using OutlookRulesReader.Core.Parameters;

namespace OutlookRulesReader.Core.Export;

/// <summary>The export formats the GUI offers.</summary>
public enum ExportFormat
{
    Text,
    Markdown,
    Json,
    Csv,
}

/// <summary>Exports rules as readable text, Markdown, JSON or CSV. Kept GUI-independent so it is testable.</summary>
public static class RuleExporter
{
    public static string Export(OutlookRules rules, ExportFormat format)
    {
        return format switch
        {
            ExportFormat.Text => ExportText(rules),
            ExportFormat.Markdown => ExportMarkdown(rules),
            ExportFormat.Json => ExportJson(rules),
            ExportFormat.Csv => ExportCsv(rules),
            _ => throw new ArgumentOutOfRangeException(nameof(format)),
        };
    }

    public static string FileNameExtension(ExportFormat format)
    {
        return format switch
        {
            ExportFormat.Markdown => "md",
            ExportFormat.Json => "json",
            ExportFormat.Csv => "csv",
            _ => "txt",
        };
    }

    private static string ExportText(OutlookRules rules)
    {
        var builder = new StringBuilder();
        for (int index = 0; index < rules.Rules.Count; index++)
        {
            var rule = rules.Rules[index];
            builder.AppendLine($"[{index + 1}] {rule.Name}{(rule.Enabled ? string.Empty : " (deaktiviert / disabled)")}");
            builder.AppendLine(rule.Text);
            foreach (var section in new[]
                     {
                         ("Conditions", rule.Conditions),
                         ("Actions", rule.Actions),
                         ("Exceptions", rule.Exceptions),
                     })
            {
                foreach (var element in section.Item2)
                {
                    builder.AppendLine($"  {section.Item1}: {element.Text}");
                }
            }

            builder.AppendLine();
        }

        return builder.ToString();
    }

    private static string ExportMarkdown(OutlookRules rules)
    {
        var builder = new StringBuilder();
        builder.AppendLine("# Outlook Rules");
        builder.AppendLine();
        for (int index = 0; index < rules.Rules.Count; index++)
        {
            var rule = rules.Rules[index];
            builder.AppendLine($"## {index + 1}. {rule.Name}{(rule.Enabled ? string.Empty : " *(disabled)*")}");
            builder.AppendLine();
            builder.AppendLine("```");
            builder.AppendLine(rule.Text);
            builder.AppendLine("```");
            builder.AppendLine();
            builder.AppendLine("| Kind | Element |");
            builder.AppendLine("|---|---|");
            foreach (var section in new[]
                     {
                         ("Condition", rule.Conditions),
                         ("Action", rule.Actions),
                         ("Exception", rule.Exceptions),
                     })
            {
                foreach (var element in section.Item2)
                {
                    builder.AppendLine($"| {section.Item1} | {EscapeMarkdown(element.Text)} |");
                }
            }

            if (rule.UnparsedReason is not null)
            {
                builder.AppendLine();
                builder.AppendLine($"> Elements not read: {rule.UnparsedReason.Message}");
            }

            builder.AppendLine();
        }

        return builder.ToString();
    }

    private static string EscapeMarkdown(string text) => text.Replace("|", "\\|");

    private static string ExportJson(OutlookRules rules)
    {
        // Written with the standard library's Utf8JsonWriter: no external packages.
        using var stream = new MemoryStream();
        using (var writer = new System.Text.Json.Utf8JsonWriter(stream, new System.Text.Json.JsonWriterOptions { Indented = true }))
        {
            writer.WriteStartObject();
            writer.WritePropertyName("rules");
            writer.WriteStartArray();
            foreach (var rule in rules.Rules)
            {
                writer.WriteStartObject();
                writer.WritePropertyName("name");
                writer.WriteStringValue(rule.Name);
                writer.WritePropertyName("enabled");
                writer.WriteBooleanValue(rule.Enabled);
                writer.WritePropertyName("unparsedReason");
                writer.WriteStringValue(rule.UnparsedReason?.Message);
                writer.WritePropertyName("conditions");
                WriteElements(writer, rule.Conditions);
                writer.WritePropertyName("actions");
                WriteElements(writer, rule.Actions);
                writer.WritePropertyName("exceptions");
                WriteElements(writer, rule.Exceptions);
                writer.WriteEndObject();
            }

            writer.WriteEndArray();
            writer.WriteEndObject();
        }

        return Encoding.UTF8.GetString(stream.ToArray());
    }

    private static void WriteElements(System.Text.Json.Utf8JsonWriter writer, IEnumerable<RuleElement> elements)
    {
        writer.WriteStartArray();
        foreach (var element in elements)
        {
            writer.WriteStartObject();
            writer.WritePropertyName("identifier");
            writer.WriteStringValue(element.Identifier.ToString());
            writer.WritePropertyName("text");
            writer.WriteStringValue(element.Text);
            writer.WritePropertyName("parameters");
            writer.WriteStartArray();
            foreach (var parameter in element.Parameters)
            {
                writer.WriteStringValue(DescribeParameter(parameter));
            }

            writer.WriteEndArray();
            writer.WriteEndObject();
        }

        writer.WriteEndArray();
    }

    private static string DescribeParameter(RuleParameter parameter)
    {
        return parameter switch
        {
            StringParameter stringParameter => stringParameter.Value,
            FolderParameter folderParameter => folderParameter.FolderName,
            CategoryParameter categoryParameter => categoryParameter.RawCategories,
            AddressParameter addressParameter => string.Join(", ", addressParameter.Recipients.Select(
                recipient => recipient.DisplayName ?? recipient.SmtpAddress ?? recipient.EmailAddress ?? "?")),
            _ => ToHex(parameter.SerializedData),
        };
    }

    private static string ExportCsv(OutlookRules rules)
    {
        var builder = new StringBuilder();
        builder.AppendLine("Rule,Kind,Element,Parameters,Enabled");
        foreach (var rule in rules.Rules)
        {
            foreach (var section in new[]
                     {
                         ("Condition", rule.Conditions),
                         ("Action", rule.Actions),
                         ("Exception", rule.Exceptions),
                     })
            {
                foreach (var element in section.Item2)
                {
                    builder.AppendLine(string.Join(
                        ",",
                        Csv(rule.Name),
                        Csv(section.Item1),
                        Csv(element.Identifier.ToString()),
                        Csv(string.Join("; ", element.Parameters.Select(DescribeParameter))),
                        Csv(rule.Enabled ? "1" : "0")));
                }
            }
        }

        return builder.ToString();
    }

    private static string Csv(string value)
    {
        return "\"" + value.Replace("\"", "\"\"") + "\"";
    }

    public static string ToHex(byte[] bytes)
    {
        var builder = new StringBuilder(bytes.Length * 2);
        foreach (byte b in bytes)
        {
            builder.Append(b.ToString("x2", CultureInfo.InvariantCulture));
        }

        return builder.ToString();
    }
}
