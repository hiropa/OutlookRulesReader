using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Objects;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>
/// The "with <selected properties> of documents or forms" condition (spec §8.9): Outlook keeps the form names in
/// one ";"-joined string, then the document properties, then the message classes.
/// </summary>
public sealed class FormParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public List<string> Forms { get; set; } = new();

    public List<DocumentProperty> DocumentProperties { get; set; } = new();

    public List<string> Classes { get; set; } = new();

    public FormParameter(IList<string> forms, IList<DocumentProperty> documentProperties, IList<string> classes)
    {
        Forms = forms.ToList();
        DocumentProperties = documentProperties.ToList();
        Classes = classes.ToList();
    }

    public FormParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();

        string forms = Text.VersionedString.Read(dataStream, version);
        Forms = forms.Length == 0 ? new List<string>() : new List<string>(forms.Split(';'));

        uint numberOfDocumentProperties = Text.ArchiveCount.Read(dataStream);
        var documentProperties = new List<DocumentProperty>((int)Math.Min(numberOfDocumentProperties, (uint)dataStream.RemainingCount));
        for (uint i = 0; i < numberOfDocumentProperties; i++)
        {
            documentProperties.Add(new DocumentProperty(dataStream, version));
        }

        DocumentProperties = documentProperties;

        uint numberOfClasses = dataStream.ReadUInt32();
        var classes = new List<string>((int)Math.Min(numberOfClasses, (uint)dataStream.RemainingCount));
        for (uint i = 0; i < numberOfClasses; i++)
        {
            classes.Add(Text.ASCIIString.Read(dataStream).Value);
        }

        Classes = classes;
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);

        string formsValue = string.Join(";", Forms);
        Text.VersionedString.Write(dataStream, formsValue, version);

        Text.ArchiveCount.Write(dataStream, (uint)DocumentProperties.Count);
        foreach (var documentProperty in DocumentProperties)
        {
            documentProperty.Write(dataStream, version);
        }

        dataStream.WriteUInt32((uint)Classes.Count);
        foreach (string messageClass in Classes)
        {
            new Text.ASCIIString(messageClass).Write(dataStream);
        }
    }
}
