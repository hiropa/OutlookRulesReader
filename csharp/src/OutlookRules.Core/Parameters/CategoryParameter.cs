using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>Categories, stored as one string joined with ";" (spec §8.6).</summary>
public sealed class CategoryParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public string RawCategories { get; set; } = string.Empty;

    public CategoryParameter(params string[] categories)
    {
        RawCategories = string.Join(";", categories);
    }

    public CategoryParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        RawCategories = Text.VersionedString.Read(dataStream, version);
    }

    /// <summary>The categories, split on ";" (spec §8.6).</summary>
    public List<string> Categories
    {
        get
        {
            return RawCategories.Length == 0
                ? new List<string>()
                : new List<string>(RawCategories.Split(';'));
        }
        set => RawCategories = string.Join(";", value);
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        Text.VersionedString.Write(dataStream, RawCategories, version);
    }
}
