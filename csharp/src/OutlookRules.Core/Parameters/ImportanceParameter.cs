using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Mapi;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "marked as <importance>" condition and "mark it as <importance>" action (spec §8.7).</summary>
public sealed class ImportanceParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public uint RawImportance { get; set; }

    /// <summary>The value of RawImportance, or null if it isn't a known value. Setting null leaves RawImportance unchanged.</summary>
    public MessageImportance? Importance
    {
        get => Enum.IsDefined(typeof(MessageImportance), RawImportance) ? (MessageImportance)RawImportance : null;
        set
        {
            if (value.HasValue)
            {
                RawImportance = (uint)value.Value;
            }
        }
    }

    public ImportanceParameter(MessageImportance importance)
    {
        RawImportance = (uint)importance;
    }

    public ImportanceParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        RawImportance = dataStream.ReadUInt32();
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        dataStream.WriteUInt32(RawImportance);
    }
}
