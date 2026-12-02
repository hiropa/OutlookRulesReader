using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Mapi;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "marked as <sensitivity>" condition and "mark it as <sensitivity>" action (spec §8.8).</summary>
public sealed class SensitivityParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public uint RawSensitivity { get; set; }

    /// <summary>The value of RawSensitivity, or null if it isn't a known value. Setting null leaves RawSensitivity unchanged.</summary>
    public MessageSensitivity? Sensitivity
    {
        get => Enum.IsDefined(typeof(MessageSensitivity), RawSensitivity) ? (MessageSensitivity)RawSensitivity : null;
        set
        {
            if (value.HasValue)
            {
                RawSensitivity = (uint)value.Value;
            }
        }
    }

    public SensitivityParameter(MessageSensitivity sensitivity)
    {
        RawSensitivity = (uint)sensitivity;
    }

    public SensitivityParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        RawSensitivity = dataStream.ReadUInt32();
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        dataStream.WriteUInt32(RawSensitivity);
    }
}
