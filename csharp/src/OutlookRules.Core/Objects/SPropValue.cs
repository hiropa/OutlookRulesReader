using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Mapi;

namespace OutlookRulesReader.Core.Objects;

/// <summary>
/// A serialized MAPI SPropValue (spec §8.4): the property tag, dwAlignPad (uninitialised memory) and the 8-byte
/// value union (valueLow and valueHigh).
/// </summary>
public struct SPropValue
{
    public const int StructSize = 16;

    public SPropValue(PropertyTag propTag, uint alignPad, uint valueLow, uint valueHigh)
    {
        PropTag = propTag;
        AlignPad = alignPad;
        ValueLow = valueLow;
        ValueHigh = valueHigh;
    }

    public static SPropValue Read(DataStream dataStream)
    {
        var propTag = PropertyTag.Read(dataStream);
        uint alignPad = dataStream.ReadUInt32();
        uint valueLow = dataStream.ReadUInt32();
        uint valueHigh = dataStream.ReadUInt32();
        return new SPropValue(propTag, alignPad, valueLow, valueHigh);
    }

    public PropertyTag PropTag { get; set; }

    /// <summary>dwAlignPad: uninitialised memory; preserved when round-tripping.</summary>
    public uint AlignPad { get; set; }

    public uint ValueLow { get; set; }

    public uint ValueHigh { get; set; }
}
