using OutlookRulesReader.Core.Errors;
using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Mapi;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Objects;

/// <summary>One property of a serialized MAPI ADRENTRY (spec §8.4).</summary>
public sealed class AdrEntryProperty
{
    public AdrEntryProperty(PropertyType type, ushort id, uint alignPad, uint valueHigh, object value)
    {
        Type = type;
        Id = id;
        AlignPad = alignPad;
        ValueHigh = valueHigh;
        Value = value;
    }

    public PropertyType Type { get; set; }

    public ushort Id { get; set; }

    /// <summary>dwAlignPad: uninitialised memory; preserved when round-tripping.</summary>
    public uint AlignPad { get; set; }

    public uint ValueHigh { get; set; }

    /// <summary>uint for Integer32 and ErrorCode, string for String and String8, byte[] for Binary, bool for Boolean.</summary>
    public object Value { get; set; }

    /// <summary>Whether the value is of the C# type that is used to represent the property type.</summary>
    public bool Accepts(object value)
    {
        return Type switch
        {
            PropertyType.Integer32 or PropertyType.ErrorCode => value is uint,
            PropertyType.String or PropertyType.String8 => value is string,
            PropertyType.Binary => value is byte[],
            PropertyType.Boolean => value is bool,
            _ => false,
        };
    }

    /// <summary>Infers the property type to use for a value that has no recorded type.</summary>
    public static PropertyType? InferredTypeFor(object value)
    {
        return value switch
        {
            uint number => number >= 0x80000000 ? PropertyType.ErrorCode : PropertyType.Integer32,
            string _ => PropertyType.String,
            byte[] _ => PropertyType.Binary,
            bool _ => PropertyType.Boolean,
            _ => null,
        };
    }
}

/// <summary>
/// A serialized MAPI ADRENTRY whose SPropValue array has its pointers replaced by offsets (spec §8.4).
/// </summary>
public sealed class AdrEntry
{
    public AdrEntry()
    {
        PropertyValues = new List<AdrEntryProperty>();
    }

    public AdrEntry(DataStream dataStream)
    {
        // Reserved1 (4 bytes): often uninitialised memory; preserved when round-tripping.
        Reserved1 = dataStream.ReadUInt32();

        // Number of Properties (4 bytes)
        uint numberOfProperties = dataStream.ReadUInt32();

        // Block Size (4 bytes): the size of the SPropValue array and the data it points to, as produced by MAPI
        // ScCopyProps (spec §8.4).
        uint propertyBlockDataSize = dataStream.ReadUInt32();
        if (propertyBlockDataSize > (uint)dataStream.RemainingCount
            || (ulong)numberOfProperties * SPropValue.StructSize > propertyBlockDataSize)
        {
            throw new OutlookRulesReadException(ReadErrorReason.LengthOutOfRange);
        }

        // Property Block (variable): the SPropValue array, then the data block. Offsets in the array are measured
        // from the start of the block, and every value must lie inside it.
        byte[] block = dataStream.ReadBytes((int)propertyBlockDataSize);
        var headerStream = new DataStream(block);

        var propertyValues = new List<AdrEntryProperty>((int)numberOfProperties);
        for (uint i = 0; i < numberOfProperties; i++)
        {
            SPropValue header = SPropValue.Read(headerStream);

            object value;
            switch (header.PropTag.Type)
            {
                case PropertyType.Integer32:
                case PropertyType.ErrorCode:
                    value = header.ValueLow;
                    break;
                case PropertyType.String:
                {
                    // A null-terminated UTF-16 string in the data block.
                    byte[] bytes = NullTerminatedBytes(block, (int)header.ValueLow, 2);
                    value = UTF16Decoding.Decode(bytes);
                    break;
                }
                case PropertyType.String8:
                {
                    // A null-terminated ANSI string in the data block.
                    byte[] bytes = NullTerminatedBytes(block, (int)header.ValueLow, 1);
                    value = ANSIEncoding.Decode(bytes);
                    break;
                }
                case PropertyType.Binary:
                {
                    // Like an SBinary, the value is a length followed by the location of the data.
                    int length = (int)header.ValueLow;
                    int offset = (int)header.ValueHigh;
                    if (offset < 0 || offset > block.Length || length < 0 || length > block.Length - offset)
                    {
                        throw new OutlookRulesReadException(ReadErrorReason.LengthOutOfRange);
                    }

                    value = block[offset..(offset + length)];
                    break;
                }
                case PropertyType.Boolean:
                    value = (header.ValueLow & 0xFFFF) != 0;
                    break;
                default:
                    throw new OutlookRulesReadException(
                        ReadErrorReason.UnsupportedPropertyType, propertyType: (ushort)header.PropTag.Type);
            }

            propertyValues.Add(new AdrEntryProperty(
                header.PropTag.Type, header.PropTag.Id, header.AlignPad, header.ValueHigh, value));
        }

        PropertyValues = propertyValues;
        _original = (block, CanonicalBlock());
    }

    /// <summary>ADRENTRY.ulReserved1. Often uninitialised memory; preserved when round-tripping.</summary>
    public uint Reserved1 { get; set; }

    public List<AdrEntryProperty> PropertyValues { get; set; }

    /// <summary>
    /// The property block as read, and the block this library would have written for the properties as read. While
    /// the properties still produce that block, the original is written back, so padding and the layout Outlook
    /// chose are kept exactly.
    /// </summary>
    private (byte[] Block, byte[] CanonicalBlock)? _original;

    /// <summary>The values of the properties, keyed by property ID.</summary>
    public IDictionary<ushort, object> Properties
    {
        get
        {
            var properties = new Dictionary<ushort, object>();
            foreach (var entry in PropertyValues)
            {
                properties[entry.Id] = entry.Value;
            }

            return properties;
        }
    }

    /// <summary>
    /// Creates a list from property values, reusing the types, order and flags of the properties in a previous
    /// list, if there is one, so that unmodified properties are written back unchanged.
    /// </summary>
    public static AdrEntry FromProperties(IDictionary<ushort, object> properties, AdrEntry? previous = null)
    {
        var remaining = new Dictionary<ushort, object>(properties);
        var propertyValues = new List<AdrEntryProperty>();
        if (previous != null)
        {
            foreach (var entry in previous.PropertyValues)
            {
                if (!remaining.TryGetValue(entry.Id, out object? value) || value is null || !entry.Accepts(value))
                {
                    continue;
                }

                entry.Value = value;
                propertyValues.Add(entry);
                remaining.Remove(entry.Id);
            }
        }

        foreach (ushort id in remaining.Keys.OrderBy(id => id))
        {
            object value = remaining[id];
            PropertyType? type = AdrEntryProperty.InferredTypeFor(value);
            if (type is null)
            {
                continue;
            }

            propertyValues.Add(new AdrEntryProperty(type.Value, id, 0, 0, value));
        }

        var entryResult = new AdrEntry
        {
            PropertyValues = propertyValues,
            Reserved1 = previous?.Reserved1 ?? 0,
        };
        entryResult._original = previous?._original;
        return entryResult;
    }

    public uint DataSize
    {
        get
        {
            var stream = new OutputDataStream();
            Write(stream);
            return (uint)stream.Count;
        }
    }

    public void Write(OutputDataStream dataStream)
    {
        byte[] canonical = CanonicalBlock();
        byte[] block = _original is { } original && original.CanonicalBlock.AsSpan().SequenceEqual(canonical)
            ? original.Block
            : canonical;

        dataStream.WriteUInt32(Reserved1);
        dataStream.WriteUInt32((uint)PropertyValues.Count);
        dataStream.WriteUInt32((uint)block.Length);
        dataStream.WriteBytes(block);
    }

    /// <summary>The bytes of a null-terminated string at offset in the property block, without the terminator.</summary>
    private static byte[] NullTerminatedBytes(byte[] block, int offset, int unitSize)
    {
        if (offset < 0 || offset > block.Length)
        {
            throw new OutlookRulesReadException(ReadErrorReason.LengthOutOfRange);
        }

        int end = offset;
        while (true)
        {
            if (end > block.Length - unitSize)
            {
                throw new OutlookRulesReadException(ReadErrorReason.LengthOutOfRange);
            }

            bool terminated = true;
            for (int i = 0; i < unitSize; i++)
            {
                if (block[end + i] != 0)
                {
                    terminated = false;
                    break;
                }
            }

            if (terminated)
            {
                return block[offset..end];
            }

            end += unitSize;
        }
    }

    /// <summary>The SPropValue array followed by the data block, laid out as MAPI ScCopyProps does (spec §8.4).</summary>
    private byte[] CanonicalBlock()
    {
        var dataStream = new OutputDataStream();
        var dataBlock = new OutputDataStream();
        int dataBlockOffset = PropertyValues.Count * SPropValue.StructSize;

        var headers = new List<(PropertyType Type, ushort Id, uint AlignPad, uint ValueLow, uint ValueHigh)>();
        foreach (var entry in PropertyValues)
        {
            uint valueLow;
            uint valueHigh = entry.ValueHigh;
            switch (entry.Type)
            {
                case PropertyType.Integer32:
                case PropertyType.ErrorCode:
                    valueLow = entry.Value is uint number ? number : 0;
                    break;
                case PropertyType.Boolean:
                    valueLow = entry.Value is bool flag && flag ? 1u : 0u;
                    break;
                case PropertyType.String:
                    valueLow = (uint)(dataBlockOffset + dataBlock.Count);
                    WriteNullTerminatedUTF16(dataBlock, entry.Value as string ?? string.Empty);
                    break;
                case PropertyType.String8:
                    valueLow = (uint)(dataBlockOffset + dataBlock.Count);
                    WriteNullTerminatedString8(dataBlock, entry.Value as string ?? string.Empty);
                    break;
                case PropertyType.Binary:
                    byte[] bytes = entry.Value as byte[] ?? Array.Empty<byte>();
                    valueLow = (uint)bytes.Length;
                    valueHigh = (uint)(dataBlockOffset + dataBlock.Count);
                    dataBlock.WriteBytes(bytes);
                    break;
                default:
                    valueLow = 0;
                    break;
            }

            headers.Add((entry.Type, entry.Id, entry.AlignPad, valueLow, valueHigh));
        }

        foreach (var header in headers)
        {
            dataStream.WriteUInt16((ushort)header.Type);
            dataStream.WriteUInt16(header.Id);
            dataStream.WriteUInt32(header.AlignPad);
            dataStream.WriteUInt32(header.ValueLow);
            dataStream.WriteUInt32(header.ValueHigh);
        }

        dataStream.WriteBytes(dataBlock.Data);
        return dataStream.Data;
    }

    private static void WriteNullTerminatedUTF16(OutputDataStream dataStream, string value)
    {
        foreach (char unit in value)
        {
            dataStream.WriteUInt16((ushort)unit);
        }

        dataStream.WriteUInt16(0);
    }

    private static void WriteNullTerminatedString8(OutputDataStream dataStream, string value)
    {
        dataStream.WriteBytes(ANSIEncoding.Encode(value));
        dataStream.WriteByte(0);
    }
}
