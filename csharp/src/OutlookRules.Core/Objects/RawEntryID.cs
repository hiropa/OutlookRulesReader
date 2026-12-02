using OutlookRulesReader.Core.Errors;
using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Mapi;

namespace OutlookRulesReader.Core.Objects;

/// <summary>
/// A MAPI entry ID stored as a FlatEntry: its size, then its bytes (spec §8). Parameters keep the bytes exactly as
/// read, so an entry ID always writes back unchanged, even when it is of a kind the decoder can't parse.
/// </summary>
public static class RawEntryID
{
    public static byte[] Read(DataStream dataStream)
    {
        uint size = dataStream.ReadUInt32();
        if (size > (uint)dataStream.RemainingCount)
        {
            throw new OutlookRulesReadException(ReadErrorReason.LengthOutOfRange);
        }

        return dataStream.ReadBytes((int)size);
    }

    public static void Write(OutputDataStream dataStream, byte[]? bytes)
    {
        dataStream.WriteUInt32((uint)(bytes?.Length ?? 0));
        if (bytes is { Length: > 0 })
        {
            dataStream.WriteBytes(bytes);
        }
    }

    /// <summary>The decoded entry ID, or null if the decoder can't decode it.</summary>
    public static EntryIdInfo? Decode(byte[] bytes) => Mapi.EntryIdDecoder.Decode(bytes);

    /// <summary>Encodes a decoded entry ID back to its flat form.</summary>
    public static byte[] Encode(EntryIdInfo info)
    {
        // The decoder only reads; an entry ID created in this library is stored from its bytes. This overload
        // re-encodes the common fields of a decoded one-off entry ID.
        var dataStream = new OutputDataStream();
        dataStream.WriteUInt32(info.Flags);
        info.ProviderUid.Write(dataStream);
        if (info.Kind == EntryIdKind.OneOff && info.AddressType is not null)
        {
            dataStream.WriteUInt16(0);
            dataStream.WriteUInt16(0x8000);
            WriteNullTerminatedUTF16(dataStream, info.Description);
            WriteNullTerminatedUTF16(dataStream, info.AddressType);
            WriteNullTerminatedUTF16(dataStream, info.EmailAddress ?? string.Empty);
        }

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
}
