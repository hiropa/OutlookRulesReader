using OutlookRulesReader.Core.Errors;
using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core.Text;

/// <summary>
/// The length prefix of a length-prefixed string, as MFC's CArchive writes it: one byte if the length is less than
/// 0xFF, otherwise 0xFF followed by two bytes if the length is less than 0xFFFF, otherwise 0xFF 0xFFFF followed by
/// four bytes (spec §2.2).
/// </summary>
public static class StringLength
{
    public static int Read(DataStream dataStream)
    {
        byte length8 = dataStream.ReadByte();
        if (length8 < 0xFF)
        {
            return length8;
        }

        ushort length16 = dataStream.ReadUInt16();
        if (length16 < 0xFFFF)
        {
            return length16;
        }

        uint length32 = dataStream.ReadUInt32();
        return unchecked((int)length32);
    }

    public static void Write(OutputDataStream dataStream, int length)
    {
        if (length < 0xFF)
        {
            dataStream.WriteByte((byte)length);
        }
        else if (length < 0xFFFF)
        {
            dataStream.WriteByte(0xFF);
            dataStream.WriteUInt16((ushort)length);
        }
        else
        {
            dataStream.WriteByte(0xFF);
            dataStream.WriteUInt16(0xFFFF);
            dataStream.WriteUInt32((uint)length);
        }
    }

    public static uint SizeOf(int length)
    {
        if (length < 0xFF)
        {
            return 1;
        }

        return length < 0xFFFF ? 3u : 7u;
    }
}

/// <summary>
/// A count written by MFC's CArchive::WriteCount: two bytes if the count is less than 0xFFFF, otherwise 0xFFFF
/// followed by four bytes. Used for the number of rules, a rule's number of elements and a form's number of
/// document properties (spec §2.1, §5.1, §8.9).
/// </summary>
public static class ArchiveCount
{
    public static uint Read(DataStream dataStream)
    {
        ushort count16 = dataStream.ReadUInt16();
        if (count16 < 0xFFFF)
        {
            return count16;
        }

        return dataStream.ReadUInt32();
    }

    public static void Write(OutputDataStream dataStream, uint count)
    {
        if (count < 0xFFFF)
        {
            dataStream.WriteUInt16((ushort)count);
        }
        else
        {
            dataStream.WriteUInt16(0xFFFF);
            dataStream.WriteUInt32(count);
        }
    }
}

/// <summary>
/// A string whose encoding depends on the format: UTF-16 from Outlook 2002 on, ANSI before (spec §2.2 "String").
/// </summary>
public static class VersionedString
{
    public static string Read(DataStream dataStream, OutlookRulesVersion version)
    {
        return version >= OutlookRulesVersion.Outlook2002
            ? UTF16String.Read(dataStream).Value
            : ASCIIString.Read(dataStream).Value;
    }

    public static void Write(OutputDataStream dataStream, string value, OutlookRulesVersion version)
    {
        if (version >= OutlookRulesVersion.Outlook2002)
        {
            new UTF16String(value).Write(dataStream);
        }
        else
        {
            new ASCIIString(value).Write(dataStream);
        }
    }
}

/// <summary>
/// A length-prefixed string of 8-bit characters in the ANSI code page (String8 in spec §2.2). See ANSIEncoding.
/// </summary>
public sealed class ASCIIString
{
    public ASCIIString(string value)
    {
        Value = value;
    }

    public static ASCIIString Read(DataStream dataStream)
    {
        int length = StringLength.Read(dataStream);
        if (length > dataStream.RemainingCount)
        {
            throw new OutlookRulesReadException(ReadErrorReason.LengthOutOfRange);
        }

        return new ASCIIString(ANSIEncoding.Decode(dataStream.ReadBytes(length)));
    }

    public string Value { get; }

    public uint DataSize => StringLength.SizeOf(ANSIEncoding.Encode(Value).Length) + (uint)ANSIEncoding.Encode(Value).Length;

    public void Write(OutputDataStream dataStream)
    {
        byte[] bytes = ANSIEncoding.Encode(Value);
        StringLength.Write(dataStream, bytes.Length);
        dataStream.WriteBytes(bytes);
    }
}

/// <summary>
/// A length-prefixed UTF-16 little-endian string (StringW in spec §2.2). The length is measured in UTF-16 code units.
/// </summary>
public sealed class UTF16String
{
    public UTF16String(string value)
    {
        Value = value;
    }

    public static UTF16String Read(DataStream dataStream)
    {
        int length = StringLength.Read(dataStream);
        if (length > dataStream.RemainingCount / 2)
        {
            throw new OutlookRulesReadException(ReadErrorReason.LengthOutOfRange);
        }

        return new UTF16String(UTF16Decoding.Decode(dataStream.ReadBytes(length * 2)));
    }

    public string Value { get; }

    public uint DataSize => StringLength.SizeOf(Value.Length) + (uint)Value.Length * 2;

    public void Write(OutputDataStream dataStream)
    {
        StringLength.Write(dataStream, Value.Length);
        foreach (char unit in Value)
        {
            dataStream.WriteUInt16((ushort)unit);
        }
    }
}
