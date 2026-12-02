namespace OutlookRulesReader.Core.Text;

/// <summary>
/// The 8-bit "ANSI" strings of the Outlook 97–2000 formats (String8 in spec §2.2) are in the writer's ANSI code
/// page, assumed to be Windows-1252. Every byte decodes to a character and back to the same byte, so strings
/// round-trip unchanged. The five bytes Windows-1252 leaves undefined (0x81, 0x8D, 0x8F, 0x90 and 0x9D) decode to
/// the C1 control with the same value, as Windows' MultiByteToWideChar does. Characters that Windows-1252 can't
/// represent are written as "?", as Windows' WideCharToMultiByte does.
/// </summary>
public static class ANSIEncoding
{
    /// <summary>The characters of bytes 0x80–0x9F. The other bytes are the Unicode scalar with the same value.</summary>
    private static readonly uint[] HighTable =
    {
        0x20AC, 0x0081, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021,
        0x02C6, 0x2030, 0x0160, 0x2039, 0x0152, 0x008D, 0x017D, 0x008F,
        0x0090, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014,
        0x02DC, 0x2122, 0x0161, 0x203A, 0x0153, 0x009D, 0x017E, 0x0178,
    };

    private static readonly Dictionary<uint, byte> ReverseTable = BuildReverseTable();

    private static Dictionary<uint, byte> BuildReverseTable()
    {
        var table = new Dictionary<uint, byte>();
        for (int index = 0; index < HighTable.Length; index++)
        {
            table[HighTable[index]] = (byte)(0x80 + index);
        }

        return table;
    }

    public static string Decode(byte[] bytes)
    {
        var builder = new System.Text.StringBuilder(bytes.Length);
        foreach (byte b in bytes)
        {
            uint value = b >= 0x80 && b <= 0x9F ? HighTable[b - 0x80] : b;
            builder.Append(char.ConvertFromUtf32(unchecked((int)value)));
        }

        return builder.ToString();
    }

    public static byte[] Encode(string value)
    {
        var bytes = new List<byte>(value.Length);
        foreach (var rune in value.EnumerateRunes())
        {
            uint scalar = (uint)rune.Value;
            if (ReverseTable.TryGetValue(scalar, out byte encoded))
            {
                bytes.Add(encoded);
            }
            else if (scalar < 0x80 || (scalar >= 0xA0 && scalar <= 0xFF))
            {
                bytes.Add((byte)scalar);
            }
            else
            {
                bytes.Add(0x3F);
            }
        }

        return bytes.ToArray();
    }
}
