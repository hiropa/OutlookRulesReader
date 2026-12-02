using OutlookRulesReader.Core.Errors;

namespace OutlookRulesReader.Core.Text;

/// <summary>
/// Decodes little-endian UTF-16 bytes. Throws for an unpaired surrogate, rather than replacing it, so that a
/// string is never silently changed when it is written back (spec §10.1).
/// </summary>
public static class UTF16Decoding
{
    public static string Decode(byte[] bytes)
    {
        if (bytes.Length % 2 != 0)
        {
            throw new OutlookRulesReadException(ReadErrorReason.InvalidString);
        }

        var builder = new System.Text.StringBuilder(bytes.Length / 2);
        for (int i = 0; i < bytes.Length; i += 2)
        {
            uint unit = (uint)(bytes[i] | (bytes[i + 1] << 8));
            if (unit >= 0xD800 && unit <= 0xDBFF)
            {
                if (i + 3 >= bytes.Length)
                {
                    throw new OutlookRulesReadException(ReadErrorReason.InvalidString);
                }

                uint low = (uint)(bytes[i + 2] | (bytes[i + 3] << 8));
                if (low < 0xDC00 || low > 0xDFFF)
                {
                    throw new OutlookRulesReadException(ReadErrorReason.InvalidString);
                }

                uint scalar = 0x10000 + ((unit - 0xD800) << 10) + (low - 0xDC00);
                builder.Append(char.ConvertFromUtf32(unchecked((int)scalar)));
                i += 2;
            }
            else if (unit >= 0xDC00 && unit <= 0xDFFF)
            {
                throw new OutlookRulesReadException(ReadErrorReason.InvalidString);
            }
            else
            {
                builder.Append(char.ConvertFromUtf32(unchecked((int)unit)));
            }
        }

        return builder.ToString();
    }
}
