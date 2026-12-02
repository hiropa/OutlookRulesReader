using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core;

/// <summary>
/// A rule element's parameter. Every parameter starts with a 4-byte Reserved field, which Outlook writes as 0 and
/// never otherwise reads or changes (spec §8).
/// </summary>
public abstract class RuleParameter
{
    /// <summary>The number of bytes the parameter occupies when written in the given format.</summary>
    public uint DataSize(OutlookRulesVersion version)
    {
        var dataStream = new OutputDataStream();
        Write(dataStream, version);
        return (uint)dataStream.Count;
    }


    /// <summary>The parameter as stored in the Unicode (Outlook 2002 and later) format.</summary>
    public byte[] SerializedData
    {
        get
        {
            var dataStream = new OutputDataStream();
            Write(dataStream, OutlookRulesVersion.Outlook2010);
            return dataStream.Data;
        }
    }

    public abstract void Write(OutputDataStream dataStream, OutlookRulesVersion version);

    /// <summary>A debugging description, in the shape Swift's debugPrint produced.</summary>
    public virtual string ToDebugString()
    {
        uint reserved = GetType().GetProperty("Reserved")?.GetValue(this) as uint? ?? 0;
        return $"{GetType().Name}(reserved: {reserved})";
    }

}
