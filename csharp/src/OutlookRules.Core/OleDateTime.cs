using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core;

/// <summary>
/// The serialized form of an MFC COleDateTime (12 bytes, spec §2.4). Status 0 = valid, 1 = invalid, 2 = null.
/// The timestamp is an OLE Automation date: the integer part counts days from 30 December 1899, and the
/// fractional part is the time of day, also for dates before the epoch (-1.25 is 29 December 1899 06:00).
/// </summary>
public sealed class OleDateTime
{
    public OleDateTime()
    {
        RawStatus = (uint)OleDateTimeStatus.Null;
        Timestamp = 0;
    }

    public OleDateTime(double timestamp)
    {
        RawStatus = (uint)OleDateTimeStatus.Valid;
        Timestamp = timestamp;
    }

    /// <summary>Creates a valid date from a DateTime, to the nearest second.</summary>
    public OleDateTime(DateTime date)
    {
        RawStatus = (uint)OleDateTimeStatus.Valid;
        Timestamp = ToOleTimestamp(date);
    }

    public static OleDateTime Read(DataStream dataStream)
    {
        uint rawStatus = dataStream.ReadUInt32();
        double timestamp = dataStream.ReadDouble();
        return new OleDateTime(rawStatus, timestamp);
    }

    private OleDateTime(uint rawStatus, double timestamp)
    {
        RawStatus = rawStatus;
        Timestamp = timestamp;
    }

    /// <summary>Days from the OLE automation epoch (30 December 1899) to the Unix epoch (1 January 1970).</summary>
    private const double OleEpochOffsetDays = 25569;

    public static readonly DateTime OleEpoch = new(1899, 12, 30, 0, 0, 0, DateTimeKind.Utc);

    public uint RawStatus { get; internal set; }

    /// <summary>The status, or null if RawStatus isn't a known COleDateTime status.</summary>
    public OleDateTimeStatus? Status => Enum.IsDefined(typeof(OleDateTimeStatus), RawStatus)
        ? (OleDateTimeStatus)RawStatus
        : null;

    public double Timestamp { get; internal set; }

    /// <summary>The date in UTC, rounded to the nearest second, as COleDateTime does.</summary>
    public DateTime Date => FromTimestamp(Timestamp);

    public uint DataSize => 12;

    public void Write(OutputDataStream dataStream)
    {
        dataStream.WriteUInt32(RawStatus);
        dataStream.WriteDouble(Timestamp);
    }

    /// <summary>
    /// Converts an OLE automation date to a DateTime in UTC. The time of day is rounded to the nearest second,
    /// as COleDateTime does, because the stored value is rarely exact (17:06 is stored as 44231.712500000001).
    /// </summary>
    public static DateTime FromTimestamp(double timestamp)
    {
        // Corrupted files can hold arbitrary doubles; dates outside what DateTime can represent are clamped, as
        // COleDateTime reports them invalid rather than crashing.
        if (double.IsNaN(timestamp) || double.IsInfinity(timestamp) || Math.Abs(timestamp) > 2958465 * 4)
        {
            return OleEpoch;
        }

        double days = Math.Truncate(timestamp);
        double seconds = Math.Round(Math.Abs(timestamp - days) * 86400);
        try
        {
            return OleEpoch.AddSeconds((days * 86400) + seconds);
        }
        catch (ArgumentOutOfRangeException)
        {
            return OleEpoch;
        }
    }

    /// <summary>The OLE automation date of a UTC DateTime, to the nearest second.</summary>
    public static double ToOleTimestamp(DateTime date)
    {
        double seconds = Math.Round((date - new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc)).TotalSeconds + (OleEpochOffsetDays * 86400));
        double days = Math.Floor(seconds / 86400);
        double timeOfDay = (seconds - (days * 86400)) / 86400;
        return days >= 0 ? days + timeOfDay : days - timeOfDay;
    }
}

public enum OleDateTimeStatus : uint
{
    Valid = 0x00000000,
    Invalid = 0x00000001,
    Null = 0x00000002,
}
