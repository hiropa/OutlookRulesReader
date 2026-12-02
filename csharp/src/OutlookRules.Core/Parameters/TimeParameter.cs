using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "received <in a specific date span>" condition (spec §8.11).</summary>
public sealed class TimeParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public bool HasAfter
    {
        get => RawHasAfter != 0;
        set { if (value != HasAfter) { RawHasAfter = value ? 1u : 0u; } }
    }

    /// <summary>The stored value of HasAfter. Any non-zero value means true; it is kept so the file round-trips exactly.</summary>
    public uint RawHasAfter { get; set; }

    public OleDateTime After { get; set; } = new();

    public bool HasBefore
    {
        get => RawHasBefore != 0;
        set { if (value != HasBefore) { RawHasBefore = value ? 1u : 0u; } }
    }

    /// <summary>The stored value of HasBefore. Any non-zero value means true; it is kept so the file round-trips exactly.</summary>
    public uint RawHasBefore { get; set; }

    public OleDateTime Before { get; set; } = new();

    /// <summary>Creates a date span. A null date leaves that end of the span open.</summary>
    public TimeParameter(DateTime? after = null, DateTime? before = null)
    {
        RawHasAfter = after.HasValue ? 1u : 0u;
        After = after.HasValue ? new OleDateTime(after.Value) : new OleDateTime(0);
        RawHasBefore = before.HasValue ? 1u : 0u;
        Before = before.HasValue ? new OleDateTime(before.Value) : new OleDateTime(0);
    }

    public TimeParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        RawHasAfter = dataStream.ReadUInt32();
        After = OleDateTime.Read(dataStream);
        RawHasBefore = dataStream.ReadUInt32();
        Before = OleDateTime.Read(dataStream);
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        dataStream.WriteUInt32(RawHasAfter);
        After.Write(dataStream);
        dataStream.WriteUInt32(RawHasBefore);
        Before.Write(dataStream);
    }
}
