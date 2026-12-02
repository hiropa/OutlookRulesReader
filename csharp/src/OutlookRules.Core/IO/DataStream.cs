using OutlookRulesReader.Core.Errors;

namespace OutlookRulesReader.Core.IO;

/// <summary>
/// Little-endian reader over a byte array, mirroring the Swift DataStream package.
/// Running out of data throws <see cref="NoSpaceException"/> (spec §10.1).
/// </summary>
public sealed class DataStream
{
    private readonly byte[] _data;

    public DataStream(byte[] data)
    {
        _data = data ?? throw new ArgumentNullException(nameof(data));
        Position = 0;
    }

    public byte[] Data => _data;

    public int Position { get; set; }

    public int RemainingCount => _data.Length - Position;

    public byte ReadByte()
    {
        EnsureSpace(1);
        return _data[Position++];
    }

    public ushort ReadUInt16()
    {
        EnsureSpace(2);
        ushort value = (ushort)(_data[Position] | (_data[Position + 1] << 8));
        Position += 2;
        return value;
    }

    public uint ReadUInt32()
    {
        EnsureSpace(4);
        uint value = (uint)(_data[Position]
            | (_data[Position + 1] << 8)
            | (_data[Position + 2] << 16)
            | (_data[Position + 3] << 24));
        Position += 4;
        return value;
    }

    public int ReadInt32() => unchecked((int)ReadUInt32());

    public double ReadDouble()
    {
        EnsureSpace(8);
        double value = BitConverter.Int64BitsToDouble(BitConverter.ToInt64(_data, Position));
        Position += 8;
        return value;
    }

    public byte[] ReadBytes(int count)
    {
        if (count < 0)
        {
            throw new NoSpaceException();
        }

        EnsureSpace(count);
        var bytes = new byte[count];
        Array.Copy(_data, Position, bytes, 0, count);
        Position += count;
        return bytes;
    }

    public byte[] ReadRemainingBytes() => ReadBytes(RemainingCount);

    public uint PeekUInt32()
    {
        EnsureSpace(4);
        return (uint)(_data[Position]
            | (_data[Position + 1] << 8)
            | (_data[Position + 2] << 16)
            | (_data[Position + 3] << 24));
    }

    /// <summary>Reads a 6-byte little-endian unsigned integer (a 48-bit global counter).</summary>
    public ulong ReadUInt48()
    {
        EnsureSpace(6);
        ulong value = _data[Position]
            | ((ulong)_data[Position + 1] << 8)
            | ((ulong)_data[Position + 2] << 16)
            | ((ulong)_data[Position + 3] << 24)
            | ((ulong)_data[Position + 4] << 32)
            | ((ulong)_data[Position + 5] << 40);
        Position += 6;
        return value;
    }

    private void EnsureSpace(int count)
    {
        if (count < 0 || RemainingCount < count)
        {
            throw new NoSpaceException();
        }
    }
}
