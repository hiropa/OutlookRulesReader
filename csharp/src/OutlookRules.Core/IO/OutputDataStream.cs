namespace OutlookRulesReader.Core.IO;

/// <summary>
/// Little-endian writer, mirroring the Swift OutputDataStream package.
/// </summary>
public sealed class OutputDataStream
{
    private readonly System.IO.MemoryStream _stream = new();

    public byte[] Data => _stream.ToArray();

    public int Count => (int)_stream.Length;

    public void WriteByte(byte value) => _stream.WriteByte(value);

    public void WriteBytes(byte[] bytes)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        _stream.Write(bytes, 0, bytes.Length);
    }

    public void WriteUInt16(ushort value)
    {
        _stream.WriteByte((byte)value);
        _stream.WriteByte((byte)(value >> 8));
    }

    public void WriteUInt32(uint value)
    {
        _stream.WriteByte((byte)value);
        _stream.WriteByte((byte)(value >> 8));
        _stream.WriteByte((byte)(value >> 16));
        _stream.WriteByte((byte)(value >> 24));
    }

    public void WriteInt32(int value) => WriteUInt32(unchecked((uint)value));

    public void WriteDouble(double value)
    {
        var bytes = BitConverter.GetBytes(value);
        if (!BitConverter.IsLittleEndian)
        {
            Array.Reverse(bytes);
        }

        WriteBytes(bytes);
    }

    public void WriteUInt48(ulong value)
    {
        WriteByte((byte)value);
        WriteByte((byte)(value >> 8));
        WriteByte((byte)(value >> 16));
        WriteByte((byte)(value >> 24));
        WriteByte((byte)(value >> 32));
        WriteByte((byte)(value >> 40));
    }

    public void WriteUInt64(ulong value)
    {
        var bytes = BitConverter.GetBytes(value);
        if (!BitConverter.IsLittleEndian)
        {
            Array.Reverse(bytes);
        }

        WriteBytes(bytes);
    }
}
