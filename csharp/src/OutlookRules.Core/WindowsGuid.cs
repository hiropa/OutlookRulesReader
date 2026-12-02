using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core;

/// <summary>
/// A Windows GUID as it is stored in the stream (spec §2.6): Data1 (u32), Data2 (u16), Data3 (u16) and Data4
/// (8 bytes). Kept as raw bytes so that unknown GUIDs round-trip exactly.
/// </summary>
public sealed class WindowsGuid
{
    private readonly byte[] _bytes;

    public WindowsGuid(byte[] bytes)
    {
        if (bytes.Length != 16)
        {
            throw new ArgumentException("A GUID is 16 bytes.", nameof(bytes));
        }

        _bytes = (byte[])bytes.Clone();
    }

    public static WindowsGuid Read(DataStream dataStream) => new(dataStream.ReadBytes(16));

    public byte[] ToBytes()
    {
        var bytes = new byte[16];
        Array.Copy(_bytes, bytes, 16);
        return bytes;
    }

    public uint DataSize => 16;

    public void Write(OutputDataStream dataStream) => dataStream.WriteBytes(_bytes);

    public System.Guid ToGuid()
    {
        int a = BitConverter.ToInt32(_bytes, 0);
        short b = BitConverter.ToInt16(_bytes, 4);
        short c = BitConverter.ToInt16(_bytes, 6);
        var d = new byte[8];
        Array.Copy(_bytes, 8, d, 0, 8);
        return new System.Guid(a, b, c, d);
    }

    public static WindowsGuid FromGuid(System.Guid guid) => new(guid.ToByteArray());

    public override string ToString() => ToGuid().ToString("B").ToUpperInvariant();

    public static bool operator ==(WindowsGuid? left, WindowsGuid? right) =>
        left is null ? right is null : (right is not null && left._bytes.AsSpan().SequenceEqual(right._bytes));

    public static bool operator !=(WindowsGuid? left, WindowsGuid? right) => !(left == right);

    public override bool Equals(object? obj) => obj is WindowsGuid other && this == other;

    public override int GetHashCode()
    {
        var hashCode = new HashCode();
        hashCode.AddBytes(_bytes);
        return hashCode.ToHashCode();
    }
}
