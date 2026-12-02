using System.Text;
using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Mapi;

public enum EntryIdKind
{
    Folder,
    Message,
    Store,
    AddressBook,
    OneOff,
    ContactAddress,
    Wrapped,
    Unknown,
}

/// <summary>What a decoded entry ID identifies, and its common fields. Decoding is best effort and display only.</summary>
public sealed class EntryIdInfo
{
    public EntryIdInfo(EntryIdKind kind, uint flags, WindowsGuid providerUid, string description)
    {
        Kind = kind;
        Flags = flags;
        ProviderUid = providerUid;
        Description = description;
    }

    public EntryIdKind Kind { get; }

    public uint Flags { get; }

    public WindowsGuid ProviderUid { get; }

    public string Description { get; }

    public string? AddressType { get; init; }

    public string? EmailAddress { get; init; }
}

/// <summary>
/// Decodes MAPI entry IDs for display. The original bytes are always preserved in the rule file; this only produces
/// a human readable description (spec/Decompilation.md).
/// </summary>
public static class EntryIdDecoder
{
    private static readonly byte[] FolderProviderUid =
        { 0x1A, 0x44, 0x73, 0x90, 0xAA, 0x66, 0x11, 0xCD, 0x9B, 0xC8, 0x00, 0xAA, 0x00, 0x2F, 0xC4, 0x5A };

    private static readonly byte[] StoreEntryIdProviderUid =
        { 0x38, 0xA1, 0xBB, 0x10, 0x05, 0xE5, 0x10, 0x1A, 0xA1, 0xBB, 0x08, 0x00, 0x2B, 0x2A, 0x56, 0xC2 };

    private static readonly byte[] AddressBookProviderUid =
        { 0xDC, 0xA7, 0x40, 0xC8, 0xC0, 0x42, 0x10, 0x1A, 0xB4, 0xB9, 0x08, 0x00, 0x2B, 0x2F, 0xE1, 0x82 };

    private static readonly byte[] OneOffProviderUid =
        { 0x81, 0x2B, 0x1F, 0xA4, 0xBE, 0xA3, 0x10, 0x19, 0x9D, 0x6E, 0x00, 0xDD, 0x01, 0x0F, 0x54, 0x02 };

    private static readonly byte[] ContactAddressProviderUid =
        { 0xFE, 0x42, 0xAA, 0x0A, 0x18, 0xC7, 0x1A, 0x10, 0xE8, 0x85, 0x0B, 0x65, 0x1C, 0x24, 0x00, 0x00 };

    private static readonly byte[] WrappedProviderUid =
        { 0xC0, 0x91, 0xAD, 0xD3, 0x51, 0x9D, 0xCF, 0x11, 0xA4, 0xA9, 0x00, 0xAA, 0x00, 0x47, 0xFA, 0xA4 };

    /// <summary>Decodes an entry ID into a display description, or null when it cannot be decoded.</summary>
    public static EntryIdInfo? Decode(byte[] bytes)
    {
        if (bytes is null || bytes.Length < 20)
        {
            return null;
        }

        try
        {
            var dataStream = new DataStream(bytes);
            uint flags = dataStream.ReadUInt32();
            var providerUid = ReadGuid(dataStream);
            int size = bytes.Length;

            if (BytesEqual(providerUid, FolderProviderUid))
            {
                return DecodeMessageOrFolder(dataStream, flags, providerUid, size);
            }

            if (BytesEqual(providerUid, StoreEntryIdProviderUid))
            {
                return DecodeStoreEntryId(dataStream, flags, providerUid);
            }

            if (BytesEqual(providerUid, AddressBookProviderUid))
            {
                return DecodeAddressBook(dataStream, flags, providerUid);
            }

            if (BytesEqual(providerUid, OneOffProviderUid))
            {
                return DecodeOneOff(dataStream, flags, providerUid);
            }

            if (BytesEqual(providerUid, ContactAddressProviderUid))
            {
                return new EntryIdInfo(EntryIdKind.ContactAddress, flags, providerUid, "Contact address");
            }

            if (BytesEqual(providerUid, WrappedProviderUid))
            {
                return new EntryIdInfo(EntryIdKind.Wrapped, flags, providerUid, "Wrapped entry ID");
            }

            if (flags == 0)
            {
                if (size == 46)
                {
                    return DecodeMessageOrFolder(dataStream, flags, providerUid, size);
                }

                if (size == 70)
                {
                    return DecodeMessageOrFolder(dataStream, flags, providerUid, size);
                }
            }

            return new EntryIdInfo(EntryIdKind.Unknown, flags, providerUid, $"Unknown ({bytes.Length} bytes)");
        }
        catch (Exception)
        {
            return null;
        }
    }

    private static EntryIdInfo DecodeMessageOrFolder(DataStream dataStream, uint flags, WindowsGuid providerUid, int size)
    {
        ushort objectType = dataStream.ReadUInt16();
        dataStream.ReadUInt32();
        byte[] folderDatabaseGuid = dataStream.ReadBytes(16);
        ulong folderGlobalCounter = dataStream.ReadUInt48();
        dataStream.ReadUInt16();
        if (size == 46)
        {
            return new EntryIdInfo(EntryIdKind.Folder, flags, providerUid,
                $"Folder (type {objectType}, counter 0x{folderGlobalCounter:x12})");
        }

        dataStream.ReadUInt16();
        dataStream.ReadUInt32();
        byte[] messageDatabaseGuid = dataStream.ReadBytes(16);
        ulong messageGlobalCounter = dataStream.ReadUInt48();
        return new EntryIdInfo(EntryIdKind.Message, flags, providerUid,
            $"Message (type {objectType}, folder 0x{folderGlobalCounter:x12}, " +
            $"message 0x{messageGlobalCounter:x12}, database {ToShortGuid(messageDatabaseGuid)})");
    }

    private static EntryIdInfo DecodeStoreEntryId(DataStream dataStream, uint flags, WindowsGuid providerUid)
    {
        dataStream.ReadUInt16();
        byte[] dllNameBytes = dataStream.ReadBytes(32);
        string dllName = ReadNullTerminatedANSI(dllNameBytes);
        return new EntryIdInfo(EntryIdKind.Store, flags, providerUid, $"Store ({dllName})");
    }

    private static EntryIdInfo DecodeAddressBook(DataStream dataStream, uint flags, WindowsGuid providerUid)
    {
        dataStream.ReadUInt32();
        dataStream.ReadUInt32();
        string x500Dn = ReadNullTerminatedANSI(dataStream.ReadRemainingBytes());
        return new EntryIdInfo(EntryIdKind.AddressBook, flags, providerUid, $"Address book ({x500Dn})");
    }

    private static EntryIdInfo DecodeOneOff(DataStream dataStream, uint flags, WindowsGuid providerUid)
    {
        dataStream.ReadUInt16();
        ushort bitmask = dataStream.ReadUInt16();
        bool unicode = (bitmask & 0x8000) != 0;
        string displayName;
        string addressType;
        string emailAddress;
        if (unicode)
        {
            displayName = ReadNullTerminatedUTF16(dataStream);
            addressType = ReadNullTerminatedUTF16(dataStream);
            emailAddress = ReadNullTerminatedUTF16(dataStream);
        }
        else
        {
            displayName = ReadNullTerminatedANSI(dataStream.ReadRemainingBytes());
            addressType = ReadNullTerminatedANSI(dataStream.ReadRemainingBytes());
            emailAddress = ReadNullTerminatedANSI(dataStream.ReadRemainingBytes());
        }

        return new EntryIdInfo(EntryIdKind.OneOff, flags, providerUid, displayName)
        {
            AddressType = addressType,
            EmailAddress = emailAddress,
        };
    }

    private static WindowsGuid ReadGuid(DataStream dataStream)
    {
        return new WindowsGuid(dataStream.ReadBytes(16));
    }

    private static string ToShortGuid(byte[] bytes)
    {
        var builder = new StringBuilder(bytes.Length * 2);
        foreach (byte b in bytes)
        {
            builder.Append(b.ToString("x2"));
        }

        return builder.ToString();
    }

    private static string ReadNullTerminatedANSI(byte[] bytes)
    {
        var list = new List<byte>();
        foreach (byte b in bytes)
        {
            if (b == 0)
            {
                break;
            }

            list.Add(b);
        }

        return ANSIEncoding.Decode(list.ToArray());
    }

    private static string ReadNullTerminatedUTF16(DataStream dataStream)
    {
        var units = new List<char>();
        while (dataStream.RemainingCount >= 2)
        {
            ushort unit = dataStream.ReadUInt16();
            if (unit == 0)
            {
                break;
            }

            units.Add((char)unit);
        }

        return new string(units.ToArray());
    }

    private static bool BytesEqual(WindowsGuid guid, byte[] expected)
    {
        var bytes = guid.ToBytes();
        return bytes.AsSpan().SequenceEqual(expected);
    }
}
