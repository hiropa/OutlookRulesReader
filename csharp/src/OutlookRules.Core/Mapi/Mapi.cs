using OutlookRulesReader.Core.IO;

namespace OutlookRulesReader.Core.Mapi;

/// <summary>The MAPI property type: the low 16 bits of a property tag ([MS-OXCDATA] §2.11.1).</summary>
public enum PropertyType : ushort
{
    Unspecified = 0x0000,
    Null = 0x0001,
    Integer16 = 0x0002,
    Integer32 = 0x0003,
    Float32 = 0x0004,
    Float64 = 0x0005,
    Currency = 0x0006,
    AppTime = 0x0007,
    ErrorCode = 0x000A,
    Boolean = 0x000B,
    Object = 0x000D,
    String8 = 0x001E,
    String = 0x001F,
    SysTime = 0x0040,
    CLSID = 0x0048,
    Binary = 0x0102,
}

/// <summary>
/// A MAPI property tag: the property type in the low 16 bits and the property ID in the high 16 bits
/// ([MS-OXCDATA] §2.9).
/// </summary>
public readonly struct PropertyTag
{
    public PropertyTag(ushort id, PropertyType type)
    {
        Id = id;
        Type = type;
    }

    public static PropertyTag Read(DataStream dataStream)
    {
        uint raw = dataStream.ReadUInt32();
        return new PropertyTag((ushort)(raw >> 16), (PropertyType)(raw & 0xFFFF));
    }

    /// <summary>The property ID: the high 16 bits of the tag.</summary>
    public ushort Id { get; }

    /// <summary>The property type: the low 16 bits of the tag.</summary>
    public PropertyType Type { get; }

    public uint RawValue => ((uint)Id << 16) | (ushort)Type;

    public void Write(OutputDataStream dataStream) => dataStream.WriteUInt32(RawValue);

    public override string ToString() => $"0x{(ushort)Type:x4}{Id:x4}";
}

/// <summary>
/// The MAPI property IDs the rules library reads (a small subset of [MS-OXPROPS]). A property tag's ID is its
/// high 16 bits.
/// </summary>
public enum PropertyId : ushort
{
    TagEntryId = 0x0FFF,
    TagRecipientType = 0x0C15,
    TagDisplayName = 0x3001,
    TagAddressType = 0x3002,
    TagEmailAddress = 0x3003,
    TagSmtpAddress = 0x39FE,
}

/// <summary>The MAPI message importance ([MS-OXOMSG] PidTagImportance).</summary>
public enum MessageImportance : uint
{
    Low = 0,
    Normal = 1,
    High = 2,
}

/// <summary>The MAPI message sensitivity ([MS-OXCMSG] PidTagSensitivity).</summary>
public enum MessageSensitivity : uint
{
    Normal = 0,
    Personal = 1,
    Private = 2,
    Confidential = 3,
}

/// <summary>[MS-OXCDATA] §2.2.4: the kind of object an EntryID names.</summary>
public enum StoreObjectType : ushort
{
    StandardFolder = 0x0001,
    SearchFolder = 0x0002,
    NormalFolder = 0x0003,
    NormalMessage = 0x0005,
}

/// <summary>[MS-OXCDATA] §2.2.5.2: the kind of object an Address Book EntryID names.</summary>
public enum AddressBookEntryType : uint
{
    LocalUser = 0x00000000,
    DistributionList = 0x00000001,
    BulletinBoard = 0x00000002,
    Template = 0x00000003,
    AddressTemplate = 0x00000004,
    SearchCriteriaUpdateTemplate = 0x00000005,
}
