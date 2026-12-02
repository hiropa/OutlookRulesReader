using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "through the <specified> account" condition (spec §8.15).</summary>
public sealed class AccountParameter : RuleParameter
{
    public uint Reserved { get; set; }

    public string AccountName { get; set; } = string.Empty;

    /// <summary>Probably an identifier of the account, written as a signed decimal 32-bit integer (spec §8.15).</summary>
    public string AccountStamp { get; set; } = string.Empty;

    public AccountParameter(string accountName, string accountStamp)
    {
        AccountName = accountName;
        AccountStamp = accountStamp;
    }

    public AccountParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        AccountName = Text.VersionedString.Read(dataStream, version);
        AccountStamp = Text.ASCIIString.Read(dataStream).Value;
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        Text.VersionedString.Write(dataStream, AccountName, version);
        new Text.ASCIIString(AccountStamp).Write(dataStream);
    }
}
