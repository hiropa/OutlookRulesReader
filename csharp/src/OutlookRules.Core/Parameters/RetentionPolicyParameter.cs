using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Text;

namespace OutlookRulesReader.Core.Parameters;

/// <summary>The "apply retention policy: <retention policy>" action (0x0153, Outlook 2010; spec §8.30).</summary>
public sealed class RetentionPolicyParameter : RuleParameter
{
    public uint Reserved { get; set; }

    /// <summary>The retention policy's GUID. [Inferred] The meaning of the GUID comes from its match with the
    /// retention policy tags Outlook writes to messages.</summary>
    public WindowsGuid PolicyId { get; set; } = new(new byte[16]);

    public string Name { get; set; } = string.Empty;

    public RetentionPolicyParameter(WindowsGuid policyId, string name)
    {
        PolicyId = policyId;
        Name = name;
    }

    public RetentionPolicyParameter(DataStream dataStream, OutlookRulesVersion version)
    {
        Reserved = dataStream.ReadUInt32();
        PolicyId = WindowsGuid.Read(dataStream);
        Name = Text.UTF16String.Read(dataStream).Value;
    }

    public override void Write(OutputDataStream dataStream, OutlookRulesVersion version)
    {
        dataStream.WriteUInt32(Reserved);
        PolicyId.Write(dataStream);
        new Text.UTF16String(Name).Write(dataStream);
    }
}
