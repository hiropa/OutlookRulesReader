using OutlookRulesReader.Core.Errors;
using OutlookRulesReader.Core.IO;
using OutlookRulesReader.Core.Parameters;

namespace OutlookRulesReader.Core;

/// <summary>A condition, action or exception of a rule: an identifier and its parameters (spec §5.3).</summary>
public sealed class RuleElement
{
    public RuleElement(RuleElementIdentifier identifier, params RuleParameter[] parameters)
    {
        Identifier = identifier;
        Parameters = parameters.ToList();
    }

    /// <summary>The element's identifier: what the element is (spec §7).</summary>
    public RuleElementIdentifier Identifier { get; set; }

    /// <summary>The element's parameters: its details (spec §8).</summary>
    public List<RuleParameter> Parameters { get; set; } = new();

    /// <summary>The first parameter, or null if the element has none.</summary>
    public RuleParameter? Parameter => Parameters.FirstOrDefault();

    public RuleElement(DataStream dataStream, OutlookRulesVersion version)
    {
        uint identifierRaw = dataStream.ReadUInt32();
        if (!RuleElementIdentifierInfo.TryFromRaw(identifierRaw, out var identifier))
        {
            throw new OutlookRulesReadException(ReadErrorReason.UnknownElement, identifier: identifierRaw);
        }

        Identifier = identifier;

        // Number of Parameters (4 bytes). Outlook 97 reads any non-zero value as "has a parameter", and reads one,
        // so the formats only it reads and writes (its exports and its own copy) are read the same way (spec §5.3).
        uint storedNumberOfParameters = dataStream.ReadUInt32();
        uint numberOfParameters = version is OutlookRulesVersion.Outlook97 or OutlookRulesVersion.Outlook97Profile
            ? Math.Min(storedNumberOfParameters, 1)
            : storedNumberOfParameters;

        var parameters = new List<RuleParameter>((int)Math.Min(numberOfParameters, (uint)(dataStream.RemainingCount / 4)));
        for (uint i = 0; i < numberOfParameters; i++)
        {
            var parameterType = RuleElementIdentifierInfo.ParameterType(identifier);
            if (parameterType is null)
            {
                throw new OutlookRulesReadException(ReadErrorReason.UnexpectedParameter, element: identifier);
            }

            parameters.Add(RuleElementIdentifierInfo.ReadParameter(identifier, dataStream, version));
        }

        Parameters = parameters;
    }

    /// <summary>
    /// Writes the element. firstParameterOnly writes at most the first parameter, for the formats of Outlook 97 and
    /// 98, which read only one (spec §5.3).
    /// </summary>
    public void Write(OutputDataStream dataStream, OutlookRulesVersion version, bool firstParameterOnly = false)
    {
        IEnumerable<RuleParameter> parameters = firstParameterOnly ? Parameters.Take(1) : Parameters;

        dataStream.WriteUInt32((uint)Identifier);
        dataStream.WriteUInt32((uint)parameters.Count());
        foreach (var parameter in parameters)
        {
            parameter.Write(dataStream, version);
        }
    }

    /// <summary>The element as Outlook's Rules Wizard words it, with its value filled in.</summary>
    public string Text => RuleText.Describe(this);

    /// <summary>
    /// Elements compare equal when they have the same identifier and their parameters are written identically in
    /// the Unicode (Outlook 2002 and later) format, which stores every string without loss.
    /// </summary>
    public static bool EqualsElements(RuleElement? left, RuleElement? right)
    {
        if (ReferenceEquals(left, right))
        {
            return true;
        }

        if (left is null || right is null)
        {
            return false;
        }

        return left.Identifier == right.Identifier
            && left.Parameters.Count == right.Parameters.Count
            && left.Parameters.Zip(right.Parameters, (l, r) => l.SerializedData.AsSpan().SequenceEqual(r.SerializedData)).All(equal => equal);
    }

    public override string ToString()
    {
        return Parameters.Count == 0
            ? Identifier.ToString()
            : Identifier + ": " + string.Join(", ", Parameters);
    }
}
