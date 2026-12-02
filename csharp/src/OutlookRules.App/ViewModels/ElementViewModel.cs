using System.Collections.ObjectModel;
using System.Reflection;
using OutlookRulesReader.Core;

namespace OutlookRulesReader.App.ViewModels;

/// <summary>One editable row of a parameter's scalar properties in the detail view.</summary>
public class ParameterPropertyViewModel : ObservableObject
{
    private readonly PropertyInfo property;
    private readonly object parameter;
    private string value;

    public ParameterPropertyViewModel(object parameter, PropertyInfo property)
    {
        this.parameter = parameter;
        this.property = property;
        this.value = Describe(property.GetValue(parameter));
    }

    public string Name => property.Name;

    public bool IsReadOnly => !property.CanWrite || property.PropertyType == typeof(byte[]);

    public string Value
    {
        get => value;
        set
        {
            if (IsReadOnly)
            {
                return;
            }

            try
            {
                object converted = ConvertValue(value, property.PropertyType);
                property.SetValue(parameter, converted);
                this.value = Describe(property.GetValue(parameter));
                OnPropertyChanged();
            }
            catch (Exception)
            {
                // Invalid input is ignored; the field keeps showing the stored value.
            }
        }
    }

    private static object ConvertValue(string text, Type type)
    {
        if (type == typeof(string))
        {
            return text;
        }

        if (type == typeof(bool))
        {
            return text.Equals("true", StringComparison.OrdinalIgnoreCase) || text == "1" || text == "x";
        }

        if (type == typeof(uint))
        {
            return uint.Parse(text, System.Globalization.CultureInfo.InvariantCulture);
        }

        if (type == typeof(int))
        {
            return int.Parse(text, System.Globalization.CultureInfo.InvariantCulture);
        }

        if (type.IsEnum)
        {
            return Enum.Parse(type, text, ignoreCase: true);
        }

        throw new NotSupportedException(type.Name);
    }

    private static string Describe(object? value)
    {
        return value switch
        {
            null => "",
            byte[] bytes => ToHex(bytes),
            _ => value.ToString() ?? "",
        };
    }

    private static string ToHex(byte[] bytes)
    {
        return string.Join(" ", bytes.Select(b => b.ToString("x2")));
    }
}

/// <summary>One condition, action or exception of the selected rule.</summary>
public class ElementViewModel
{
    public ElementViewModel(RuleElement element)
    {
        Element = element;
        Properties = new ObservableCollection<ParameterPropertyViewModel>();
        RebuildProperties();
    }

    public RuleElement Element { get; }

    public string Sentence => Element.Text;

    public string ParameterHex
    {
        get
        {
            if (Element.Parameters.Count == 0)
            {
                return "";
            }

            try
            {
                return string.Join(" ", Element.Parameters
                    .SelectMany(parameter => parameter.SerializedData)
                    .Select(b => b.ToString("x2")));
            }
            catch (Exception)
            {
                return "";
            }
        }
    }

    public ObservableCollection<ParameterPropertyViewModel> Properties { get; }

    public void RebuildProperties()
    {
        Properties.Clear();
        var parameter = Element.Parameter;
        if (parameter is null)
        {
            return;
        }

        foreach (var property in parameter.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .Where(property => property.CanRead && (property.PropertyType == typeof(string)
                || property.PropertyType == typeof(uint)
                || property.PropertyType == typeof(int)
                || property.PropertyType == typeof(bool)
                || property.PropertyType.IsEnum)
                && property.GetCustomAttribute<System.Runtime.CompilerServices.CompilerGeneratedAttribute>() is null
                && property.GetIndexParameters().Length == 0))
        {
            Properties.Add(new ParameterPropertyViewModel(parameter, property));
        }
    }
}
