using System.ComponentModel;
using System.Runtime.CompilerServices;
using OutlookRulesReader.Core;

namespace OutlookRulesReader.App.ViewModels;

/// <summary>Wrapper for the rule list: name, enabled checkbox, event and the unparsed warning.</summary>
public class RuleViewModel : INotifyPropertyChanged
{
    private readonly MainWindow owner;

    public RuleViewModel(MainWindow owner, Rule rule, int index)
    {
        this.owner = owner;
        Rule = rule;
        Index = index;
    }

    public Rule Rule { get; }

    public int Index { get; set; }

    public string Name => Rule.Name;

    public bool Enabled
    {
        get => Rule.Enabled;
        set
        {
            if (Rule.Enabled != value)
            {
                owner.BeginChange();
                Rule.Enabled = value;
                owner.MarkDirty();
                OnPropertyChanged();
            }
        }
    }

    public string EventText
    {
        get
        {
            string key = Rule.EventFlags switch
            {
                RuleEventFlags.AfterReceived => "EventReceived",
                RuleEventFlags.AfterSent => "EventSent",
                RuleEventFlags.AfterServerReceived => "EventServerReceived",
                _ => "",
            };
            return key.Length == 0 ? Rule.EventFlags.ToString() : Loc.Get(key);
        }
    }

    public bool HasWarning => Rule.UnparsedReason is not null;

    public string WarningText => Loc.Get("UnparsedWarning");

    public void Refresh()
    {
        OnPropertyChanged(nameof(Name));
        OnPropertyChanged(nameof(Enabled));
        OnPropertyChanged(nameof(EventText));
        OnPropertyChanged(nameof(HasWarning));
        OnPropertyChanged(nameof(WarningText));
    }

    public event PropertyChangedEventHandler? PropertyChanged;

    private void OnPropertyChanged([CallerMemberName] string? propertyName = null)
    {
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
    }
}
