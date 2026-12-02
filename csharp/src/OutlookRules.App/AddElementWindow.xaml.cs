using System.Windows;
using System.Windows.Controls;
using OutlookRulesReader.Core;

namespace OutlookRulesReader.App;

/// <summary>Lets the user add one of the 115 rule element types, with a compatibility check.</summary>
public class AddElementWindow : Window
{
    public AddElementWindow(OutlookRulesVersion version)
    {
        Title = Loc.Get("AddElementTitle");
        Width = 520;
        Height = 560;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Version = version;

        var hint = new TextBlock
        {
            Text = Loc.Get("AddElementHint"),
            Margin = new Thickness(8),
            TextWrapping = TextWrapping.Wrap,
        };
        var list = new ListBox { Name = "ElementList", Margin = new Thickness(8) };
        list.MouseDoubleClick += (_, _) => Accept(list);
        var ok = new Button { Content = "OK", Width = 80, IsDefault = true, Margin = new Thickness(4) };
        var cancel = new Button { Content = "Abbrechen", Width = 80, IsCancel = true, Margin = new Thickness(4) };
        var buttons = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            HorizontalAlignment = HorizontalAlignment.Right,
            Margin = new Thickness(8),
        };
        buttons.Children.Add(ok);
        buttons.Children.Add(cancel);
        var panel = new DockPanel();
        DockPanel.SetDock(hint, Dock.Top);
        DockPanel.SetDock(buttons, Dock.Bottom);
        panel.Children.Add(hint);
        panel.Children.Add(buttons);
        panel.Children.Add(list);
        Content = panel;
        ok.Click += (_, _) => Accept(list);

        foreach (var identifier in Enum.GetValues<RuleElementIdentifier>())
        {
            if ((uint)identifier < 0x064)
            {
                continue;
            }

            bool supported = RuleElementIdentifierInfo.IsSupported(identifier, Version);
            list.Items.Add(new ListBoxItem
            {
                Content = $"{(uint)identifier:x3} {identifier}{(supported ? string.Empty : " (nicht in diesem Format)")}",
                Tag = identifier,
            });
        }
    }

    public OutlookRulesVersion Version { get; }

    public RuleElementIdentifier? SelectedIdentifier { get; private set; }

    private void Accept(ListBox list)
    {
        if (list.SelectedItem is ListBoxItem { Tag: RuleElementIdentifier identifier })
        {
            SelectedIdentifier = identifier;
            DialogResult = true;
        }
    }
}
