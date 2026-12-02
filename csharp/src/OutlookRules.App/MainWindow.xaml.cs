using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using OutlookRulesReader.Core;
using OutlookRulesReader.Core.Errors;
using OutlookRulesReader.Core.Export;
using OutlookRulesReader.App.Services;
using OutlookRulesReader.Core.IO;
using System.Windows.Data;
using OutlookRulesReader.App.ViewModels;

namespace OutlookRulesReader.App;

public partial class MainWindow : Window
{
    private readonly UndoRedoService undoRedo = new();
    private OutlookRules document = new();
    private string? currentFilePath;
    private bool isDirty;
    private bool suppressNotifications;
    private RuleViewModel? selectedRule;
    private RuleElement? selectedElement;
    private Point ruleDragStart;
    private bool ruleDragging;

    public MainWindow()
    {
        InitializeComponent();
        BuildMenus();
        BuildEvents();
        BuildFormats();
        Title = "OutlookRulesReader \u2013 " + Loc.Get("Untitled");
        Log(Loc.Get("StatusReady"));
    }

    private void BuildEvents()
    {
        EventBox.Items.Clear();
        EventBox.Items.Add(new ComboBoxItem { Content = Loc.Get("EventReceived"), Tag = RuleEventFlags.AfterReceived });
        EventBox.Items.Add(new ComboBoxItem { Content = Loc.Get("EventSent"), Tag = RuleEventFlags.AfterSent });
        EventBox.Items.Add(new ComboBoxItem { Content = Loc.Get("EventServerReceived"), Tag = RuleEventFlags.AfterServerReceived });
    }

    private void BuildFormats()
    {
        FormatBox.Items.Clear();
        FormatBox.Items.Add(new ComboBoxItem { Content = "Auto (Outlook 97 \u2026 M365)", Tag = (OutlookRulesVersion?)null });
        foreach (var version in new[]
        {
            OutlookRulesVersion.Outlook97, OutlookRulesVersion.Outlook97Profile, OutlookRulesVersion.Outlook98,
            OutlookRulesVersion.Outlook2000, OutlookRulesVersion.Outlook2002, OutlookRulesVersion.Outlook2003,
            OutlookRulesVersion.Outlook2007, OutlookRulesVersion.Outlook2010,
        })
        {
            FormatBox.Items.Add(new ComboBoxItem { Content = version.ToString(), Tag = (OutlookRulesVersion?)version });
        }

        FormatBox.SelectedIndex = 0;
    }

    private void BuildMenus()
    {
        MenuFile.Header = Loc.Get("MenuFile");
        MenuEdit.Header = Loc.Get("MenuEdit");
        MenuView.Header = Loc.Get("MenuView");
        MenuHelp.Header = Loc.Get("MenuHelp");
        ButtonOpen.Content = Loc.Get("ToolbarOpen");
        ButtonSave.Content = Loc.Get("ToolbarSave");
        ButtonUndo.Content = Loc.Get("ToolbarUndo");
        ButtonRedo.Content = Loc.Get("ToolbarRedo");
        ButtonAddRule.Content = Loc.Get("ToolbarAdd");
        ButtonDuplicateRule.Content = Loc.Get("ToolbarDuplicate");
        ButtonDeleteRule.Content = Loc.Get("ToolbarDelete");
        ButtonMoveUp.Content = "\u2191 " + Loc.Get("ToolbarUp");
        ButtonMoveDown.Content = "\u2193 " + Loc.Get("ToolbarDown");
        ButtonSaveAs.Content = Loc.Get("MenuSaveAs");
        ButtonExport.Content = Loc.Get("MenuExport");
        LabelFormat.Text = Loc.Get("SaveAsFormat");
        SearchBox.Tag = Loc.Get("SearchHint");
        TabHex.Header = Loc.Get("TabHex");
        TabErrors.Header = Loc.Get("TabErrors");
        TabLog.Header = Loc.Get("TabLog");
        ConditionsGroup.Header = Loc.Get("GroupConditions");
        ActionsGroup.Header = Loc.Get("GroupActions");
        ExceptionsGroup.Header = Loc.Get("GroupExceptions");
        LabelRuleName.Text = Loc.Get("ColumnName") + ":";
        LabelEvent.Text = Loc.Get("ColumnEvent") + ":";
        HexParametersLabel.Text = "Hex (raw parameters, read only)";

        MenuFile.Items.Clear();
        AddMenu(MenuFile, "MenuOpen", OnOpenClick);
        var recent = AddMenu(MenuFile, "MenuRecentFiles", null);
        RebuildRecentMenu(recent);
        AddMenu(MenuFile, "MenuSave", OnSaveClick);
        AddMenu(MenuFile, "MenuSaveAs", OnSaveAsClick);
        AddMenu(MenuFile, "MenuExport", OnExportClick);
        AddMenu(MenuFile, "MenuExit", (_, _) => Close());

        MenuEdit.Items.Clear();
        AddMenu(MenuEdit, "MenuUndo", OnUndoClick);
        AddMenu(MenuEdit, "MenuRedo", OnRedoClick);
        MenuEdit.Items.Add(new Separator());
        AddMenu(MenuEdit, "MenuAddRule", OnAddRuleClick);
        AddMenu(MenuEdit, "MenuDuplicateRule", OnDuplicateRuleClick);
        AddMenu(MenuEdit, "MenuDeleteRule", OnDeleteRuleClick);
        AddMenu(MenuEdit, "MenuRenameRule", OnRenameClick);
        MenuEdit.Items.Add(new Separator());
        AddMenu(MenuEdit, "MenuAddElement", OnAddElementClick);

        MenuView.Items.Clear();
        var theme = AddMenu(MenuView, "MenuTheme", null);
        AddRadioMenu(theme, "MenuThemeAuto", "Auto");
        AddRadioMenu(theme, "MenuThemeLight", "Light");
        AddRadioMenu(theme, "MenuThemeDark", "Dark");
        var language = AddMenu(MenuView, "MenuLanguage", null);
        AddRadioMenu(language, "Deutsch", "de", true);
        AddRadioMenu(language, "English", "en", false);

        MenuHelp.Items.Clear();
        AddMenu(MenuHelp, "MenuAbout", OnAboutClick);
    }

    private MenuItem AddMenu(MenuItem parent, string key, RoutedEventHandler? handler)
    {
        var item = new MenuItem { Header = Loc.Get(key) };
        if (handler is not null)
        {
            item.Click += handler;
        }

        parent.Items.Add(item);
        return item;
    }

    private void AddRadioMenu(MenuItem parent, string key, string tag, bool isLanguage)
    {
        var item = new MenuItem { Header = Loc.Get(key), Tag = tag, IsCheckable = true, IsChecked = false };
        item.Click += (_, _) =>
        {
            if (isLanguage)
            {
                AppSettings.Current.Language = (string)tag;
                AppSettings.Save(AppSettings.Current);
                System.Threading.Thread.CurrentThread.CurrentUICulture =
                    System.Globalization.CultureInfo.GetCultureInfo((string)tag);
                System.Threading.Thread.CurrentThread.CurrentCulture =
                    System.Globalization.CultureInfo.GetCultureInfo((string)tag);
                BuildMenus();
            }
            else
            {
                AppSettings.Current.Theme = (string)tag;
                AppSettings.Save(AppSettings.Current);
                ThemeService.Apply((string)tag);
            }

            foreach (var sibling in parent.Items.OfType<MenuItem>())
            {
                sibling.IsChecked = sibling == item;
            }
        };
        parent.Items.Add(item);
    }

    private void AddRadioMenu(MenuItem parent, string key, string tag)
    {
        var item = new MenuItem { Header = Loc.Get(key), Tag = tag, IsCheckable = true, IsChecked = false };
        item.Click += (_, _) =>
        {
            AppSettings.Current.Theme = (string)tag;
            AppSettings.Save(AppSettings.Current);
            ThemeService.Apply((string)tag);
            foreach (var sibling in parent.Items.OfType<MenuItem>())
            {
                sibling.IsChecked = sibling == item;
            }
        };
        parent.Items.Add(item);
    }

    private void RebuildRecentMenu(MenuItem recent)
    {
        recent.Items.Clear();
        foreach (string path in AppSettings.Current.RecentFiles)
        {
            var item = new MenuItem { Header = path };
            item.Click += (_, _) => OpenFile(path);
            recent.Items.Add(item);
        }
    }

    private void OnAboutClick(object sender, RoutedEventArgs e)
    {
        MessageBox.Show(
            Loc.Get("AboutText") + "\n\n" +
            "Port of hughbe/OutlookRulesReader (Swift) to C#/.NET 8 + WPF.\n" +
            "MIT License \u00a9 hughbe \u2013 https://github.com/hughbe/OutlookRulesReader",
            Loc.Get("AboutTitle"), MessageBoxButton.OK, MessageBoxImage.Information);
    }
private ObservableCollection<RuleViewModel> Rows { get; } = new();

    public async void OpenFile(string path)
    {
        StatusText.Text = string.Format(Loc.Get("StatusLoaded"), path) + " \u2026";
        string file = path;
        byte[] data;
        try
        {
            data = await Task.Run(() => File.ReadAllBytes(file));
        }
        catch (Exception error)
        {
            MessageBox.Show(Loc.Get("OpenError") + "\n" + error.Message, Loc.Get("ErrorTitle"),
                MessageBoxButton.OK, MessageBoxImage.Error);
            return;
        }

        OutlookRules? parsed = null;
        List<string> errors = new();
        try
        {
            parsed = await Task.Run(() => new OutlookRules(data));
        }
        catch (OutlookRulesReadException error)
        {
            errors.Add(error.Message);
        }
        catch (OutlookRulesException error)
        {
            errors.Add(error.Message);
        }
        catch (Exception error)
        {
            errors.Add(error.ToString());
        }

        if (parsed is null)
        {
            ErrorsView.Text = string.Join("\n", errors);
            DetailTabs.SelectedItem = TabErrors;
            StatusText.Text = Loc.Get("StatusReady");
            Log("Fehler beim Lesen: " + file + ": " + string.Join("; ", errors));
            return;
        }

        undoRedo.Clear();
        document = parsed;
        currentFilePath = file;
        isDirty = false;
        RebuildRows();
        UpdateHexView();
        ErrorsView.Text = "";
        foreach (var rule in document.Rules.Where(rule => rule.UnparsedReason is not null))
        {
            ErrorsView.Text += $"{rule.Name}: {rule.UnparsedReason!.Reason}\n";
        }

        AppSettings.AddRecentFile(file);
        RebuildRecentMenu(MenuFile.Items.OfType<MenuItem>().First(item => item.Header.ToString()!.Contains(Loc.Get("MenuRecentFiles").Replace("_", string.Empty))));
        MarkDirty();
        isDirty = false;
        DirtyText.Text = "";
        StatusText.Text = string.Format(Loc.Get("StatusLoaded"), Path.GetFileName(file));
        Log("Gelesen: " + file + $" ({document.Rules.Count} Regeln, {data.Length} Bytes)");
    }

    private void RebuildRows()
    {
        suppressNotifications = true;
        Rows.Clear();
        for (int index = 0; index < document.Rules.Count; index++)
        {
            Rows.Add(new RuleViewModel(this, document.Rules[index], index));
        }

        suppressNotifications = false;
        RulesList.ItemsSource = new CollectionViewSource { Source = Rows }.View;
        ((ICollectionView)RulesList.ItemsSource).Filter = FilterRow;
        if (Rows.Count > 0)
        {
            RulesList.SelectedIndex = 0;
        }
        else
        {
            ShowRule(null);
        }
    }

    private bool FilterRow(object item)
    {
        if (item is not RuleViewModel row)
        {
            return false;
        }

        string filter = SearchBox.Text ?? "";
        if (filter.Length == 0)
        {
            return true;
        }

        return row.Name.Contains(filter, StringComparison.OrdinalIgnoreCase)
            || row.Rule.Text.Contains(filter, StringComparison.OrdinalIgnoreCase);
    }

    private void OnSearchChanged(object sender, TextChangedEventArgs e)
    {
        if (RulesList.ItemsSource is ICollectionView view)
        {
            view.Refresh();
        }
    }

    private void OnRuleSelected(object sender, SelectionChangedEventArgs e)
    {
        selectedRule = RulesList.SelectedItem as RuleViewModel;
        ShowRule(selectedRule);
    }

    public void BeginChange()
    {
        if (suppressNotifications)
        {
            return;
        }

        try
        {
            undoRedo.PushState(document.GetData());
        }
        catch (Exception)
        {
        }
    }

    public void MarkDirty()
    {
        if (suppressNotifications)
        {
            return;
        }

        isDirty = true;
        DirtyText.Text = "\u25cf " + Loc.Get("StatusUnsaved");
        UpdateHexView();
    }

    private void UpdateHexView()
    {
        try
        {
            byte[] data = document.GetData();
            HexView.Text = HexDump(data, 4096);
        }
        catch (Exception error)
        {
            HexView.Text = error.Message;
        }
    }

    private static string HexDump(byte[] data, int maxBytes)
    {
        var builder = new StringBuilder();
        int count = Math.Min(data.Length, maxBytes);
        for (int offset = 0; offset < count; offset += 16)
        {
            builder.Append($"{offset:x8}  ");
            for (int i = 0; i < 16; i++)
            {
                builder.Append(offset + i < count ? $"{data[offset + i]:x2} " : "   ");
                if (i == 7)
                {
                    builder.Append(' ');
                }
            }

            builder.Append(' ');
            for (int i = 0; i < 16 && offset + i < count; i++)
            {
                byte b = data[offset + i];
                builder.Append(b >= 0x20 && b < 0x7F ? (char)b : '.');
            }

            builder.Append('\n');
        }

        if (data.Length > maxBytes)
        {
            builder.Append($"... ({data.Length - maxBytes} weitere Bytes)");
        }

        return builder.ToString();
    }

    private void Log(string message)
    {
        LogView.Text += $"[{DateTime.Now:HH:mm:ss}] {message}\n";
    }
    private void ShowRule(RuleViewModel? row)
    {
        selectedElement = null;
        UnparsedWarningText.Text = row?.Rule.UnparsedReason is not null ? Loc.Get("UnparsedWarning") : "";
        if (row is null)
        {
            RuleNameBox.Text = "";
            ElementSentence.Text = Loc.Get("NoRuleSelected");
            BuildElementPanels(null);
            PropertyGrid.ItemsSource = null;
            ParameterHexView.Text = "";
            return;
        }

        suppressNotifications = true;
        RuleNameBox.Text = row.Rule.Name;
        EventBox.SelectedIndex = row.Rule.EventFlags switch
        {
            RuleEventFlags.AfterReceived => 0,
            RuleEventFlags.AfterSent => 1,
            RuleEventFlags.AfterServerReceived => 2,
            _ => 0,
        };
        suppressNotifications = false;

        ElementSentence.Text = row.Rule.Text;
        BuildElementPanels(row.Rule);
        PropertyGrid.ItemsSource = null;
        ParameterHexView.Text = "";
    }

    private void BuildElementPanels(Rule? rule)
    {
        FillGroup(ConditionsGroup, rule?.Conditions);
        FillGroup(ActionsGroup, rule?.Actions);
        FillGroup(ExceptionsGroup, rule?.Exceptions);
    }

    private void FillGroup(GroupBox group, IList<RuleElement>? elements)
    {
        var panel = new StackPanel();
        if (elements is not null)
        {
            foreach (var element in elements)
            {
                var item = new RadioButton
                {
                    Content = element.Text,
                    Margin = new Thickness(12, 2, 4, 2),
                    GroupName = "element" + group.Name,
                    Tag = element,
                };
                item.Checked += OnElementSelected;
                panel.Children.Add(item);
            }
        }

        group.Content = panel;
    }

    private void OnElementSelected(object sender, RoutedEventArgs e)
    {
        if (sender is RadioButton { Tag: RuleElement element })
        {
            selectedElement = element;
            ElementSentence.Text = element.Text;
            var viewModel = new ElementViewModel(element);
            PropertyGrid.ItemsSource = viewModel.Properties;
            ParameterHexView.Text = viewModel.ParameterHex;
        }
    }

    private void RuleEnabledChanged(object sender, RoutedEventArgs e)
    {
    }

    private void OnRuleNameChanged(object sender, TextChangedEventArgs e)
    {
        if (suppressNotifications || selectedRule is null)
        {
            return;
        }

        BeginChange();
        selectedRule.Rule.Name = RuleNameBox.Text;
        MarkDirty();
        selectedRule.Refresh();
        ElementSentence.Text = selectedRule.Rule.Text;
    }

    private void OnEventChanged(object sender, SelectionChangedEventArgs e)
    {
        if (suppressNotifications || selectedRule is null || EventBox.SelectedItem is not ComboBoxItem item)
        {
            return;
        }

        BeginChange();
        selectedRule.Rule.EventFlags = (RuleEventFlags)item.Tag;
        MarkDirty();
        selectedRule.Refresh();
        ElementSentence.Text = selectedRule.Rule.Text;
        BuildElementPanels(selectedRule.Rule);
    }

private void OnFormatChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
    {
        MarkDirty();
    }

    private void OnOpenClick(object sender, RoutedEventArgs e)
    {
        var dialog = new Microsoft.Win32.OpenFileDialog
        {
            Filter = Loc.Get("Files"),
        };
        if (dialog.ShowDialog(this) == true)
        {
            OpenFile(dialog.FileName);
        }
    }

    private void OnSaveClick(object sender, RoutedEventArgs e)
    {
        SaveDocument(currentFilePath);
    }

    private void OnSaveAsClick(object sender, RoutedEventArgs e)
    {
        var dialog = new Microsoft.Win32.SaveFileDialog
        {
            Filter = Loc.Get("Files"),
        };
        if (dialog.ShowDialog(this) != true)
        {
            return;
        }

        SaveDocument(dialog.FileName);
    }

    private void SaveDocument(string? path)
    {
        if (path is null)
        {
            OnSaveAsClick(this, new RoutedEventArgs());
            return;
        }

        var version = FormatBox.SelectedItem is ComboBoxItem { Tag: OutlookRulesVersion selected }
            ? selected : (OutlookRulesVersion?)null;

        if (version is not null)
        {
            var unsupported = document.UnsupportedRules(version!.Value)
                .Where(rule => rule.SourceVersion != version).ToList();
            if (unsupported.Count > 0)
            {
                string list = string.Join("\n", unsupported.Select(r => "\u2022 " + r.Name));
                MessageBox.Show(
                    Loc.Get("FilterUnsavableMessage") + "\n\n" + list,
                    Loc.Get("FilterUnsavableTitle"), MessageBoxButton.OKCancel, MessageBoxImage.Warning);
            }
        }

        try
        {
            if (File.Exists(path))
            {
                string backup = path + ".bak";
                File.Copy(path, backup, overwrite: true);
                Log(Loc.Get("BackupCreated", backup));
            }

            document.Write(path, version);
            currentFilePath = path;
            isDirty = false;
            DirtyText.Text = "";
            StatusText.Text = string.Format(Loc.Get("StatusSaved"), Path.GetFileName(path));
            AppSettings.AddRecentFile(path);
            Log(Loc.Get("StatusSaved", path));
            UpdateHexView();
        }
        catch (Exception error)
        {
            MessageBox.Show(error.Message, Loc.Get("ErrorTitle"), MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnExportClick(object sender, RoutedEventArgs e)
    {
        var dialog = new Microsoft.Win32.SaveFileDialog
        {
            Filter = Loc.Get("ExportFormats"),
        };
        if (dialog.ShowDialog(this) != true)
        {
            return;
        }

        string extension = Path.GetExtension(dialog.FileName).ToLowerInvariant();
        var format = extension switch
        {
            ".md" => ExportFormat.Markdown,
            ".json" => ExportFormat.Json,
            ".csv" => ExportFormat.Csv,
            _ => ExportFormat.Text,
        };

        try
        {
            File.WriteAllText(dialog.FileName, RuleExporter.Export(document, format));
            StatusText.Text = string.Format(Loc.Get("StatusSaved"), dialog.FileName);
            Log("Export: " + dialog.FileName);
        }
        catch (Exception error)
        {
            MessageBox.Show(Loc.Get("ExportError") + "\n" + error.Message, Loc.Get("ErrorTitle"),
                MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnUndoClick(object sender, RoutedEventArgs e)
    {
        if (!undoRedo.CanUndo || currentFilePath is null)
        {
            return;
        }

        byte[]? previous = undoRedo.Undo(document.GetData());
        if (previous is not null)
        {
            document = new OutlookRules(previous);
            RebuildRows();
            UpdateHexView();
            isDirty = true;
            DirtyText.Text = "\u25cf " + Loc.Get("StatusUnsaved");
        }
    }

    private void OnRedoClick(object sender, RoutedEventArgs e)
    {
        if (!undoRedo.CanRedo || currentFilePath is null)
        {
            return;
        }

        byte[]? next = undoRedo.Redo(document.GetData());
        if (next is not null)
        {
            document = new OutlookRules(next);
            RebuildRows();
            UpdateHexView();
            isDirty = true;
            DirtyText.Text = "\u25cf " + Loc.Get("StatusUnsaved");
        }
    }

    private void OnAddRuleClick(object sender, RoutedEventArgs e)
    {
        BeginChange();
        var rule = new Rule(RuleEventFlags.AfterReceived, NewRuleName());
        int index = selectedRule is null ? document.Rules.Count : document.Rules.IndexOf(selectedRule.Rule) + 1;
        document.Rules.Insert(index, rule);
        RebuildRows();
        RulesList.SelectedIndex = index;
        MarkDirty();
        Log("Regel hinzugef\u00fcgt: " + rule.Name);
    }

    private string NewRuleName()
    {
        int index = 1;
        while (document.Rules.Any(existing => existing.Name == $"Regel {index}"))
        {
            index++;
        }

        return $"Regel {index}";
    }

    private void OnDuplicateRuleClick(object sender, RoutedEventArgs e)
    {
        if (selectedRule is null)
        {
            return;
        }

        BeginChange();
        var source = selectedRule.Rule;
        var clone = new Rule(source.EventFlags, source.Name + " (Kopie)", source.TemplateName, source.Enabled,
            source.ItemTypes, source.Conditions.Select(CloneElement).ToList(),
            source.Actions.Select(CloneElement).ToList(), source.Exceptions.Select(CloneElement).ToList());
        int index = document.Rules.IndexOf(source) + 1;
        document.Rules.Insert(index, clone);
        RebuildRows();
        RulesList.SelectedIndex = index;
        MarkDirty();
    }

    private static RuleElement CloneElement(RuleElement element)
    {
        var clones = element.Parameters
            .Select(parameter => (RuleParameter)CloneParameter(element.Identifier, parameter))
            .ToList();
        return new RuleElement(element.Identifier, clones.ToArray());
    }

    private static RuleParameter CloneParameter(RuleElementIdentifier identifier, RuleParameter parameter)
    {
        var stream = new OutputDataStream();
        parameter.Write(stream, OutlookRulesVersion.Outlook2010);
        return RuleElementIdentifierInfo.ReadParameter(identifier, new DataStream(stream.Data), OutlookRulesVersion.Outlook2010);
    }

    private void OnDeleteRuleClick(object sender, RoutedEventArgs e)
    {
        if (selectedRule is null)
        {
            return;
        }

        if (MessageBox.Show(
                Loc.Get("ConfirmDelete", selectedRule.Rule.Name), Loc.Get("ConfirmTitle"),
                MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
        {
            return;
        }

        BeginChange();
        int index = document.Rules.IndexOf(selectedRule.Rule);
        document.Rules.RemoveAt(index);
        RebuildRows();
        MarkDirty();
        Log("Regel gel\u00f6scht: " + selectedRule.Rule.Name);
    }

    private void OnRenameClick(object sender, RoutedEventArgs e)
    {
        if (selectedRule is null)
        {
            return;
        }

        string? newName = Prompt(Loc.Get("RenameTitle"), selectedRule.Rule.Name);
        if (string.IsNullOrWhiteSpace(newName))
        {
            return;
        }

        BeginChange();
        selectedRule.Rule.Name = newName;
        MarkDirty();
        selectedRule.Refresh();
        RuleNameBox.Text = newName;
    }

    private void OnAddElementClick(object sender, RoutedEventArgs e)
    {
        if (selectedRule is null)
        {
            return;
        }

        var version = FormatBox.SelectedItem is ComboBoxItem { Tag: OutlookRulesVersion selected }
            ? selected : selectedRule.Rule.SourceVersion ?? OutlookRulesVersion.Outlook2010;
        var window = new AddElementWindow(version)
        {
            Owner = this,
        };
        if (window.ShowDialog() == true && window.SelectedIdentifier is { } identifier)
        {
            BeginChange();
            selectedRule.Rule.Elements.Add(new RuleElement(identifier));
            selectedRule.Refresh();
            MarkDirty();
            ShowRule(selectedRule);
        }
    }

    private void OnMoveUpClick(object sender, RoutedEventArgs e) => MoveRule(-1);

    private void OnMoveDownClick(object sender, RoutedEventArgs e) => MoveRule(1);

    private void MoveRule(int direction)
    {
        if (selectedRule is null)
        {
            return;
        }

        int index = document.Rules.IndexOf(selectedRule.Rule);
        int target = index + direction;
        if (target < 0 || target >= document.Rules.Count)
        {
            return;
        }

        BeginChange();
        (document.Rules[index], document.Rules[target]) = (document.Rules[target], document.Rules[index]);
        RebuildRows();
        RulesList.SelectedIndex = target;
        MarkDirty();
    }

    private void RuleList_MouseDoubleClick(object sender, MouseButtonEventArgs e)
    {
        OnRenameClick(sender, e);
    }

    private void RuleList_PreviewMouseDown(object sender, MouseButtonEventArgs e)
    {
        if (e.LeftButton == MouseButtonState.Pressed)
        {
            ruleDragStart = e.GetPosition(RulesList);
            ruleDragging = false;
        }
    }

    private void RuleList_PreviewMouseMove(object sender, MouseEventArgs e)
    {
        if (e.LeftButton != MouseButtonState.Pressed || ruleDragging)
        {
            return;
        }

        Point position = e.GetPosition(RulesList);
        if (Math.Abs(position.X - ruleDragStart.X) > SystemParameters.MinimumHorizontalDragDistance
            || Math.Abs(position.Y - ruleDragStart.Y) > SystemParameters.MinimumVerticalDragDistance)
        {
            ruleDragging = true;
            if (RulesList.SelectedItem is RuleViewModel row)
            {
                var data = new DataObject("ruleIndex", document.Rules.IndexOf(row.Rule));
                DragDrop.DoDragDrop(RulesList, data, DragDropEffects.Move);
            }
        }
    }

    private void RuleList_DragOver(object sender, DragEventArgs e)
    {
        e.Effects = e.Data.GetDataPresent("ruleIndex") ? DragDropEffects.Move : DragDropEffects.None;
        e.Handled = true;
    }

    private void RuleList_Drop(object sender, DragEventArgs e)
    {
        if (e.Data.GetDataPresent("ruleIndex") && e.OriginalSource is DependencyObject hit)
        {
            int sourceIndex = (int)e.Data.GetData("ruleIndex");
            var item = ItemsControl.ContainerFromElement(RulesList, hit) as ListBoxItem;
            int targetIndex = item is null
                ? document.Rules.Count - 1
                : document.Rules.IndexOf(((RuleViewModel)item.Content).Rule);
            if (targetIndex >= 0 && targetIndex != sourceIndex)
            {
                BeginChange();
                var moved = document.Rules[sourceIndex];
                document.Rules.RemoveAt(sourceIndex);
                document.Rules.Insert(targetIndex, moved);
                RebuildRows();
                RulesList.SelectedIndex = targetIndex;
                MarkDirty();
            }
        }

        e.Handled = true;
    }

    private void Window_DragOver(object sender, DragEventArgs e)
    {
        e.Effects = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private void Window_Drop(object sender, DragEventArgs e)
    {
        if (e.Data.GetData(DataFormats.FileDrop) is string[] files && files.Length > 0 && File.Exists(files[0]))
        {
            OpenFile(files[0]);
        }

        e.Handled = true;
    }

    private static string? Prompt(string title, string initial)
    {
        var window = new Window
        {
            Title = title,
            Width = 380,
            Height = 140,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            ResizeMode = ResizeMode.NoResize,
        };
        var box = new TextBox { Text = initial, Margin = new Thickness(12) };
        var ok = new Button { Content = "OK", Width = 80, IsDefault = true, Margin = new Thickness(4) };
        var cancel = new Button { Content = "Abbrechen", Width = 80, IsCancel = true, Margin = new Thickness(4) };
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
        buttons.Children.Add(ok);
        buttons.Children.Add(cancel);
        var panel = new DockPanel();
        DockPanel.SetDock(buttons, Dock.Bottom);
        panel.Children.Add(buttons);
        panel.Children.Add(box);
        window.Content = panel;
        string? result = null;
        ok.Click += (_, _) =>
        {
            result = box.Text;
            window.DialogResult = true;
        };
        box.Loaded += (_, _) => box.SelectAll();
        window.ShowDialog();
        return result;
    }
}
