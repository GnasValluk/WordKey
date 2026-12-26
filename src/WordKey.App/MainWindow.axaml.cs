using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media;
using Avalonia.Platform.Storage;
using WordKey.App.Services;
using WordKey.App.ViewModels;
using WordKey.Engine;

namespace WordKey.App;

public partial class MainWindow : Window
{
    private readonly AppSettings _settings;

    public MainWindow()
        : this(null)
    {
    }

    public MainWindow(MainViewModel? viewModel)
    {
        InitializeComponent();
        _settings = AppSettings.Load();

        Width = _settings.Width;
        Height = _settings.Height;
        if (_settings.Left is { } left && _settings.Top is { } top)
        {
            WindowStartupLocation = WindowStartupLocation.Manual;
            Position = new PixelPoint((int)left, (int)top);
        }

        var vm = viewModel ?? new MainViewModel(new WordKeyEngine(), new ShellService(this));
        DataContext = vm;

        // Tunnel so list navigation / Esc / F1 still work when a child control (e.g. ScrollViewer) would consume them.
        AddHandler(KeyDownEvent, OnWindowKeyDown, RoutingStrategies.Tunnel);

        Opened += (_, _) => UpdateWindowStateVisual();
        Closing += (_, _) =>
        {
            (DataContext as MainViewModel)?.CancelFix();
            SaveSettings();
        };
    }

    protected override void OnPropertyChanged(AvaloniaPropertyChangedEventArgs change)
    {
        base.OnPropertyChanged(change);
        if (change.Property == WindowStateProperty)
        {
            UpdateWindowStateVisual();
        }
    }

    // ----- Title bar -----

    private void OnTitleBarPointerPressed(object? sender, PointerPressedEventArgs e)
    {
        if (!e.GetCurrentPoint(this).Properties.IsLeftButtonPressed) return;
        if (e.ClickCount == 2)
        {
            ToggleMaximize();
            e.Handled = true;
            return;
        }

        if (WindowState == WindowState.Normal)
        {
            BeginMoveDrag(e);
            e.Handled = true;
        }
    }

    private void OnMinimizeClick(object? sender, RoutedEventArgs e)
    {
        WindowState = WindowState.Minimized;
    }

    private void OnMaximizeClick(object? sender, RoutedEventArgs e)
    {
        ToggleMaximize();
    }

    private void OnCloseClick(object? sender, RoutedEventArgs e)
    {
        Close();
    }

    private void ToggleMaximize()
    {
        WindowState = WindowState == WindowState.Maximized ? WindowState.Normal : WindowState.Maximized;
    }

    private void UpdateWindowStateVisual()
    {
        var key = WindowState == WindowState.Maximized ? "IconRestore" : "IconMaximize";
        if (this.TryFindResource(key, out var resource) && resource is Geometry geometry)
        {
            MaxRestoreIcon.Data = geometry;
        }
    }

    // ----- Settings -----

    private void SaveSettings()
    {
        if (WindowState == WindowState.Normal)
        {
            _settings.Width = Width;
            _settings.Height = Height;
            _settings.Left = Position.X;
            _settings.Top = Position.Y;
        }

        _settings.Save();
    }

    // ----- Menu / title bar actions -----

    private void OnMenuShortcuts(object? sender, RoutedEventArgs e) => Execute(vm => vm.ToggleShortcutsCommand.Execute(null));

    private void OnMenuOverride(object? sender, RoutedEventArgs e) => Execute(vm => vm.OpenOverridePanelCommand.Execute(null));

    private void OnMenuAbout(object? sender, RoutedEventArgs e) => Execute(vm => vm.OpenAboutCommand.Execute(null));

    private void OnMenuExit(object? sender, RoutedEventArgs e) => Execute(vm => vm.ExitCommand.Execute(null));

    private void Execute(Action<MainViewModel> action)
    {
        if (DataContext is MainViewModel vm) action(vm);
    }

    // ----- Drop zone / file rows -----

    private void OnChooseFilesClick(object? sender, RoutedEventArgs e)
    {
        Execute(vm => vm.AddFilesCommand.Execute(null));
    }

    private void OnDropZonePointerPressed(object? sender, PointerPressedEventArgs e)
    {
        if (!e.GetCurrentPoint(this).Properties.IsLeftButtonPressed) return;
        Execute(vm => vm.AddFilesCommand.Execute(null));
        e.Handled = true;
    }

    private void OnRowPointerPressed(object? sender, PointerPressedEventArgs e)
    {
        if (!e.GetCurrentPoint(this).Properties.IsLeftButtonPressed) return;
        if (sender is Control { DataContext: FileItemViewModel item } && DataContext is MainViewModel vm)
        {
            vm.SelectedFile = item;
        }
    }

    private void OnRowDoubleTapped(object? sender, TappedEventArgs e)
    {
        if (sender is not Control { DataContext: FileItemViewModel item } || DataContext is not MainViewModel vm) return;
        vm.SelectedFile = item;
        if (item.State is FileItemState.Fixed or FileItemState.Clean)
        {
            vm.OpenFileFor(item);
        }

        e.Handled = true;
    }

    // ----- Overlays -----

    private void OnOverlayScrimPressed(object? sender, PointerPressedEventArgs e)
    {
        Execute(vm => vm.CloseOverlaysCommand.Execute(null));
        e.Handled = true;
    }

    private async void OnOverrideCheckBoxClick(object? sender, RoutedEventArgs e)
    {
        if (sender is CheckBox checkBox && DataContext is MainViewModel vm)
        {
            await vm.SetOverrideExceptionsAsync(checkBox.IsChecked == true);
        }
    }

    // ----- Drag & drop -----

    private void OnDragOver(object? sender, DragEventArgs e)
    {
        if (DataContext is not MainViewModel vm || vm.IsFixing)
        {
            e.DragEffects = DragDropEffects.None;
            return;
        }

        if (e.DataTransfer.Contains(DataFormat.File))
        {
            e.DragEffects = DragDropEffects.Copy;
            vm.SetDragOver(true);
            e.Handled = true;
        }
        else
        {
            e.DragEffects = DragDropEffects.None;
        }
    }

    private void OnDragLeave(object? sender, DragEventArgs e)
    {
        Execute(vm => vm.SetDragOver(false));
    }

    private async void OnDrop(object? sender, DragEventArgs e)
    {
        if (DataContext is not MainViewModel vm) return;
        vm.SetDragOver(false);
        if (e.DataTransfer is not IAsyncDataTransfer dataTransfer || !dataTransfer.Contains(DataFormat.File)) return;

        IStorageItem[]? items;
        try
        {
            items = await dataTransfer.TryGetFilesAsync();
        }
        catch (Exception)
        {
            return;
        }

        if (items is null) return;

        var paths = new List<string>();
        foreach (var item in items)
        {
            var path = item.TryGetLocalPath();
            if (!string.IsNullOrEmpty(path)) paths.Add(path);
        }

        e.Handled = true;
        await vm.AddPathsAsync(paths);
    }

    // ----- Keyboard shortcuts -----

    private void OnWindowKeyDown(object? sender, KeyEventArgs e)
    {
        if (DataContext is not MainViewModel vm) return;

        if (e.Key == Key.F1)
        {
            vm.ToggleShortcutsCommand.Execute(null);
            e.Handled = true;
            return;
        }

        if (e.Key == Key.Escape)
        {
            vm.HandleEscape();
            e.Handled = true;
            return;
        }

        if (e.KeyModifiers == KeyModifiers.Control && e.Key == Key.O)
        {
            if (!vm.IsAnyOverlayOpen) vm.AddFilesCommand.Execute(null);
            e.Handled = true;
            return;
        }

        if (e.KeyModifiers == (KeyModifiers.Control | KeyModifiers.Shift) && e.Key == Key.O)
        {
            if (!vm.IsAnyOverlayOpen) vm.OpenResultsFolderCommand.Execute(null);
            e.Handled = true;
            return;
        }

        var focused = FocusManager?.GetFocusedElement();
        if (focused is ComboBox or TextBox or MenuItem)
        {
            return;
        }

        if (vm.IsAnyOverlayOpen && e.Key is not (Key.Escape or Key.F1))
        {
            return;
        }

        switch (e.Key)
        {
            case Key.Delete when vm.SelectedFile is { } selected:
                vm.RemoveFile(selected);
                e.Handled = true;
                break;
            case Key.Up:
                vm.MoveSelection(-1);
                e.Handled = true;
                break;
            case Key.Down:
                vm.MoveSelection(1);
                e.Handled = true;
                break;
            case Key.Enter when focused is not (Button or ToggleButton or CheckBox) && !vm.IsAnyOverlayOpen:
                _ = vm.ExecuteEnterAsync();
                e.Handled = true;
                break;
        }
    }
}
