using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.Text;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Controls.Templates;
using Avalonia.Layout;
using Avalonia.Media.Imaging;
using Avalonia.Platform.Storage;
using Avalonia.Threading;
using SharpHook;
using SharpHook.Data;
using SharpHook.Providers;
using StepRecorder.Helpers;
using StepRecorder.Models;
using StepRecorder.Services;
using SkiaSharp;

namespace StepRecorder.Linux;

public sealed class MainWindow : Window
{
    private readonly AppSettings _settings;
    private readonly ExportService _exporter = new();
    private readonly ObservableCollection<RecordingStep> _steps = new();
    private readonly SemaphoreSlim _captureLock = new(1, 1);
    private readonly StringBuilder _keyBuffer = new();
    private readonly object _keyLock = new();

    private readonly TextBox _sessionName = new();
    private readonly TextBox _outputFolder = new();
    private readonly ComboBox _language = new();
    private readonly CheckBox _captureClicks = new();
    private readonly CheckBox _recordKeys = new();
    private readonly CheckBox _captureHotkeys = new();
    private readonly TextBlock _fullCaptureHotkeyLabel = new();
    private readonly Button _fullCaptureHotkeyButton = new();
    private readonly TextBlock _cropCaptureHotkeyLabel = new();
    private readonly Button _cropCaptureHotkeyButton = new();
    private readonly TextBlock _stopRecordingHotkeyLabel = new();
    private readonly Button _stopRecordingHotkeyButton = new();

    private bool _isListeningForHotkey;
    private int _hotkeyToSet; // 0: Full, 1: Crop, 2: Stop
    private readonly CheckBox _exportPdf = new();
    private readonly CheckBox _exportMht = new();
    private readonly CheckBox _exportWord = new();
    private readonly Button _startButton = new();
    private readonly Button _stopButton = new();
    private readonly TextBlock _status = new();
    private readonly ListBox _stepList = new();
    private readonly TextBlock _stepDetails = new();
    private readonly TextBox _description = new();
    private readonly Image _preview = new();

    private LinuxInputHookService? _inputHook;
    private RecordingSession? _session;
    private bool _recording;
    private bool _sessionExported;
    private Bitmap? _previewBitmap;
    private bool _initializing = true;
    private volatile bool _windowIsActive;
    private bool _hasAbsoluteMouseCoordinates;
    private bool _controlDown;
    private bool _shiftDown;
    private bool _altDown;
    private bool _winDown;

    public MainWindow(AppSettings settings, RecordingSession? existingSession = null, bool existingSessionExported = false)
    {
        _settings = settings;
        _session = existingSession;
        _sessionExported = existingSessionExported;
        if (existingSession is not null)
            foreach (var step in existingSession.Steps)
                _steps.Add(step);

        Title = "StepRecorder";
        Width = 1040;
        Height = 760;
        MinWidth = 780;
        MinHeight = 600;
        WindowStartupLocation = WindowStartupLocation.CenterScreen;

        Content = BuildLayout();
        LoadSettings();
        WireEvents();
        _initializing = false;
        SetRecordingUi(false);
        _status.Text = L10n.T("LinuxReady");
        Activated += (_, _) => _windowIsActive = true;
        Deactivated += (_, _) => _windowIsActive = false;
        Closing += (_, _) =>
        {
            StopRecording();
            SaveSettings();
            _previewBitmap?.Dispose();
        };
    }

    private Control BuildLayout()
    {
        var root = new Grid
        {
            RowDefinitions = new RowDefinitions("Auto,*,Auto")
        };

        var header = new Border
        {
            Background = Avalonia.Media.Brushes.DodgerBlue,
            Padding = new Thickness(24, 16),
            Child = new StackPanel
            {
                Children =
                {
                    new TextBlock
                    {
                        Text = "StepRecorder",
                        FontSize = 23,
                        FontWeight = Avalonia.Media.FontWeight.Bold,
                        Foreground = Avalonia.Media.Brushes.White
                    },
                    new TextBlock
                    {
                        Text = L10n.T("LinuxCaptureNote"),
                        FontSize = 12,
                        TextWrapping = Avalonia.Media.TextWrapping.Wrap,
                        Foreground = Avalonia.Media.Brushes.White,
                        Opacity = 0.9,
                        MaxWidth = 900
                    }
                }
            }
        };
        root.Children.Add(header);
        Grid.SetRow(header, 0);

        var tabs = new TabControl
        {
            Margin = new Thickness(12),
            Items =
            {
                new TabItem { Header = L10n.T("LinuxSessionTab"), Content = BuildSessionTab() },
                new TabItem { Header = L10n.T("LinuxRecordingTab"), Content = BuildRecordingTab() },
                new TabItem { Header = L10n.T("LinuxStepsTab"), Content = BuildStepsTab() },
                new TabItem { Header = L10n.T("LinuxExportTab"), Content = BuildExportTab() }
            }
        };
        root.Children.Add(tabs);
        Grid.SetRow(tabs, 1);

        var footer = new Border
        {
            Padding = new Thickness(14, 8),
            Background = Avalonia.Media.Brushes.Gainsboro,
            Child = _status
        };
        root.Children.Add(footer);
        Grid.SetRow(footer, 2);

        return root;
    }

    private Control BuildSessionTab()
    {
        var panel = NewFormPanel();
        panel.Children.Add(Field(L10n.T("LinuxSessionName"), _sessionName));

        var folderRow = new Grid { ColumnDefinitions = new ColumnDefinitions("*,Auto") };
        folderRow.Children.Add(_outputFolder);
        var browse = new Button { Content = L10n.T("LinuxBrowse"), Margin = new Thickness(8, 0, 0, 0) };
        browse.Click += async (_, _) => await BrowseFolderAsync();
        folderRow.Children.Add(browse);
        Grid.SetColumn(browse, 1);
        panel.Children.Add(Field(L10n.T("LinuxOutputFolder"), folderRow));

        _language.Items.Add(L10n.T("LanguageCzech"));
        _language.Items.Add(L10n.T("LanguageEnglish"));
        panel.Children.Add(Field(L10n.T("LanguageLabel"), _language));

        panel.Children.Add(new TextBlock
        {
            Text = L10n.T("LinuxExportFormats"),
            FontSize = 15,
            FontWeight = Avalonia.Media.FontWeight.SemiBold,
            Margin = new Thickness(0, 14, 0, 4)
        });
        panel.Children.Add(_exportPdf);
        panel.Children.Add(_exportMht);
        panel.Children.Add(_exportWord);

        _startButton.Content = L10n.T("LinuxStart");
        _startButton.HorizontalAlignment = HorizontalAlignment.Left;
        _startButton.Margin = new Thickness(0, 14, 0, 0);
        panel.Children.Add(_startButton);

        return new ScrollViewer { Content = panel };
    }

    private Control BuildRecordingTab()
    {
        var panel = NewFormPanel();
        _captureClicks.Content = L10n.T("LinuxRecordClicks");
        _recordKeys.Content = L10n.T("LinuxRecordKeys");
        panel.Children.Add(_captureClicks);
        panel.Children.Add(_recordKeys);

        panel.Children.Add(new TextBlock
        {
            Text = L10n.T("LinuxRecordHotkeys"),
            FontSize = 15,
            FontWeight = Avalonia.Media.FontWeight.SemiBold,
            Margin = new Thickness(0, 14, 0, 4)
        });

        var hotkeysPanel = new StackPanel
        {
            Spacing = 10,
            Margin = new Thickness(0, 10, 0, 0)
        };

        _captureHotkeys.Content = L10n.T("LinuxCaptureOnHotkey");
        _captureHotkeys.IsChecked = _settings.CaptureOnHotkey;
        _captureHotkeys.IsCheckedChanged += (_, _) => SaveSettings();
        hotkeysPanel.Children.Add(_captureHotkeys);

        _fullCaptureHotkeyLabel.Text = _settings.HotkeyFullCapture.DisplayText;
        _fullCaptureHotkeyButton.Content = L10n.T("SetFullHotkey");
        _fullCaptureHotkeyButton.Click += (_, _) =>
        {
            _hotkeyToSet = 0;
            _isListeningForHotkey = true;
            _fullCaptureHotkeyButton.IsEnabled = false;
            _cropCaptureHotkeyButton.IsEnabled = false;
            _stopRecordingHotkeyButton.IsEnabled = false;
            _status.Text = L10n.T("ListeningForFullHotkey");
        };
        hotkeysPanel.Children.Add(new StackPanel { Orientation = Orientation.Horizontal, Spacing = 8, Children = { _fullCaptureHotkeyLabel, _fullCaptureHotkeyButton } });

        _cropCaptureHotkeyLabel.Text = _settings.HotkeyCropCapture.DisplayText;
        _cropCaptureHotkeyButton.Content = L10n.T("SetCropHotkey");
        _cropCaptureHotkeyButton.Click += (_, _) =>
        {
            _hotkeyToSet = 1;
            _isListeningForHotkey = true;
            _fullCaptureHotkeyButton.IsEnabled = false;
            _cropCaptureHotkeyButton.IsEnabled = false;
            _stopRecordingHotkeyButton.IsEnabled = false;
            _status.Text = L10n.T("ListeningForCropHotkey");
        };
        hotkeysPanel.Children.Add(new StackPanel { Orientation = Orientation.Horizontal, Spacing = 8, Children = { _cropCaptureHotkeyLabel, _cropCaptureHotkeyButton } });

        _stopRecordingHotkeyLabel.Text = _settings.HotkeyStopRecording.DisplayText;
        _stopRecordingHotkeyButton.Content = L10n.T("SetStopHotkey");
        _stopRecordingHotkeyButton.Click += (_, _) =>
        {
            _hotkeyToSet = 2;
            _isListeningForHotkey = true;
            _fullCaptureHotkeyButton.IsEnabled = false;
            _cropCaptureHotkeyButton.IsEnabled = false;
            _stopRecordingHotkeyButton.IsEnabled = false;
            _status.Text = L10n.T("ListeningForStopHotkey");
        };
        hotkeysPanel.Children.Add(new StackPanel { Orientation = Orientation.Horizontal, Spacing = 8, Children = { _stopRecordingHotkeyLabel, _stopRecordingHotkeyButton } });

        panel.Children.Add(hotkeysPanel);

        panel.Children.Add(new TextBlock
        {
            Text = $"{L10n.T("LinuxHotkeyHint")} {L10n.T("LinuxCaptureNote")}",
            TextWrapping = Avalonia.Media.TextWrapping.Wrap,
            Margin = new Thickness(0, 12, 0, 0),
            MaxWidth = 720
        });

        var actions = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            Spacing = 8,
            Margin = new Thickness(0, 18, 0, 0)
        };
        _stopButton.Content = L10n.T("LinuxStop");
        var captureNow = new Button { Content = L10n.T("LinuxCaptureNow") };
        captureNow.Click += async (_, _) => await CaptureStepAsync(CaptureSource.HotkeyFull);
        actions.Children.Add(_stopButton);
        actions.Children.Add(captureNow);
        panel.Children.Add(actions);
        return new ScrollViewer { Content = panel };
    }

    private Control BuildStepsTab()
    {
        var grid = new Grid
        {
            ColumnDefinitions = new ColumnDefinitions("260,*"),
            RowDefinitions = new RowDefinitions("*,Auto")
        };
        _stepList.ItemsSource = _steps;
        _stepList.ItemTemplate = new FuncDataTemplate<RecordingStep>(
            (step, _) => new TextBlock
            {
                Text = step?.DisplayName ?? string.Empty,
                TextWrapping = Avalonia.Media.TextWrapping.Wrap,
                Margin = new Thickness(6)
            });
        _stepList.Margin = new Thickness(0, 0, 12, 0);
        grid.Children.Add(_stepList);

        var details = new StackPanel { Spacing = 8 };
        _stepDetails.Text = L10n.T("LinuxSelectStep");
        _stepDetails.TextWrapping = Avalonia.Media.TextWrapping.Wrap;
        _preview.MaxHeight = 390;
        _preview.MaxWidth = 680;
        _preview.Stretch = Avalonia.Media.Stretch.Uniform;
        _description.PlaceholderText = L10n.T("LinuxDescription");
        var saveDescription = new Button { Content = L10n.T("LinuxSaveDescription"), HorizontalAlignment = HorizontalAlignment.Left };
        saveDescription.Click += (_, _) => SaveDescription();
        details.Children.Add(_stepDetails);
        details.Children.Add(_preview);
        details.Children.Add(_description);
        details.Children.Add(saveDescription);
        var detailsScroll = new ScrollViewer { Content = details };
        grid.Children.Add(detailsScroll);
        Grid.SetColumn(detailsScroll, 1);

        return grid;
    }

    private Control BuildExportTab()
    {
        var panel = NewFormPanel();
        panel.Children.Add(new TextBlock
        {
            Text = L10n.T("LinuxExportFormats"),
            FontSize = 15,
            FontWeight = Avalonia.Media.FontWeight.SemiBold
        });
        var export = new Button { Content = L10n.T("LinuxExportNow"), HorizontalAlignment = HorizontalAlignment.Left };
        export.Click += async (_, _) => await ExportAsync();
        var openFolder = new Button { Content = L10n.T("LinuxOpenFolder"), HorizontalAlignment = HorizontalAlignment.Left };
        openFolder.Click += async (_, _) => await OpenOutputFolderAsync();
        panel.Children.Add(export);
        panel.Children.Add(openFolder);
        return new ScrollViewer { Content = panel };
    }

    private static StackPanel NewFormPanel() => new()
    {
        Margin = new Thickness(22),
        Spacing = 10,
        MaxWidth = 760,
        HorizontalAlignment = HorizontalAlignment.Left
    };

    private static Control Field(string title, Control control)
    {
        var panel = new StackPanel { Spacing = 4 };
        panel.Children.Add(new TextBlock { Text = title, FontWeight = Avalonia.Media.FontWeight.SemiBold });
        panel.Children.Add(control);
        return panel;
    }

    private void LoadSettings()
    {
        _sessionName.Text = _session?.Name ?? new RecordingSession().Name;
        _outputFolder.Text = _settings.OutputFolder;
        _language.SelectedIndex = string.Equals(_settings.UiLanguage, "en", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
        _captureClicks.IsChecked = _settings.CaptureOnMouseClick;
        _recordKeys.IsChecked = _settings.RecordKeystrokes;
        _captureHotkeys.IsChecked = _settings.CaptureOnHotkey;
        _exportPdf.Content = "PDF";
        _exportMht.Content = "MHT";
        _exportWord.Content = "Word (.docx)";
        _exportPdf.IsChecked = _settings.ExportFormats.HasFlag(ExportFormatFlags.PDF);
        _exportMht.IsChecked = _settings.ExportFormats.HasFlag(ExportFormatFlags.MHT);
        _exportWord.IsChecked = _settings.ExportFormats.HasFlag(ExportFormatFlags.Word);
    }

    private void WireEvents()
    {
        _language.SelectionChanged += Language_SelectionChanged;
        _sessionName.TextChanged += (_, _) => SaveSettings();
        _outputFolder.TextChanged += (_, _) => SaveSettings();
        _captureClicks.IsCheckedChanged += (_, _) => SaveSettings();
        _recordKeys.IsCheckedChanged += (_, _) => SaveSettings();
        _captureHotkeys.IsCheckedChanged += (_, _) => SaveSettings();
        _exportPdf.IsCheckedChanged += (_, _) => SaveSettings();
        _exportMht.IsCheckedChanged += (_, _) => SaveSettings();
        _exportWord.IsCheckedChanged += (_, _) => SaveSettings();
        _startButton.Click += async (_, _) => await StartRecordingAsync();
        _stopButton.Click += (_, _) => StopRecording();
        _stepList.SelectionChanged += StepList_SelectionChanged;
    }

    private async Task BrowseFolderAsync()
    {
        var folders = await StorageProvider.OpenFolderPickerAsync(new FolderPickerOpenOptions
        {
            AllowMultiple = false,
            Title = L10n.T("LinuxOutputFolder")
        });

        if (folders.Count > 0)
            _outputFolder.Text = folders[0].Path.LocalPath;
    }

    private async Task StartRecordingAsync()
    {
        SaveSettings();
        if (_session is { StepCount: > 0 } && !_sessionExported)
        {
            _status.Text = L10n.T("LinuxExportBeforeNewSession");
            return;
        }

        if (string.IsNullOrWhiteSpace(_settings.OutputFolder))
        {
            _status.Text = L10n.T("LinuxOutputFolder");
            return;
        }

        try
        {
            var sessionName = string.IsNullOrWhiteSpace(_sessionName.Text)
                ? $"Recording {DateTime.Now:yyyy-MM-dd HH-mm}"
                : _sessionName.Text.Trim();
            var sessionPath = CreateUniqueSessionFolder(_settings.OutputFolder, sessionName);
            Directory.CreateDirectory(Path.Combine(sessionPath, "images"));

            _session = new RecordingSession
            {
                Name = sessionName,
                SessionFolder = sessionPath,
                ImagesFolder = Path.Combine(sessionPath, "images")
            };
            _recording = true;
            _sessionExported = false;
            _steps.Clear();
            lock (_keyLock)
                _keyBuffer.Clear();
            _inputHook = new LinuxInputHookService();
            _inputHook.LeftClick += InputHook_LeftClick;
            _inputHook.KeyTyped += InputHook_KeyTyped;
            _inputHook.KeyStateChanged += InputHook_KeyStateChanged;
            var supportedFeatures = UioHookProvider.Instance.GetOptionalFeatureSupport();
            var canRecordTypedKeys = supportedFeatures.HasFlag(UioHookFeature.KeyTypedEvents);
            _hasAbsoluteMouseCoordinates = supportedFeatures.HasFlag(UioHookFeature.AbsoluteMouseButtonCoordinates);
            UioHookProvider.Instance.KeyTypedEnabled = _settings.RecordKeystrokes && canRecordTypedKeys;
            _inputHook.Start();

            if (_inputHook.RunTask is { } hookTask)
                _ = ObserveHookAsync(hookTask);

            SetRecordingUi(true);
            _status.Text = _settings.RecordKeystrokes && !canRecordTypedKeys
                ? $"{L10n.T("LinuxRecording")} {L10n.T("LinuxTypedKeysUnavailable")}"
                : L10n.T("LinuxRecording");
        }
        catch (UnauthorizedAccessException ex)
        {
            StopRecording();
            _status.Text = ex.Message;
        }
        catch (IOException ex)
        {
            StopRecording();
            _status.Text = ex.Message;
        }
        catch (InvalidOperationException ex)
        {
            StopRecording();
            _status.Text = $"{L10n.T("LinuxInputFailure")} {ex.Message}";
        }
        catch (DllNotFoundException ex)
        {
            StopRecording();
            _status.Text = $"{L10n.T("LinuxInputFailure")} {ex.Message}";
        }
        catch (HookException ex)
        {
            StopRecording();
            _status.Text = $"{L10n.T("LinuxInputFailure")} {ex.Message}";
        }
    }

    private async Task ObserveHookAsync(Task hookTask)
    {
        try
        {
            await hookTask;
        }
        catch (InvalidOperationException ex)
        {
            Dispatcher.UIThread.Post(() =>
            {
                StopRecording();
                _status.Text = $"{L10n.T("LinuxInputFailure")} {ex.Message}";
            });
        }
        catch (HookException ex)
        {
            Dispatcher.UIThread.Post(() =>
            {
                StopRecording();
                _status.Text = $"{L10n.T("LinuxInputFailure")} {ex.Message}";
            });
        }
        catch (DllNotFoundException ex)
        {
            Dispatcher.UIThread.Post(() =>
            {
                StopRecording();
                _status.Text = $"{L10n.T("LinuxInputFailure")} {ex.Message}";
            });
        }
    }

    private void InputHook_LeftClick(int screenX, int screenY)
    {
        if (!_settings.CaptureOnMouseClick || _windowIsActive)
            return;

        Dispatcher.UIThread.Post(() => _ = CaptureStepAsync(CaptureSource.MouseClick, screenX, screenY));
    }

    private void InputHook_KeyTyped(string text)
    {
        if (!_settings.RecordKeystrokes || _windowIsActive)
            return;

        lock (_keyLock)
            _keyBuffer.Append(text);
    }

    private void InputHook_KeyStateChanged(string key, bool pressed)
    {
        if (key.Contains("CONTROL", StringComparison.OrdinalIgnoreCase))
            _controlDown = pressed;
        else if (key.Contains("SHIFT", StringComparison.OrdinalIgnoreCase))
            _shiftDown = pressed;
        else if (key.Contains("ALT", StringComparison.OrdinalIgnoreCase))
            _altDown = pressed;
        else if (key.Contains("WIN", StringComparison.OrdinalIgnoreCase))
            _winDown = pressed;

        if (!pressed || !_settings.CaptureOnHotkey)
            return;

        uint currentModifiers = 0;
        if (_altDown) currentModifiers |= 0x0001;
        if (_controlDown) currentModifiers |= 0x0002;
        if (_shiftDown) currentModifiers |= 0x0004;
        if (_winDown) currentModifiers |= 0x0008;

        if (_isListeningForHotkey)
        {
            var hotkeys = new HotkeyDefinition[] { _settings.HotkeyFullCapture, _settings.HotkeyCropCapture, _settings.HotkeyStopRecording };
            for (int i = 0; i < 3; i++)
            {
                if (hotkeys[i].Modifiers == currentModifiers && 
                    hotkeys[i].DisplayText.Split('+').Last().Trim().Equals(key, StringComparison.OrdinalIgnoreCase))
                {
                    if (_hotkeyToSet == i)
                    {
                        _isListeningForHotkey = false;
                        Dispatcher.UIThread.Post(() =>
                        {
                            _fullCaptureHotkeyLabel.Text = _settings.HotkeyFullCapture.DisplayText;
                            _cropCaptureHotkeyLabel.Text = _settings.HotkeyCropCapture.DisplayText;
                            _stopRecordingHotkeyLabel.Text = _settings.HotkeyStopRecording.DisplayText;
                            _fullCaptureHotkeyButton.IsEnabled = true;
                            _cropCaptureHotkeyButton.IsEnabled = true;
                            _stopRecordingHotkeyButton.IsEnabled = true;
                            _status.Text = L10n.T("HotkeySetSuccessfully");
                        });
                        return;
                    }
                }
            }
        }
        else
        {
            var fullCaptureKey = _settings.HotkeyFullCapture.DisplayText.Split('+').Last().Trim();
            var cropCaptureKey = _settings.HotkeyCropCapture.DisplayText.Split('+').Last().Trim();
            var stopRecordingKey = _settings.HotkeyStopRecording.DisplayText.Split('+').Last().Trim();
    
            if (_settings.HotkeyFullCapture.Modifiers == currentModifiers && 
                key.Equals(fullCaptureKey, StringComparison.OrdinalIgnoreCase))
            {
                Dispatcher.UIThread.Post(() => _ = CaptureStepAsync(CaptureSource.HotkeyFull));
            }
            else if (_settings.HotkeyCropCapture.Modifiers == currentModifiers && 
                key.Equals(cropCaptureKey, StringComparison.OrdinalIgnoreCase))
            {
                Dispatcher.UIThread.Post(() => _ = CaptureStepAsync(CaptureSource.HotkeyCrop));
            }
            else if (_settings.HotkeyStopRecording.Modifiers == currentModifiers && 
                key.Equals(stopRecordingKey, StringComparison.OrdinalIgnoreCase))
            {
                Dispatcher.UIThread.Post(StopRecording);
            }
        }
    }

    private async Task CaptureStepAsync(CaptureSource source, int clickX = 0, int clickY = 0)
    {
        var session = _session;
        if (session is null || !_recording)
            return;

        await _captureLock.WaitAsync();
        try
        {
            if (!ReferenceEquals(session, _session))
                return;

            var stepNumber = session.StepCount + 1;
            var imagePath = Path.Combine(session.ImagesFolder, $"step{stepNumber:000}.png");
            string? keys = null;
            lock (_keyLock)
            {
                if (_keyBuffer.Length > 0)
                {
                    keys = _keyBuffer.ToString();
                    _keyBuffer.Clear();
                }
            }

            await LinuxScreenCapture.CaptureAsync(imagePath);
            var (imageClickX, imageClickY) = await Task.Run(() => AddScreenshotAnnotations(
                imagePath,
                stepNumber,
                clickX,
                clickY,
                source == CaptureSource.MouseClick && _hasAbsoluteMouseCoordinates));

            var step = new RecordingStep
            {
                ImagePath = imagePath,
                Source = source,
                KeysPressed = keys,
                ClickXInImage = imageClickX,
                ClickYInImage = imageClickY,
                ScreenClickX = clickX,
                ScreenClickY = clickY
            };
            session.AddStep(step);
            _steps.Add(step);
            _status.Text = $"{step.DisplayName} · {L10n.T("LinuxRecording")}";
        }
        catch (InvalidOperationException ex)
        {
            _status.Text = $"{L10n.T("LinuxCaptureFailure")} {ex.Message}";
        }
        catch (IOException ex)
        {
            _status.Text = $"{L10n.T("LinuxCaptureFailure")} {ex.Message}";
        }
        catch (ArgumentException ex)
        {
            _status.Text = $"{L10n.T("LinuxCaptureFailure")} {ex.Message}";
        }
        catch (DllNotFoundException ex)
        {
            _status.Text = $"{L10n.T("LinuxCaptureFailure")} {ex.Message}";
        }
        finally
        {
            _captureLock.Release();
        }
    }

    private void StopRecording()
    {
        if (_session is null || !_recording)
            return;

        _inputHook?.Stop();
        _inputHook?.Dispose();
        _inputHook = null;
        UioHookProvider.Instance.KeyTypedEnabled = false;
        _session.Finish();
        _recording = false;
        SetRecordingUi(false);
        _status.Text = L10n.T("LinuxStopped");
    }

    private (int X, int Y) AddScreenshotAnnotations(
        string imagePath, int stepNumber, int clickX, int clickY, bool hasClickPosition)
    {
        var highlight = _settings.HighlightCursor && hasClickPosition;
        if (!_settings.ShowStepNumberBadge && !highlight)
            return (-1, -1);

        using var bitmap = SKBitmap.Decode(imagePath)
            ?? throw new InvalidDataException(L10n.T("LinuxImageDecodeFailure"));
        using var canvas = new SKCanvas(bitmap);
        var clickInImageX = hasClickPosition && clickX >= 0 && clickX < bitmap.Width ? clickX : -1;
        var clickInImageY = hasClickPosition && clickY >= 0 && clickY < bitmap.Height ? clickY : -1;

        if (highlight && clickInImageX >= 0 && clickInImageY >= 0)
        {
            var color = SKColor.Parse(_settings.CursorHighlightColor);
            var radius = Math.Clamp(_settings.CursorHighlightRadius, 1, 200);
            using var fill = new SKPaint { Color = color.WithAlpha(50), IsAntialias = true };
            using var outline = new SKPaint { Color = color, IsAntialias = true, Style = SKPaintStyle.Stroke, StrokeWidth = 3 };
            using var dot = new SKPaint { Color = color, IsAntialias = true };
            using var dotOutline = new SKPaint { Color = SKColors.White, IsAntialias = true, Style = SKPaintStyle.Stroke, StrokeWidth = 1.5f };
            canvas.DrawCircle(clickInImageX, clickInImageY, radius, fill);
            canvas.DrawCircle(clickInImageX, clickInImageY, radius, outline);
            canvas.DrawCircle(clickInImageX, clickInImageY, 5, dot);
            canvas.DrawCircle(clickInImageX, clickInImageY, 5, dotOutline);
        }

        if (_settings.ShowStepNumberBadge)
        {
            const float size = 38;
            const float margin = 10;
            using var shadow = new SKPaint { Color = new SKColor(0, 0, 0, 80), IsAntialias = true };
            using var background = new SKPaint { Color = new SKColor(0, 102, 204, 230), IsAntialias = true };
            using var border = new SKPaint { Color = SKColors.White, IsAntialias = true, Style = SKPaintStyle.Stroke, StrokeWidth = 1.5f };
            using var typeface = SKTypeface.FromFamilyName("sans-serif", SKFontStyle.Bold);
            using var font = new SKFont(typeface, stepNumber > 99 ? 11 : 15);
            using var textPaint = new SKPaint { Color = SKColors.White, IsAntialias = true };
            var centerX = margin + size / 2;
            var centerY = margin + size / 2;
            canvas.DrawCircle(centerX + 2, centerY + 2, size / 2, shadow);
            canvas.DrawCircle(centerX, centerY, size / 2, background);
            canvas.DrawCircle(centerX, centerY, size / 2, border);
            var text = stepNumber.ToString();
            canvas.DrawText(text, centerX, centerY + font.Size * 0.35f, SKTextAlign.Center, font, textPaint);
        }

        canvas.Flush();
        using var image = SKImage.FromBitmap(bitmap);
        using var encoded = image.Encode(SKEncodedImageFormat.Png, 100);
        File.WriteAllBytes(imagePath, encoded.ToArray());
        return (clickInImageX, clickInImageY);
    }

    private async Task ExportAsync()
    {
        SaveSettings();
        var session = _session;
        if (session is null || session.StepCount == 0)
        {
            _status.Text = L10n.T("LinuxNoStepsToExport");
            return;
        }

        if (_settings.ExportFormats == ExportFormatFlags.None)
        {
            _status.Text = L10n.T("NoExportFormatMessage");
            return;
        }

        StopRecording();
        await _captureLock.WaitAsync();
        _captureLock.Release();
        if (session.EndTime is null)
            session.Finish();
        var progress = new Progress<(int current, int total, string label)>(
            value => _status.Text = value.label);
        try
        {
            var files = await _exporter.ExportAsync(session, _settings, progress);
            _status.Text = files.Count > 0
                ? string.Format(L10n.T("LinuxExportSuccessFormat"), files.Count)
                : L10n.T("LinuxExportFailure");
            _sessionExported = files.Count > 0;
        }
        catch (UnauthorizedAccessException ex)
        {
            _status.Text = $"{L10n.T("LinuxExportFailure")} {ex.Message}";
        }
        catch (IOException ex)
        {
            _status.Text = $"{L10n.T("LinuxExportFailure")} {ex.Message}";
        }
        catch (InvalidOperationException ex)
        {
            _status.Text = $"{L10n.T("LinuxExportFailure")} {ex.Message}";
        }
    }

    private async Task OpenOutputFolderAsync()
    {
        try
        {
            Directory.CreateDirectory(_settings.OutputFolder);
            var startInfo = new ProcessStartInfo("xdg-open") { UseShellExecute = false };
            startInfo.ArgumentList.Add(_settings.OutputFolder);
            using var process = Process.Start(startInfo);
            if (process is null)
                throw new InvalidOperationException(L10n.T("LinuxOpenFolderFailure"));
            await process.WaitForExitAsync();
            if (process.ExitCode != 0)
                _status.Text = L10n.T("LinuxOpenFolderFailure");
        }
        catch (Win32Exception ex)
        {
            _status.Text = $"{L10n.T("LinuxOpenFolderFailure")} {ex.Message}";
        }
        catch (InvalidOperationException ex)
        {
            _status.Text = $"{L10n.T("LinuxOpenFolderFailure")} {ex.Message}";
        }
        catch (IOException ex)
        {
            _status.Text = $"{L10n.T("LinuxOpenFolderFailure")} {ex.Message}";
        }
    }

    private void StepList_SelectionChanged(object? sender, SelectionChangedEventArgs e)
    {
        if (_stepList.SelectedItem is not RecordingStep step)
        {
            _stepDetails.Text = L10n.T("LinuxSelectStep");
            _preview.Source = null;
            _previewBitmap?.Dispose();
            _previewBitmap = null;
            _description.Text = string.Empty;
            return;
        }

        _stepDetails.Text = $"{step.DisplayName} · {step.TimeDisplay}";
        _description.Text = step.Description ?? string.Empty;
        _previewBitmap?.Dispose();
        _previewBitmap = step.ImagePath is { } path && File.Exists(path) ? new Bitmap(path) : null;
        _preview.Source = _previewBitmap;
    }

    private void SaveDescription()
    {
        if (_stepList.SelectedItem is not RecordingStep step)
            return;

        step.Description = string.IsNullOrWhiteSpace(_description.Text) ? null : _description.Text.Trim();
        _stepList.ItemsSource = null;
        _stepList.ItemsSource = _steps;
        _stepDetails.Text = $"{step.DisplayName} · {step.TimeDisplay}";
        SaveSettings();
    }

    private void Language_SelectionChanged(object? sender, SelectionChangedEventArgs e)
    {
        if (_initializing || _language.SelectedIndex < 0)
            return;

        var language = _language.SelectedIndex == 1 ? "en" : "cs";
        if (string.Equals(language, _settings.UiLanguage, StringComparison.OrdinalIgnoreCase))
            return;

        _settings.UiLanguage = language;
        SaveSettings();
        L10n.ApplyLanguage(language);

        if (Application.Current?.ApplicationLifetime is IClassicDesktopStyleApplicationLifetime desktop)
        {
            var replacement = new MainWindow(_settings, _session, _sessionExported);
            desktop.MainWindow = replacement;
            replacement.Show();
            Close();
        }
    }

    private void SaveSettings()
    {
        if (_initializing)
            return;

        if (!string.IsNullOrWhiteSpace(_outputFolder.Text))
            _settings.OutputFolder = _outputFolder.Text.Trim();
        _settings.CaptureOnMouseClick = _captureClicks.IsChecked == true;
        _settings.RecordKeystrokes = _recordKeys.IsChecked == true;
        _settings.CaptureOnHotkey = _captureHotkeys.IsChecked == true;

        var formats = ExportFormatFlags.None;
        if (_exportPdf.IsChecked == true) formats |= ExportFormatFlags.PDF;
        if (_exportMht.IsChecked == true) formats |= ExportFormatFlags.MHT;
        if (_exportWord.IsChecked == true) formats |= ExportFormatFlags.Word;
        _settings.ExportFormats = formats;
        SettingsManager.Save(_settings);
    }

    private void SetRecordingUi(bool recording)
    {
        _startButton.IsEnabled = !recording;
        _stopButton.IsEnabled = recording;
        _language.IsEnabled = !recording;
    }

    private static string CreateUniqueSessionFolder(string outputFolder, string sessionName)
    {
        var invalidChars = Path.GetInvalidFileNameChars();
        var safeName = string.Concat(sessionName.Select(character =>
            invalidChars.Contains(character) ? '_' : character)).Trim();
        if (string.IsNullOrWhiteSpace(safeName))
            safeName = "Recording";

        var basePath = Path.Combine(outputFolder, safeName);
        if (!Directory.Exists(basePath))
            return basePath;

        for (var suffix = 2; ; suffix++)
        {
            var candidate = $"{basePath} ({suffix})";
            if (!Directory.Exists(candidate))
                return candidate;
        }
    }
}
