using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Threading;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Platform.Storage;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Surfer.Services;

namespace Surfer.ViewModels;

/// <summary>
/// Category item for the Cart import dropdown (Jingle or Voice groups).
/// Core: cboJingleSetAsGroup, getJingleGroupsToCBO / getVoiceGroupsToCBO.
/// </summary>
public sealed class CartImportCategoryItem
{
    public long Id { get; }
    public string Name { get; }

    public CartImportCategoryItem(long id, string name)
    {
        Id = id;
        Name = name ?? string.Empty;
    }
}

/// <summary>
/// ViewModel for the Cart panel (Jingle Palette) in the main bottom panel.
/// Displays audio items with bank selection, timer, and playback controls.
/// Core: 42JinglePalette, cboJingleSetAsGroup for import category.
/// </summary>
public partial class CartPanelViewModel : ViewModelBase, IDisposable
{
    private const int BanksCount = 10;
    private const int SlotsPerBank = 10;
    private const string CartPersistenceFileName = "cartpanel.json";
    private const string CartIniSection = "Cart";
    private const string IniKeyImportTo = "ImportTo";
    private const string IniKeyJingleCat = "JingleCat";
    private const string IniKeyVoiceCat = "VoiceCat";
    private const string IniKeyAutoLoad = "AutoLoad";
    private const int AutoLoadIntervalMs = 10000; // Core: tmrAutoLoad 10 sec

    [ObservableProperty]
    private string _currentTimer = "00:00";

    [ObservableProperty]
    private int _selectedBank = 1;

    /// <summary>True = Import as Jingle (S), False = Import as Voice (V). Core: btnJingleSetAs, defSurferJinglesImportInto.</summary>
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(IsImportJingleMode))]
    [NotifyPropertyChangedFor(nameof(IsImportVoiceMode))]
    private bool _importToJingle = true;

    public bool IsImportJingleMode => ImportToJingle;
    public bool IsImportVoiceMode => !ImportToJingle;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(CanPressPlayPause))]
    private bool _isPaused;

    /// <summary>True when playback is actively playing (not paused). Used to show Pause vs Play button.</summary>
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(PlayPauseButtonContent))]
    [NotifyPropertyChangedFor(nameof(PlayPauseButtonToolTip))]
    [NotifyPropertyChangedFor(nameof(CanPressPlayPause))]
    private bool _isPlaying;

    public string PlayPauseButtonContent => IsPlaying ? "‖" : "▶";
    public string PlayPauseButtonToolTip => IsPlaying ? "Pause" : (HasPlayableSlots ? "Play first song in bank" : "No songs in bank");

    /// <summary>True when Play/Pause button should be enabled (playing, paused, or has playable slots).</summary>
    public bool CanPressPlayPause => IsPlaying || IsPaused || HasPlayableSlots;

    /// <summary>True when current bank has at least one slot with a playable file.</summary>
    public bool HasPlayableSlots
    {
        get
        {
            foreach (var item in CartItems)
            {
                if (item.IsEmpty || string.IsNullOrWhiteSpace(item.FilePath)) continue;
                if (File.Exists(item.FilePath!)) return true;
            }
            return false;
        }
    }


    [ObservableProperty]
    private string _layoutMode = "2x10";

    [ObservableProperty]
    private bool _autoLoad;

    partial void OnAutoLoadChanged(bool value)
    {
        ConfigService.WriteIni(ConfigService.SurferIniPath, CartIniSection, IniKeyAutoLoad, value ? "1" : "0");
        if (value)
            StartAutoLoadTimer();
        else
            StopAutoLoadTimer();
    }

    public ObservableCollection<CartItemViewModel> CartItems { get; } = new();
    public ObservableCollection<CartImportCategoryItem> ImportCategories { get; } = new();

    [ObservableProperty]
    private CartImportCategoryItem? _selectedImportCategory;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(ImportCategoriesDropdownEnabled))]
    private bool _isImportCategoriesLoading;

    public bool ImportCategoriesDropdownEnabled => !IsImportCategoriesLoading;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(ShowImportCategoriesError))]
    private string? _importCategoriesError;

    public bool ShowImportCategoriesError => !string.IsNullOrEmpty(ImportCategoriesError);

    private DispatcherTimer? _playbackTimer;
    private DispatcherTimer? _autoLoadTimer;
    private DateTime _lastCartFileWriteTimeUtc;
    private readonly Dictionary<int, List<CartSlotData>> _bankData = new();
    private string CartPersistencePath => Path.Combine(ConfigService.LocalSettingsPath, CartPersistenceFileName);

    public CartPanelViewModel()
    {
        for (int i = 1; i <= SlotsPerBank; i++)
        {
            CartItems.Add(new CartItemViewModel
            {
                ShortcutLabel = $"(F{i})",
                Name = string.Empty,
                Duration = "00:00",
                IsEmpty = true
            });
        }

        LoadCartIni();
        LoadAllBanks();
        ApplyBankToCartItems(SelectedBank);

        AudioPlaybackService.PlaybackEnded += OnPlaybackEnded;

        _ = LoadImportCategoriesAsync();
    }

    private void LoadCartIni()
    {
        try
        {
            var importTo = ConfigService.ReadIni(ConfigService.SurferIniPath, CartIniSection, IniKeyImportTo, "S");
            ImportToJingle = string.Equals(importTo, "S", StringComparison.OrdinalIgnoreCase);
            var autoLoadStr = ConfigService.ReadIni(ConfigService.SurferIniPath, CartIniSection, IniKeyAutoLoad, "0");
            AutoLoad = autoLoadStr == "1";
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"CartPanel LoadCartIni: {ex.Message}");
        }
    }

    private void SaveCartIni()
    {
        try
        {
            ConfigService.WriteIni(ConfigService.SurferIniPath, CartIniSection, IniKeyImportTo, ImportToJingle ? "S" : "V");
            ConfigService.WriteIni(ConfigService.SurferIniPath, CartIniSection, IniKeyJingleCat, GetSelectedJingleCatId().ToString());
            ConfigService.WriteIni(ConfigService.SurferIniPath, CartIniSection, IniKeyVoiceCat, GetSelectedVoiceCatId().ToString());
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"CartPanel SaveCartIni: {ex.Message}");
        }
    }

    private long GetSelectedJingleCatId()
    {
        return SelectedImportCategory?.Id ?? 0;
    }

    private long GetSelectedVoiceCatId()
    {
        return SelectedImportCategory?.Id ?? D42DataService.VoiceCategoryAllVoices;
    }

    partial void OnImportToJingleChanged(bool value)
    {
        ConfigService.WriteIni(ConfigService.SurferIniPath, CartIniSection, IniKeyImportTo, value ? "S" : "V");
        _ = LoadImportCategoriesAsync();
    }

    partial void OnSelectedImportCategoryChanged(CartImportCategoryItem? value)
    {
        SaveCartIni();
    }

    [RelayCommand]
    private async Task LoadImportCategoriesAsync()
    {
        IsImportCategoriesLoading = true;
        ImportCategoriesError = null;
        ImportCategories.Clear();
        SelectedImportCategory = null;

        try
        {
            if (ImportToJingle)
            {
                var (categories, err) = await SoundBrowserDataGet.GetJingleCategoriesAsync();
                if (err != null)
                {
                    ImportCategoriesError = err;
                    return;
                }
                foreach (var c in categories)
                {
                    if (c.Id.HasValue)
                        ImportCategories.Add(new CartImportCategoryItem(c.Id.Value, c.Name));
                }
                if (ImportCategories.Count == 0)
                {
                    ImportCategories.Add(new CartImportCategoryItem(0, "Total"));
                }
                var jingleCatId = long.TryParse(ConfigService.ReadIni(ConfigService.SurferIniPath, CartIniSection, IniKeyJingleCat, "0"), out var jid) ? jid : 0L;
                SelectImportCategoryById(jingleCatId);
            }
            else
            {
                var (categories, err) = await SoundBrowserDataGet.GetVoiceCategoriesAsync();
                if (err != null)
                {
                    ImportCategoriesError = err;
                    return;
                }
                foreach (var c in categories)
                    ImportCategories.Add(new CartImportCategoryItem(c.Id, c.Name));
                var voiceCatStr = ConfigService.ReadIni(ConfigService.SurferIniPath, CartIniSection, IniKeyVoiceCat, "-1");
                var voiceCatId = long.TryParse(voiceCatStr, out var vid) ? vid : D42DataService.VoiceCategoryAllVoices;
                SelectImportCategoryById(voiceCatId);
            }
        }
        catch (Exception ex)
        {
            ImportCategoriesError = ex.Message;
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"CartPanel LoadImportCategories: {ex.Message}");
        }
        finally
        {
            IsImportCategoriesLoading = false;
        }
    }

    private void SelectImportCategoryById(long id)
    {
        var match = ImportCategories.FirstOrDefault(c => c.Id == id);
        SelectedImportCategory = match ?? ImportCategories.FirstOrDefault();
    }

    [RelayCommand]
    private void SetImportJingle()
    {
        ImportToJingle = true;
    }

    [RelayCommand]
    private void SetImportVoice()
    {
        ImportToJingle = false;
    }

    partial void OnSelectedBankChanged(int value)
    {
        SaveCurrentBank();
        ApplyBankToCartItems(value);
    }

    private void SaveCurrentBank()
    {
        var data = CartItemsToSlotData();
        _bankData[SelectedBank] = data;
        PersistToFile();
    }

    private void LoadAllBanks()
    {
        _bankData.Clear();
        for (int b = 1; b <= BanksCount; b++)
            _bankData[b] = new List<CartSlotData>();

        try
        {
            if (!File.Exists(CartPersistencePath)) return;
            _lastCartFileWriteTimeUtc = File.GetLastWriteTimeUtc(CartPersistencePath);
            var json = File.ReadAllText(CartPersistencePath);
            var loaded = JsonSerializer.Deserialize<CartPersistenceRoot>(json);
            if (loaded?.Banks == null) return;

            foreach (var (key, slots) in loaded.Banks)
            {
                if (int.TryParse(key, out var bankNum) && bankNum >= 1 && bankNum <= BanksCount && slots != null)
                    _bankData[bankNum] = slots;
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"CartPanel Load: {ex.Message}");
        }
    }

    private void PersistToFile()
    {
        try
        {
            var root = new CartPersistenceRoot
            {
                Banks = _bankData.ToDictionary(k => k.Key.ToString(), v => v.Value)
            };
            var json = JsonSerializer.Serialize(root, new JsonSerializerOptions { WriteIndented = true });
            ConfigService.EnsureDirectory(Path.GetDirectoryName(CartPersistencePath)!);
            File.WriteAllText(CartPersistencePath, json);
            _lastCartFileWriteTimeUtc = File.GetLastWriteTimeUtc(CartPersistencePath);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"CartPanel Save: {ex.Message}");
        }
    }

    private List<CartSlotData> CartItemsToSlotData()
    {
        return CartItems.Select(c => new CartSlotData
        {
            FilePath = c.FilePath,
            Name = c.Name ?? string.Empty,
            Duration = c.Duration ?? "00:00"
        }).ToList();
    }

    private void ApplyBankToCartItems(int bank)
    {
        if (!_bankData.TryGetValue(bank, out var slots))
        {
            slots = new List<CartSlotData>();
            _bankData[bank] = slots;
        }

        for (int i = 0; i < SlotsPerBank && i < CartItems.Count; i++)
        {
            var item = CartItems[i];
            var slot = i < slots.Count ? slots[i] : null;
            if (slot != null && !string.IsNullOrWhiteSpace(slot.FilePath) && File.Exists(slot.FilePath))
            {
                item.FilePath = slot.FilePath;
                item.Name = slot.Name;
                item.Duration = slot.Duration;
                item.IsEmpty = false;
            }
            else
            {
                item.FilePath = null;
                item.Name = string.Empty;
                item.Duration = "00:00";
                item.IsEmpty = true;
            }
        }
        OnPropertyChanged(nameof(HasPlayableSlots));
        OnPropertyChanged(nameof(CanPressPlayPause));
    }

    [RelayCommand]
    private void PlaySlot(CartItemViewModel? item)
    {
        if (item == null || item.IsEmpty || string.IsNullOrWhiteSpace(item.FilePath) || !File.Exists(item.FilePath))
            return;
        if (IsPaused)
        {
            if (AudioPlaybackService.IsPaused && AudioPlaybackService.GetPositionSeconds() > 0)
            {
                AudioPlaybackService.Resume();
                StartPlaybackTimer();
                return;
            }
            IsPaused = false;
        }
        var (ok, _) = AudioPlaybackService.Play(item.FilePath, fromStart: true);
        if (ok)
        {
            IsPlaying = true;
            StartPlaybackTimer();
        }
    }

    /// <summary>Play slot by index (0–9). Used for F1–F10 keyboard shortcuts.</summary>
    public void PlaySlotByIndex(int index)
    {
        if (index < 0 || index >= CartItems.Count) return;
        PlaySlot(CartItems[index]);
    }

    private void StartPlaybackTimer()
    {
        _playbackTimer?.Stop();
        _playbackTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(100) };
        _playbackTimer.Tick += OnPlaybackTimerTick;
        _playbackTimer.Start();
    }

    private void StopPlaybackTimer()
    {
        _playbackTimer?.Stop();
        _playbackTimer = null;
        IsPlaying = false;
        CurrentTimer = "00:00";
    }

    private void OnPlaybackTimerTick(object? sender, EventArgs e)
    {
        if (!AudioPlaybackService.IsPlaying && !AudioPlaybackService.IsPaused)
        {
            StopPlaybackTimer();
            return;
        }
        IsPlaying = AudioPlaybackService.IsPlaying;
        var pos = AudioPlaybackService.GetPositionSeconds();
        CurrentTimer = FormatDuration(pos);
    }

    private void OnPlaybackEnded()
    {
        Dispatcher.UIThread.Post(() =>
        {
            IsPlaying = false;
            if (IsPaused) IsPaused = false;
            StopPlaybackTimer();
        });
    }

    [RelayCommand]
    private async Task ImportForSlot(CartItemViewModel? item)
    {
        if (item == null) return;
        var provider = (Application.Current?.ApplicationLifetime as IClassicDesktopStyleApplicationLifetime)?.MainWindow?.StorageProvider;
        if (provider == null) return;
        try
        {
            var files = await provider.OpenFilePickerAsync(new FilePickerOpenOptions
            {
                Title = I18nService.GetCaption("RecPanel.Import"),
                AllowMultiple = false,
                FileTypeFilter = new[]
                {
                    new FilePickerFileType("Audio files")
                    {
                        Patterns = new[] { "*.mp3", "*.mp2", "*.wav" },
                        MimeTypes = new[] { "audio/mpeg", "audio/wav" }
                    },
                    new FilePickerFileType("MP3") { Patterns = new[] { "*.mp3" } },
                    new FilePickerFileType("WAV") { Patterns = new[] { "*.wav" } },
                    FilePickerFileTypes.All
                }
            });
            if (files == null || files.Count == 0) return;
            var file = files[0];
            var path = file.Path.LocalPath;
            var name = Path.GetFileNameWithoutExtension(path);
            var sec = AudioPlaybackService.GetFileLengthSeconds(path);
            var duration = FormatDuration(sec);
            item.FilePath = path;
            item.Name = name;
            item.Duration = duration;
            item.IsEmpty = false;
            SaveCurrentBank();
            OnPropertyChanged(nameof(HasPlayableSlots));
            OnPropertyChanged(nameof(CanPressPlayPause));
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"CartPanel Import: {ex.Message}");
        }
    }

    private static string FormatDuration(double seconds)
    {
        var m = (int)(seconds / 60);
        var s = (int)(seconds % 60);
        return $"{m:D2}:{s:D2}";
    }

    /// <summary>Import audio from path into the given slot. Used by drag-drop and external calls.</summary>
    public void DropImport(string filePath, CartItemViewModel slot, string? displayName = null)
    {
        if (string.IsNullOrWhiteSpace(filePath) || slot == null || !File.Exists(filePath)) return;
        var name = !string.IsNullOrWhiteSpace(displayName) ? displayName : Path.GetFileNameWithoutExtension(filePath);
        var sec = AudioPlaybackService.GetFileLengthSeconds(filePath);
        var duration = FormatDuration(sec);
        slot.FilePath = filePath;
        slot.Name = name;
        slot.Duration = duration;
        slot.IsEmpty = false;
        SaveCurrentBank();
        OnPropertyChanged(nameof(HasPlayableSlots));
        OnPropertyChanged(nameof(CanPressPlayPause));
    }

    [RelayCommand]
    private void RemoveItem(CartItemViewModel? item)
    {
        if (item == null) return;
        item.FilePath = null;
        item.Name = string.Empty;
        item.Duration = "00:00";
        item.IsEmpty = true;
        SaveCurrentBank();
        OnPropertyChanged(nameof(HasPlayableSlots));
        OnPropertyChanged(nameof(CanPressPlayPause));
    }

    [RelayCommand]
    private void SelectBank(object? parameter)
    {
        if (parameter is int bank)
            SelectedBank = Math.Clamp(bank, 1, BanksCount);
        else if (parameter is string s && int.TryParse(s, out var b))
            SelectedBank = Math.Clamp(b, 1, BanksCount);
    }

    [RelayCommand]
    private void TogglePlayPause()
    {
        if (AudioPlaybackService.IsPlaying)
        {
            IsPaused = true;
            IsPlaying = false;
            AudioPlaybackService.Pause();
        }
        else if (AudioPlaybackService.IsPaused && IsPaused)
        {
            IsPaused = false;
            IsPlaying = true;
            AudioPlaybackService.Resume();
            StartPlaybackTimer();
        }
        else
        {
            // Idle: play first non-empty slot in current bank (skip empty slots)
            for (int i = 0; i < CartItems.Count; i++)
            {
                var item = CartItems[i];
                if (item.IsEmpty || string.IsNullOrWhiteSpace(item.FilePath)) continue;
                var path = item.FilePath!;
                if (!File.Exists(path)) continue;
                PlaySlotByIndex(i);
                return;
            }
        }
    }

    [RelayCommand]
    private void SetLayout(string layout)
    {
        LayoutMode = layout;
    }

    [RelayCommand]
    private void ToggleAutoLoad()
    {
        AutoLoad = !AutoLoad;
    }

    private void StartAutoLoadTimer()
    {
        _autoLoadTimer?.Stop();
        _autoLoadTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(AutoLoadIntervalMs) };
        _autoLoadTimer.Tick += OnAutoLoadTimerTick;
        _autoLoadTimer.Start();
    }

    private void StopAutoLoadTimer()
    {
        _autoLoadTimer?.Stop();
        _autoLoadTimer = null;
    }

    private void OnAutoLoadTimerTick(object? sender, EventArgs e)
    {
        if (!File.Exists(CartPersistencePath)) return;
        try
        {
            var currentWrite = File.GetLastWriteTimeUtc(CartPersistencePath);
            if (currentWrite <= _lastCartFileWriteTimeUtc) return;

            _lastCartFileWriteTimeUtc = currentWrite;
            LoadAllBanks();
            ApplyBankToCartItems(SelectedBank);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"CartPanel AutoLoad: {ex.Message}");
        }
    }

    public void Dispose()
    {
        AudioPlaybackService.PlaybackEnded -= OnPlaybackEnded;
        StopPlaybackTimer();
        StopAutoLoadTimer();
    }
}

internal sealed class CartSlotData
{
    public string? FilePath { get; set; }
    public string Name { get; set; } = string.Empty;
    public string Duration { get; set; } = "00:00";
}

internal sealed class CartPersistenceRoot
{
    public Dictionary<string, List<CartSlotData>> Banks { get; set; } = new();
}
