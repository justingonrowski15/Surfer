using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Threading.Tasks;
using Avalonia.Threading;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Surfer.Models;
using Surfer.Services;

namespace Surfer.ViewModels;

/// <summary>
/// ViewModel for the Rec panel (Voice Recorder) in the main bottom panel.
/// Core: 42RecEditor, Receditor. Layout matches legacy Rec Editor design.
/// Commands wire to RecEditorService (Core-derived logic).
/// </summary>
public partial class RecPanelViewModel : ViewModelBase, IDisposable
{
    private const double MinZoom = 1.0;
    private const double MaxZoom = 16.0;
    [ObservableProperty]
    private string _soundTitle = string.Empty;

    [ObservableProperty]
    private string _statusMessage = string.Empty;

    [ObservableProperty]
    private string _currentTime = "00:00.000";

    [ObservableProperty]
    private string _totalLength = "00:00.000";

    [ObservableProperty]
    private string _selectionStart = "00:00.000";

    [ObservableProperty]
    private string _selectionEnd = "00:00.000";

    [ObservableProperty]
    private double _selectionStartRatio;

    [ObservableProperty]
    private double _selectionEndRatio;

    public bool HasSelectionRange => SelectionEndRatio > SelectionStartRatio;

    [ObservableProperty]
    private double _leftFaderLevel = 1.0;

    [ObservableProperty]
    private double _rightFaderLevel = 1.0;

    [ObservableProperty]
    private bool _fadersLinked = true;

    public string FadersLinkedPadlockIcon => FadersLinked ? "🔒" : "🔓";

    [ObservableProperty]
    private double _track1FaderLevel = 1.0;

    [ObservableProperty]
    private double _track2FaderLevel = 1.0;

    [ObservableProperty]
    private double _track3FaderLevel = 1.0;

    /// <summary>dB display for master faders: "0 dB".</summary>
    public string MasterLeftDbDisplay => "0 dB";

    /// <summary>dB display for master faders: "0 dB".</summary>
    public string MasterRightDbDisplay => "0 dB";

    /// <summary>dB display for track faders, format (x,x) dB.</summary>
    public string Track1DbDisplay => FormatTrackDb(Track1FaderLevel);

    /// <summary>dB display for track faders, format (x,x) dB.</summary>
    public string Track2DbDisplay => FormatTrackDb(Track2FaderLevel);

    /// <summary>dB display for track faders, format (x,x) dB.</summary>
    public string Track3DbDisplay => FormatTrackDb(Track3FaderLevel);

    private static string FormatTrackDb(double level)
    {
        var db = Math.Clamp((level - 0.5) * 20, -9.9, 9.9);
        var whole = (int)db;
        var frac = (int)(Math.Abs(db - whole) * 10);
        return $"({whole},{frac}) dB";
    }

    private bool _updatingLinkedFaders;

    partial void OnLeftFaderLevelChanged(double value)
    {
        if (FadersLinked && !_updatingLinkedFaders) { _updatingLinkedFaders = true; RightFaderLevel = value; _updatingLinkedFaders = false; }
    }

    partial void OnRightFaderLevelChanged(double value)
    {
        if (FadersLinked && !_updatingLinkedFaders) { _updatingLinkedFaders = true; LeftFaderLevel = value; _updatingLinkedFaders = false; }
    }

    partial void OnTrack1FaderLevelChanged(double value) => OnPropertyChanged(nameof(Track1DbDisplay));

    partial void OnTrack2FaderLevelChanged(double value) => OnPropertyChanged(nameof(Track2DbDisplay));

    partial void OnTrack3FaderLevelChanged(double value) => OnPropertyChanged(nameof(Track3DbDisplay));

    [ObservableProperty]
    private bool _isRecording;

    [ObservableProperty]
    private bool _isPlaying;

    [ObservableProperty]
    private double _leftLevel;

    [ObservableProperty]
    private double _rightLevel;

    /// <summary>Peak values (0-1) for live waveform display during recording.</summary>
    public ObservableCollection<double> WaveformPeaks { get; } = new();

    /// <summary>Left channel peak values for stereo display.</summary>
    public ObservableCollection<double> WaveformPeaksLeft { get; } = new();

    /// <summary>Right channel peak values for stereo display.</summary>
    public ObservableCollection<double> WaveformPeaksRight { get; } = new();

    /// <summary>True if waveform data is stereo (separate left/right channels).</summary>
    [ObservableProperty]
    private bool _isStereoWaveform;

    /// <summary>Timeline tick marks for waveform (label + position ratio).</summary>
    public ObservableCollection<WaveformTimelineTick> TimelineTicks { get; } = new();

    /// <summary>True when waveform has no data to display.</summary>
    public bool IsWaveformEmpty => WaveformPeaks.Count == 0 && WaveformPeaksLeft.Count == 0;

    [ObservableProperty]
    private bool _isLoadingWaveform;

    /// <summary>Playhead position as ratio 0.0–1.0 for the vertical bar over the waveform.</summary>
    [ObservableProperty]
    private double _playheadPositionRatio;

    /// <summary>Total duration of loaded file in seconds (for playhead ratio).</summary>
    private double _totalDurationSeconds;

    [ObservableProperty]
    private double _zoomLevel = 1.0;

    /// <summary>Active tab in the right panel (Volume, Silence, EQ, Tempo).</summary>
    [ObservableProperty]
    private RightPanelTab _rightPanelTab = RightPanelTab.Volume;

    [ObservableProperty]
    private string _insertSilenceMsText = "5000";

    [ObservableProperty]
    private string _trimVolumeText = "10";

    [ObservableProperty]
    private string _trimMinLengthMsText = "5000";

    /// <summary>EQ band gains 0–1 (0.5 = unity). Bands: 80, 170, 310, 600, 1k, 3k, 6k, 12k, 14k, 16k Hz.</summary>
    [ObservableProperty] private double _eqBand0 = 0.5;
    [ObservableProperty] private double _eqBand1 = 0.5;
    [ObservableProperty] private double _eqBand2 = 0.5;
    [ObservableProperty] private double _eqBand3 = 0.5;
    [ObservableProperty] private double _eqBand4 = 0.5;
    [ObservableProperty] private double _eqBand5 = 0.5;
    [ObservableProperty] private double _eqBand6 = 0.5;
    [ObservableProperty] private double _eqBand7 = 0.5;
    [ObservableProperty] private double _eqBand8 = 0.5;
    [ObservableProperty] private double _eqBand9 = 0.5;

    [ObservableProperty]
    private string _eqPreset = "Not set";

    public string[] EqPresets { get; } = { "Not set" };

    /// <summary>Loop playback when it reaches the end (Rec panel).</summary>
    public bool IsLoopEnabled
    {
        get => AudioPlaybackService.Loop;
        set { AudioPlaybackService.Loop = value; OnPropertyChanged(nameof(IsLoopEnabled)); }
    }

    /// <summary>Playback tempo multiplier 0.5–2 (1 = normal). ManagedBass.Fx.</summary>
    public float PlaybackTempo
    {
        get => AudioPlaybackService.Tempo;
        set
        {
            var v = Math.Clamp(value, 0.5f, 2f);
            if (Math.Abs(AudioPlaybackService.Tempo - v) < 0.001f) return;
            AudioPlaybackService.SetTempo(v);
            OnPropertyChanged(nameof(PlaybackTempoDisplay));
            OnPropertyChanged(nameof(TempoChangePercentDisplay));
            OnPropertyChanged(nameof(NeededLengthDisplay));
        }
    }

    /// <summary>Display string for tempo (e.g. "100%").</summary>
    public string PlaybackTempoDisplay => $"{(int)(PlaybackTempo * 100)}%";

    /// <summary>Tempo change in percent: 0% = normal, +50% = 1.5x, -50% = 0.5x.</summary>
    public string TempoChangePercentDisplay => $"{(int)((PlaybackTempo - 1) * 100)}%";

    /// <summary>Current audio length for Tempo tab (HH:MM:SS.fff).</summary>
    public string CurrentLengthDisplay => FormatLengthHms(TotalDurationSeconds);

    /// <summary>Needed length after tempo change (HH:MM:SS.fff).</summary>
    public string NeededLengthDisplay => FormatLengthHms(TotalDurationSeconds / PlaybackTempo);

    private static string FormatLengthHms(double seconds)
    {
        if (seconds < 0) seconds = 0;
        var totalMs = (long)(seconds * 1000);
        var h = totalMs / 3600000;
        var m = (totalMs % 3600000) / 60000;
        var s = (totalMs % 60000) / 1000;
        var frac = totalMs % 1000;
        return $"{h:D2}:{m:D2}:{s:D2}.{frac:D3}";
    }

    /// <summary>Multi-resolution pyramid when loaded from file; null when recording or no file.</summary>
    private WaveformPyramid? _waveformPyramid;

    public double TotalDurationSeconds => _totalDurationSeconds;

    /// <summary>Approximate waveform area width in pixels for level selection; fallback used if 0.</summary>
    private double _waveformViewWidth = 800;

    private double _waveformViewOffsetPx;
    private double _waveformViewExtentPx;
    private double _waveformViewViewportPx;

    /// <summary>Waveform area height in pixels (for scaling peaks to panel size).</summary>
    [ObservableProperty]
    private double _waveformViewHeight = 120;

    /// <summary>Set from view when waveform area size/scroll changes. Reloads peaks and timeline.</summary>
    public void SetWaveformViewState(double width, double height, double offsetPx, double extentPx, double viewportPx)
    {
        var w = width > 0 ? width : 800;
        var widthChanged = Math.Abs(_waveformViewWidth - w) >= 1;
        if (widthChanged)
        {
            _waveformViewWidth = w;
            ApplyWaveformLevel();
            UpdateTimelineTicks();
        }

        if (height > 0 && Math.Abs(_waveformViewHeight - height) >= 1)
            WaveformViewHeight = height;

        _waveformViewOffsetPx = Math.Max(0, offsetPx);
        _waveformViewExtentPx = Math.Max(0, extentPx);
        _waveformViewViewportPx = Math.Max(0, viewportPx);
        UpdateTimelineTicks();
    }

    partial void OnZoomLevelChanged(double value)
    {
        ApplyWaveformLevel();
        UpdateTimelineTicks();
    }

    /// <summary>Bar width in pixels in the view (Border Width in ItemsControl ItemTemplate).</summary>
    private const double BarWidthPx = 2.0;

    private void ApplyWaveformLevel()
    {
        if (_waveformPyramid == null || _waveformPyramid.Levels.Count == 0) return;
        // Content width = barCount * BarWidthPx * ZoomLevel. For no horizontal scroll we need content width <= viewport width.
        // So barCount <= viewportWidth / (BarWidthPx * ZoomLevel).
        var viewWidth = _waveformViewWidth > 0 ? _waveformViewWidth : 800;
        var zoom = Math.Max(0.25, ZoomLevel);
        var maxBarsToFit = viewWidth / (BarWidthPx * zoom);
        var desiredBars = (int)Math.Max(1, maxBarsToFit);
        var levelIndex = _waveformPyramid.GetLevelForBarCount(desiredBars);
        
        IsStereoWaveform = _waveformPyramid.IsStereo;
        
        if (_waveformPyramid.IsStereo)
        {
            var leftLevel = _waveformPyramid.GetLeftLevel(levelIndex);
            var rightLevel = _waveformPyramid.GetRightLevel(levelIndex);
            var leftPeaks = leftLevel.Count < desiredBars
                ? UpsampleToBarCount(leftLevel, desiredBars)
                : DownsampleToBarCount(leftLevel, desiredBars);
            var rightPeaks = rightLevel.Count < desiredBars
                ? UpsampleToBarCount(rightLevel, desiredBars)
                : DownsampleToBarCount(rightLevel, desiredBars);
            
            WaveformPeaksLeft.Clear();
            WaveformPeaksRight.Clear();
            foreach (var p in leftPeaks)
                WaveformPeaksLeft.Add(p);
            foreach (var p in rightPeaks)
                WaveformPeaksRight.Add(p);
            WaveformPeaks.Clear();
        }
        else
        {
            var level = _waveformPyramid.GetLevel(levelIndex);
            var peaksToShow = level.Count < desiredBars
                ? UpsampleToBarCount(level, desiredBars)
                : DownsampleToBarCount(level, desiredBars);
            WaveformPeaks.Clear();
            foreach (var p in peaksToShow)
                WaveformPeaks.Add(p);
            WaveformPeaksLeft.Clear();
            WaveformPeaksRight.Clear();
        }
        
        OnPropertyChanged(nameof(IsWaveformEmpty));
        UpdateTimelineTicks();
    }


    private void UpdateTimelineTicks()
    {
        TimelineTicks.Clear();
        var durationSeconds = _totalDurationSeconds;
        if (durationSeconds <= 0) return;

        var viewWidth = _waveformViewWidth > 0 ? _waveformViewWidth : 800;
        var zoom = Math.Max(1.0, ZoomLevel);
        var contentWidth = viewWidth * zoom;
        var viewport = _waveformViewViewportPx > 0 ? _waveformViewViewportPx : viewWidth;
        var extent = _waveformViewExtentPx > 0 ? _waveformViewExtentPx : contentWidth;
        var offset = Math.Clamp(_waveformViewOffsetPx, 0, Math.Max(0, extent - viewport));

        var visibleStartRatio = extent > 0 ? offset / extent : 0;
        var visibleDurationRatio = extent > 0 ? viewport / extent : 1;
        var visibleStartSec = visibleStartRatio * durationSeconds;
        var visibleDurationSec = Math.Max(0.001, visibleDurationRatio * durationSeconds);

        // Always show 10 labels across the visible range
        var tickCount = 10;
        var step = visibleDurationSec / (tickCount - 1);
        for (var i = 0; i < tickCount; i++)
        {
            var seconds = visibleStartSec + step * i;
            var positionRatio = visibleDurationSec > 0
                ? Math.Clamp((seconds - visibleStartSec) / visibleDurationSec, 0, 1)
                : 0;
            TimelineTicks.Add(new WaveformTimelineTick(positionRatio, seconds, FormatTimelineLabel(seconds)));
        }
    }

    private static string FormatTimelineLabel(double seconds)
    {
        if (seconds < 0) seconds = 0;
        var ts = TimeSpan.FromSeconds(seconds);
        if (ts.TotalHours >= 1)
            return $"{(int)ts.TotalHours:D2}:{ts.Minutes:D2}:{ts.Seconds:D2}.{ts.Milliseconds / 100:D1}";
        return $"{ts.Minutes:D2}:{ts.Seconds:D2}.{ts.Milliseconds / 100:D1}";
    }

    /// <summary>Returns at most targetBarCount peaks (downsampling by taking max over segments if level has more).</summary>
    private static List<double> DownsampleToBarCount(IReadOnlyList<double> level, int targetBarCount)
    {
        if (targetBarCount <= 0) return new List<double>();
        if (level.Count <= targetBarCount)
        {
            var list = new List<double>(level.Count);
            foreach (var p in level) list.Add(p);
            return list;
        }
        var result = new List<double>(targetBarCount);
        var step = (double)level.Count / targetBarCount;
        for (var j = 0; j < targetBarCount; j++)
        {
            var start = (int)(j * step);
            var end = (int)Math.Min(level.Count, (j + 1) * step);
            if (start >= end) { result.Add(level[Math.Min(start, level.Count - 1)]); continue; }
            var max = 0.0;
            for (var i = start; i < end; i++)
                if (level[i] > max) max = level[i];
            result.Add(max);
        }
        return result;
    }

    /// <summary>Returns exactly targetBarCount peaks by linear interpolation when level has fewer bars.</summary>
    private static List<double> UpsampleToBarCount(IReadOnlyList<double> level, int targetBarCount)
    {
        if (targetBarCount <= 0) return new List<double>();
        if (level.Count == 0) return new List<double>();
        if (level.Count == 1)
        {
            var single = new List<double>(targetBarCount);
            for (var i = 0; i < targetBarCount; i++) single.Add(level[0]);
            return single;
        }

        var result = new List<double>(targetBarCount);
        var maxIndex = level.Count - 1;
        for (var j = 0; j < targetBarCount; j++)
        {
            var pos = (double)j * maxIndex / (targetBarCount - 1);
            var i0 = (int)Math.Floor(pos);
            var i1 = Math.Min(i0 + 1, maxIndex);
            var t = pos - i0;
            var v = level[i0] + (level[i1] - level[i0]) * t;
            result.Add(v);
        }
        return result;
    }

    private void RefreshSelection()
    {
        var (start, end) = RecEditorService.GetSelection();
        SelectionStart = AudioPlaybackService.FormatTime(start);
        SelectionEnd = AudioPlaybackService.FormatTime(end);
        UpdateSelectionRatios(start, end);
    }

    public void UpdateSelectionFromSeconds(double startSec, double endSec)
    {
        var duration = _totalDurationSeconds;
        if (duration <= 0) return;
        var start = Math.Clamp(startSec, 0, duration);
        var end = Math.Clamp(endSec, 0, duration);
        RecEditorService.SetSelection(start, end);
        SelectionStart = AudioPlaybackService.FormatTime(start);
        SelectionEnd = AudioPlaybackService.FormatTime(end);
        UpdateSelectionRatios(start, end);
    }

    private void UpdateSelectionRatios(double startSec, double endSec)
    {
        var duration = _totalDurationSeconds;
        if (duration <= 0)
        {
            SelectionStartRatio = 0;
            SelectionEndRatio = 0;
            OnPropertyChanged(nameof(HasSelectionRange));
            return;
        }
        var min = Math.Max(0, Math.Min(startSec, endSec));
        var max = Math.Max(0, Math.Max(startSec, endSec));
        SelectionStartRatio = Math.Clamp(min / duration, 0, 1);
        SelectionEndRatio = Math.Clamp(max / duration, 0, 1);
        OnPropertyChanged(nameof(HasSelectionRange));
    }

    private void SetTotalDurationSeconds(double value)
    {
        _totalDurationSeconds = value;
        OnPropertyChanged(nameof(TotalDurationSeconds));
        OnPropertyChanged(nameof(CurrentLengthDisplay));
        OnPropertyChanged(nameof(NeededLengthDisplay));
    }

    private async Task LoadWaveformFromFileAsync(string path)
    {
        if (string.IsNullOrEmpty(path) || !System.IO.File.Exists(path))
            return;
        IsLoadingWaveform = true;
        _waveformPyramid = null;
        try
        {
            var pyramid = await Task.Run(() =>
            {
                var cached = WaveformCacheService.Get(path);
                if (cached != null) return cached;
                var computed = WaveformPeakService.ComputePyramid(path);
                if (computed != null)
                    WaveformCacheService.Set(path, computed, persistToDisk: true);
                return computed;
            }).ConfigureAwait(true);

            await Dispatcher.UIThread.InvokeAsync(() =>
            {
                try
                {
                    _waveformPyramid = pyramid;
                    if (pyramid == null || pyramid.Levels.Count == 0)
                    {
                        WaveformPeaks.Clear();
                        WaveformPeaksLeft.Clear();
                        WaveformPeaksRight.Clear();
                        IsStereoWaveform = false;
                        OnPropertyChanged(nameof(IsWaveformEmpty));
                        if (pyramid == null)
                            StatusMessage = "No waveform data (check file format or BASS).";
                    }
                    else
                        ApplyWaveformLevel();
                }
                finally
                {
                    IsLoadingWaveform = false;
                }
            });
        }
        catch (Exception ex)
        {
            StatusMessage = $"Waveform load: {ex.Message}";
            IsLoadingWaveform = false;
        }
    }

    private DispatcherTimer? _levelTimer;
    private DispatcherTimer? _playbackTimer;
    private DateTime _recordingStartTime;
    private const int MaxWaveformPeaks = 800;

    public RecPanelViewModel()
    {
        RecEditorService.PlaybackEnded += OnPlaybackEnded;
    }

    public void Dispose() => RecEditorService.PlaybackEnded -= OnPlaybackEnded;

    private void OnPlaybackEnded()
    {
        Avalonia.Threading.Dispatcher.UIThread.Post(() =>
        {
            IsPlaying = false;
            StopPlaybackTimer();
            var path = RecEditorService.LoadedFilePath;
            if (path != null)
            {
                SetTotalDurationSeconds(RecEditorService.GetFileLengthSeconds(path));
                CurrentTime = AudioPlaybackService.FormatTime(_totalDurationSeconds);
                PlayheadPositionRatio = 1.0;
                UpdateTimelineTicks();
            }
            else
            {
                CurrentTime = "00:00.000";
                PlayheadPositionRatio = 0;
                TimelineTicks.Clear();
            }
            UpdateSelectionRatios(0, 0);
        });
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
    }

    private void OnPlaybackTimerTick(object? sender, EventArgs e)
    {
        if (!AudioPlaybackService.IsPlaying && !AudioPlaybackService.IsPaused)
        {
            StopPlaybackTimer();
            return;
        }
        var pos = AudioPlaybackService.GetPositionSeconds();
        CurrentTime = AudioPlaybackService.FormatTime(pos);
        if (_totalDurationSeconds > 0)
            PlayheadPositionRatio = Math.Clamp(pos / _totalDurationSeconds, 0, 1);
    }

    // I18n captions
    public string CaptionSoundTitle => I18nService.GetCaption("RecPanel.SoundTitle");
    public string CaptionNew => I18nService.GetCaption("RecPanel.New");
    public string CaptionImport => I18nService.GetCaption("RecPanel.Import");
    public string CaptionCut => I18nService.GetCaption("RecPanel.Cut");
    public string CaptionCopy => I18nService.GetCaption("RecPanel.Copy");
    public string CaptionPaste => I18nService.GetCaption("RecPanel.Paste");
    public string CaptionUndo => I18nService.GetCaption("RecPanel.Undo");
    public string CaptionSave => I18nService.GetCaption("RecPanel.Save");
    public string CaptionExport => I18nService.GetCaption("RecPanel.Export");
    public string CaptionToNew => I18nService.GetCaption("RecPanel.ToNew");
    public string CaptionZoomIn => I18nService.GetCaption("RecPanel.ZoomIn");
    public string CaptionZoomOut => I18nService.GetCaption("RecPanel.ZoomOut");
    public string CaptionZoomTo => I18nService.GetCaption("RecPanel.ZoomTo");
    public string CaptionClear => I18nService.GetCaption("RecPanel.Clear");
    public string CaptionClearAll => I18nService.GetCaption("RecPanel.ClearAll");
    public string CaptionCloseSelection => I18nService.GetCaption("RecPanel.CloseSelection");
    public string CaptionToAll => I18nService.GetCaption("RecPanel.ToAll");
    public string CaptionAll => I18nService.GetCaption("RecPanel.All");
    public string CaptionPlay => I18nService.GetCaption("RecPanel.Play");
    public string CaptionStop => I18nService.GetCaption("RecPanel.Stop");
    public string CaptionPause => I18nService.GetCaption("RecPanel.Pause");
    public string CaptionRecord => I18nService.GetCaption("RecPanel.Record");
    public string CaptionSkipBackward => I18nService.GetCaption("RecPanel.SkipBackward");
    public string CaptionSkipForward => I18nService.GetCaption("RecPanel.SkipForward");
    public string CaptionRewind => I18nService.GetCaption("RecPanel.Rewind");
    public string CaptionFastForward => I18nService.GetCaption("RecPanel.FastForward");
    public string CaptionCue => I18nService.GetCaption("RecPanel.Cue");
    public string CaptionMarkIn => I18nService.GetCaption("RecPanel.MarkIn");
    public string CaptionMarkOut => I18nService.GetCaption("RecPanel.MarkOut");
    public string CaptionContinueRecording => I18nService.GetCaption("RecPanel.ContinueRecording");
    public string CaptionNewRecording => I18nService.GetCaption("RecPanel.NewRecording");
    public string CaptionEffects => I18nService.GetCaption("RecPanel.Effects");
    public string CaptionMarkers => I18nService.GetCaption("RecPanel.Markers");
    public string CaptionVolume => I18nService.GetCaption("RecPanel.Volume");
    public string CaptionSilence => I18nService.GetCaption("RecPanel.Silence");
    public string CaptionEQ => I18nService.GetCaption("RecPanel.EQ");
    public string CaptionTempo => I18nService.GetCaption("RecPanel.Tempo");
    public string CaptionNormalize => I18nService.GetCaption("RecPanel.Normalize");

    [RelayCommand]
    private void NewDoc()
    {
        RecEditorService.New();
        SoundTitle = string.Empty;
        CurrentTime = "00:00.000";
        TotalLength = "00:00.000";
        SetTotalDurationSeconds(0);
        PlayheadPositionRatio = 0;
        SelectionStart = "00:00.000";
        SelectionEnd = "00:00.000";
        UpdateSelectionRatios(0, 0);
        _waveformPyramid = null;
        WaveformPeaks.Clear();
        WaveformPeaksLeft.Clear();
        WaveformPeaksRight.Clear();
        IsStereoWaveform = false;
        OnPropertyChanged(nameof(IsWaveformEmpty));
        TimelineTicks.Clear();
        StatusMessage = "New document ready.";
    }

    [RelayCommand]
    private async Task ImportAsync()
    {
        try
        {
            var (path, title, error) = await RecEditorService.ImportAsync().ConfigureAwait(true);
            if (error != null)
            {
                StatusMessage = error;
                return;
            }
            if (path != null && title != null)
            {
                SoundTitle = title;
                StatusMessage = "Importing...";
                try
                {
                SetTotalDurationSeconds(RecEditorService.GetFileLengthSeconds(path));
                    TotalLength = AudioPlaybackService.FormatTime(_totalDurationSeconds);
                    UpdateTimelineTicks();
                }
                catch
                {
                    SetTotalDurationSeconds(0);
                    TotalLength = "00:00.000";
                    TimelineTicks.Clear();
                }
                PlayheadPositionRatio = 0;
                StatusMessage = "Loading waveform...";
                await LoadWaveformFromFileAsync(path).ConfigureAwait(true);
                StatusMessage = $"Imported: {System.IO.Path.GetFileName(path)}";
            }
        }
        catch (DllNotFoundException)
        {
            StatusMessage = "BASS library not found. Download bass.dll from https://www.un4seen.com/bass.html (x64 folder) and place it in runtimes\\win-x64\\native, then rebuild.";
        }
    }

    [RelayCommand]
    private void Cut()
    {
        var (_, msg) = RecEditorService.Cut();
        RefreshSelection();
        StatusMessage = msg;
    }

    [RelayCommand]
    private void Copy()
    {
        var (_, msg) = RecEditorService.Copy();
        StatusMessage = msg;
    }

    [RelayCommand]
    private async Task PasteAsync()
    {
        var (ok, msg) = RecEditorService.Paste();
        StatusMessage = msg;
        if (ok)
        {
            var path = RecEditorService.LoadedFilePath;
            if (!string.IsNullOrEmpty(path))
                await LoadWaveformFromFileAsync(path).ConfigureAwait(true);
        }
    }

    [RelayCommand]
    private async Task UndoAsync()
    {
        var (ok, msg) = RecEditorService.Undo();
        StatusMessage = msg;
        if (ok)
        {
            var path = RecEditorService.LoadedFilePath;
            if (!string.IsNullOrEmpty(path))
            {
                RefreshSelection();
                SetTotalDurationSeconds(RecEditorService.GetFileLengthSeconds(path));
                TotalLength = AudioPlaybackService.FormatTime(_totalDurationSeconds);
                UpdateTimelineTicks();
                await LoadWaveformFromFileAsync(path).ConfigureAwait(true);
            }
        }
    }

    [RelayCommand]
    private void SetSelectionStart()
    {
        RecEditorService.SetSelectionStartToCurrent();
        RefreshSelection();
        StatusMessage = "Selection start set to playhead.";
    }

    [RelayCommand]
    private void SetSelectionEnd()
    {
        RecEditorService.SetSelectionEndToCurrent();
        RefreshSelection();
        StatusMessage = "Selection end set to playhead.";
    }

    [RelayCommand]
    private async Task SaveAsync()
    {
        var (ok, msg) = await RecEditorService.SaveAsync(SoundTitle).ConfigureAwait(true);
        StatusMessage = msg;
    }

    [RelayCommand]
    private async Task ExportAsync()
    {
        var (ok, msg) = await RecEditorService.ExportAsync().ConfigureAwait(true);
        StatusMessage = msg;
    }

    [RelayCommand]
    private async Task ToNewAsync()
    {
        var (ok, msg) = await RecEditorService.SaveSelectionToNewAsync().ConfigureAwait(true);
        StatusMessage = msg;
    }

    [RelayCommand]
    private void ZoomIn()
    {
        ZoomLevel = Math.Min(MaxZoom, ZoomLevel * 1.25);
        StatusMessage = $"Zoom {(int)(ZoomLevel * 100)}%";
    }

    [RelayCommand]
    private void ZoomOut()
    {
        ZoomLevel = Math.Max(MinZoom, ZoomLevel / 1.25);
        StatusMessage = $"Zoom {(int)(ZoomLevel * 100)}%";
    }

    [RelayCommand]
    private void ZoomTo()
    {
        var (start, end) = RecEditorService.GetSelection();
        var duration = _totalDurationSeconds;
        var selDuration = end - start;
        if (duration > 0 && selDuration > 0 && selDuration < duration)
        {
            var desiredZoom = duration / selDuration;
            ZoomLevel = Math.Clamp(desiredZoom, MinZoom, MaxZoom);
            StatusMessage = "Zoom to selection.";
        }
        else
        {
            ZoomLevel = MinZoom;
            StatusMessage = "Zoom 100%";
        }
    }

    [RelayCommand]
    private void ToAll()
    {
        ZoomLevel = MinZoom;
        StatusMessage = "Zoom to all.";
    }

    [RelayCommand]
    private void All()
    {
        ZoomLevel = MinZoom;
        StatusMessage = "View all.";
    }

    [RelayCommand]
    private void Clear()
    {
        var (_, msg) = RecEditorService.Clear();
        RefreshSelection();
        StatusMessage = msg;
    }

    [RelayCommand]
    private void ClearAll()
    {
        var (_, msg) = RecEditorService.ClearAll();
        StatusMessage = msg;
        SoundTitle = string.Empty;
        CurrentTime = "00:00.000";
        TotalLength = "00:00.000";
        SetTotalDurationSeconds(0);
        PlayheadPositionRatio = 0;
        SelectionStart = "00:00.000";
        SelectionEnd = "00:00.000";
        UpdateSelectionRatios(0, 0);
        _waveformPyramid = null;
        WaveformPeaks.Clear();
        WaveformPeaksLeft.Clear();
        WaveformPeaksRight.Clear();
        IsStereoWaveform = false;
        OnPropertyChanged(nameof(IsWaveformEmpty));
        TimelineTicks.Clear();
    }

    [RelayCommand]
    private void CloseSelection()
    {
        var (_, msg) = RecEditorService.CloseSelection();
        RefreshSelection();
        StatusMessage = msg;
    }

    // --- Playback controls (Core: CommandPlay, CommandStop, CommandPause, CommandStartRec, commandGotoStart, commandGoToEnd, btnRewind, btnForward, btnInsertCuePoint) ---

    [RelayCommand]
    private async Task PlayAsync()
    {
        var path = RecEditorService.LoadedFilePath;
        if (!string.IsNullOrEmpty(path) && WaveformPeaks.Count == 0)
        {
            StatusMessage = "Loading waveform...";
            await LoadWaveformFromFileAsync(path).ConfigureAwait(true);
        }

        var (ok, msg) = RecEditorService.Play();
        StatusMessage = msg;
        if (ok)
        {
            IsPlaying = true;
            IsRecording = false;
            if (path != null)
                SetTotalDurationSeconds(RecEditorService.GetFileLengthSeconds(path));
            UpdateTimelineTicks();
            PlayheadPositionRatio = _totalDurationSeconds > 0
                ? Math.Clamp(AudioPlaybackService.GetPositionSeconds() / _totalDurationSeconds, 0, 1)
                : 0;
            var vol = (float)((LeftFaderLevel + RightFaderLevel) / 2);
            AudioPlaybackService.SetVolume(vol);
            StartPlaybackTimer();
        }
    }

    [RelayCommand]
    private void Stop()
    {
        StopLevelTimer();
        StopPlaybackTimer();
        var (ok, msg) = RecEditorService.Stop();
        StatusMessage = msg;
        if (ok)
        {
            IsPlaying = false;
            IsRecording = false;
            LeftLevel = 0;
            RightLevel = 0;
            // If we just saved a recording, update SoundTitle and waveform
            var path = RecEditorService.LoadedFilePath;
            if (!string.IsNullOrEmpty(path))
            {
                SoundTitle = System.IO.Path.GetFileNameWithoutExtension(path);
                SetTotalDurationSeconds(RecEditorService.GetFileLengthSeconds(path));
                TotalLength = AudioPlaybackService.FormatTime(_totalDurationSeconds);
                UpdateTimelineTicks();
                PlayheadPositionRatio = 0;
                RefreshSelection();
                _ = LoadWaveformFromFileAsync(path);
            }
        }
    }

    [RelayCommand]
    private void Pause()
    {
        var (ok, msg) = RecEditorService.Pause();
        StatusMessage = msg;
        if (ok && RecEditorService.EditorActionIs == "playback paused")
            StopPlaybackTimer();
        else if (ok && RecEditorService.EditorActionIs == "play")
            StartPlaybackTimer();
    }

    [RelayCommand]
    private void Record()
    {
        var (ok, msg) = RecEditorService.StartRecord();
        StatusMessage = msg;
        if (ok)
        {
            IsRecording = true;
            IsPlaying = false;
            LeftLevel = 0;
            RightLevel = 0;
            _waveformPyramid = null;
            WaveformPeaks.Clear();
            WaveformPeaksLeft.Clear();
            WaveformPeaksRight.Clear();
            IsStereoWaveform = false;
            OnPropertyChanged(nameof(IsWaveformEmpty));
            UpdateSelectionRatios(0, 0);
            TimelineTicks.Clear();
            _recordingStartTime = DateTime.UtcNow;
            if (string.IsNullOrEmpty(SoundTitle))
                SoundTitle = $"voice {DateTime.Now:yyyy.MM.dd HH:mm:ss}";
            StartLevelTimer();
        }
    }

    [RelayCommand]
    private void SkipToStart()
    {
        var (ok, msg) = RecEditorService.SkipToStart();
        StatusMessage = msg;
        if (ok)
        {
            CurrentTime = "00:00.000";
            PlayheadPositionRatio = 0;
            if (!AudioPlaybackService.IsPlaying) IsPlaying = false;
        }
    }

    [RelayCommand]
    private void SkipToEnd()
    {
        var (ok, msg) = RecEditorService.SkipToEnd();
        StatusMessage = msg;
        if (ok)
        {
            CurrentTime = TotalLength;
            PlayheadPositionRatio = _totalDurationSeconds > 0 ? 1.0 : 0;
        }
    }

    [RelayCommand]
    private void Rewind()
    {
        var (ok, msg) = RecEditorService.Rewind();
        StatusMessage = msg;
    }

    [RelayCommand]
    private void FastForward()
    {
        var (ok, msg) = RecEditorService.FastForward();
        StatusMessage = msg;
    }

    [RelayCommand]
    private void InsertCuePoint()
    {
        var (ok, msg) = RecEditorService.InsertCuePoint();
        StatusMessage = msg;
    }

    [RelayCommand]
    private async Task ContinueRecordingAsync()
    {
        var (ok, msg) = await RecEditorService.ContinueRecordingAsync().ConfigureAwait(true);
        StatusMessage = msg;
        if (ok)
        {
            IsRecording = true;
            IsPlaying = false;
            StartLevelTimer();
        }
    }

    [RelayCommand]
    private void NewRecording()
    {
        NewDoc();
        Record();
    }

    [RelayCommand]
    private void Effects()
    {
        StatusMessage = "Effects (Volume, Silence, EQ, Tempo) require waveform DSP.";
    }

    [RelayCommand]
    private void Markers()
    {
        var markers = RecEditorService.Markers;
        StatusMessage = markers.Count > 0
            ? $"Markers: {markers.Count} cue points. Save to persist. Open Markers window from menu or use CUE to add."
            : "No markers. Use CUE button to add at current position.";
        // Markers window can be opened via MainWindow or we show a simple dialog here
        OpenMarkersWindow();
    }

    private void OpenMarkersWindow()
    {
        try
        {
            var vm = new RecMarkersViewModel();
            var win = new Surfer.Views.RecMarkersWindow { DataContext = vm };
            win.Show();
        }
        catch (Exception ex)
        {
            StatusMessage = "Markers: " + ex.Message;
        }
    }

    [RelayCommand]
    private void Volume()
    {
        var (ok, msg) = RecEditorService.ApplyVolumeToSelection(1.5);
        StatusMessage = msg;
        if (ok)
        {
            var path = RecEditorService.LoadedFilePath;
            if (!string.IsNullOrEmpty(path)) _ = LoadWaveformFromFileAsync(path);
        }
    }

    [RelayCommand]
    private void InsertSilence()
    {
        if (!int.TryParse(InsertSilenceMsText, out var ms)) ms = 5000;
        ms = Math.Clamp(ms, 1, 3600000);
        var (ok, msg) = RecEditorService.InsertSilence(ms);
        StatusMessage = msg;
        if (ok)
        {
            var path = RecEditorService.LoadedFilePath;
            if (!string.IsNullOrEmpty(path)) _ = LoadWaveformFromFileAsync(path);
        }
    }

    [RelayCommand]
    private void TrimSilence()
    {
        if (!int.TryParse(TrimVolumeText, out var vol)) vol = 10;
        if (!int.TryParse(TrimMinLengthMsText, out var ms)) ms = 5000;
        vol = Math.Clamp(vol, 1, 100);
        ms = Math.Max(0, ms);
        var (ok, msg) = RecEditorService.TrimSilence(vol, ms);
        StatusMessage = msg;
        if (ok)
        {
            var path = RecEditorService.LoadedFilePath;
            if (!string.IsNullOrEmpty(path)) _ = LoadWaveformFromFileAsync(path);
        }
    }

    [RelayCommand]
    private void Silence()
    {
        var (ok, msg) = RecEditorService.ReplaceSelectionWithSilence();
        StatusMessage = msg;
        if (ok)
        {
            RefreshSelection();
            var path = RecEditorService.LoadedFilePath;
            if (!string.IsNullOrEmpty(path)) _ = LoadWaveformFromFileAsync(path);
        }
    }

    [RelayCommand]
    private void EQ()
    {
        StatusMessage = "EQ effect: requires DSP integration.";
    }

    [RelayCommand]
    private void ApplyEq()
    {
        StatusMessage = "EQ effect: requires DSP integration.";
    }

    [RelayCommand]
    private void Tempo()
    {
        StatusMessage = $"Tempo: {PlaybackTempoDisplay} (use slider below). Change applies to next play or current if using tempo.";
    }

    [RelayCommand]
    private void SelectVolumeTab() => RightPanelTab = RightPanelTab.Volume;

    [RelayCommand]
    private void SelectSilenceTab() => RightPanelTab = RightPanelTab.Silence;

    [RelayCommand]
    private void SelectEQTab() => RightPanelTab = RightPanelTab.EQ;

    [RelayCommand]
    private void SelectTempoTab() => RightPanelTab = RightPanelTab.Tempo;

    [RelayCommand]
    private void ToggleFadersLinked()
    {
        FadersLinked = !FadersLinked;
        OnPropertyChanged(nameof(FadersLinkedPadlockIcon));
    }

    [RelayCommand]
    private void Normalize()
    {
        var (ok, msg) = RecEditorService.NormalizeSelection();
        StatusMessage = msg;
        if (ok)
        {
            var path = RecEditorService.LoadedFilePath;
            if (!string.IsNullOrEmpty(path)) _ = LoadWaveformFromFileAsync(path);
        }
    }

    private void StartLevelTimer()
    {
        _levelTimer?.Stop();
        _levelTimer = new DispatcherTimer
        {
            Interval = TimeSpan.FromMilliseconds(50)
        };
        _levelTimer.Tick += OnLevelTimerTick;
        _levelTimer.Start();
    }

    private void StopLevelTimer()
    {
        _levelTimer?.Stop();
        _levelTimer = null;
    }

    private void OnLevelTimerTick(object? sender, EventArgs e)
    {
        if (!AudioRecordingService.IsRecording && !AudioRecordingService.IsPaused)
        {
            StopLevelTimer();
            return;
        }

        var (left, right) = AudioRecordingService.GetCurrentLevel();
        LeftLevel = left;
        RightLevel = right;

        var peak = Math.Max(left, right);
        if (peak > 0.01)
        {
            WaveformPeaks.Add(peak);
            while (WaveformPeaks.Count > MaxWaveformPeaks)
                WaveformPeaks.RemoveAt(0);
            OnPropertyChanged(nameof(IsWaveformEmpty));
        }

        var elapsed = DateTime.UtcNow - _recordingStartTime;
        var ms = (long)elapsed.TotalMilliseconds;
        var sec = ms / 1000;
        var min = sec / 60;
        var frac = (ms % 1000);
        CurrentTime = $"{min:D2}:{(sec % 60):D2}.{frac:D3}";
    }
}

public enum RightPanelTab { Volume, Silence, EQ, Tempo }

public sealed record WaveformTimelineTick(double PositionRatio, double Seconds, string Label);
