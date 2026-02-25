using System;
using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Platform.Storage;

namespace Surfer.Services;

/// <summary>
/// Rec Editor service. Logic derived from Core 42RecEditor, Receditor.
/// Handles New, Import, Save, Export, Playback (Play, Stop, Pause, Record, Skip, Rewind, CUE) and placeholders.
/// </summary>
public static class RecEditorService
{
    private static string? _loadedFilePath;
    private static bool _loadedFileIsTemp;
    private static string? _clipboardPath;
    private const int MaxUndoDepth = 20;
    private static readonly List<string> _undoBackupPaths = new();
    private static readonly List<string> _redoBackupPaths = new();
    private static string? _continueAppendPath;
    private static double? _pendingSeekPositionSec;
    private static bool _hasUnsavedChanges;

    /// <summary>Editor action state. Core: editorActionIs ("play", "record", "stop", "playback paused", "record paused").</summary>
    private static string _editorActionIs = string.Empty;

    /// <summary>Selection range in seconds. (0,0) = no selection.</summary>
    private static double _selectionStartSec;
    private static double _selectionEndSec;

    /// <summary>Markers (cue points) in seconds.</summary>
    private static readonly System.Collections.Generic.List<double> _markers = new();

    public static string? LoadedFilePath => _loadedFilePath;
    public static string EditorActionIs => _editorActionIs;
    public static bool CanUndo => _undoBackupPaths.Count > 0;
    public static bool CanRedo => _redoBackupPaths.Count > 0;
    public static bool HasUnsavedChanges => _hasUnsavedChanges;

    /// <summary>Event when playback ends (e.g. reached end of file).</summary>
    public static event Action? PlaybackEnded
    {
        add => AudioPlaybackService.PlaybackEnded += value;
        remove => AudioPlaybackService.PlaybackEnded -= value;
    }

    /// <summary>Get copy of markers in seconds.</summary>
    public static IReadOnlyList<double> Markers => _markers.AsReadOnly();

    /// <summary>Get selection range in seconds. Returns (0,0) when no selection.</summary>
    public static (double StartSec, double EndSec) GetSelection()
    {
        var len = GetFileLengthSeconds(_loadedFilePath);
        if (_selectionStartSec >= _selectionEndSec || len <= 0)
            return (0, len);
        return (Math.Max(0, _selectionStartSec), Math.Min(len, _selectionEndSec));
    }

    /// <summary>Set selection range. Use (0,0) to clear.</summary>
    public static void SetSelection(double startSec, double endSec)
    {
        _selectionStartSec = Math.Max(0, startSec);
        _selectionEndSec = Math.Max(_selectionStartSec, endSec);
    }

    /// <summary>Set selection start to current playhead position.</summary>
    public static void SetSelectionStartToCurrent()
    {
        var pos = AudioPlaybackService.IsPlaying || AudioPlaybackService.IsPaused
            ? AudioPlaybackService.GetPositionSeconds()
            : 0;
        _selectionStartSec = pos;
        if (_selectionEndSec < _selectionStartSec)
            _selectionEndSec = _selectionStartSec;
    }

    /// <summary>Set selection end to current playhead position.</summary>
    public static void SetSelectionEndToCurrent()
    {
        var pos = AudioPlaybackService.IsPlaying || AudioPlaybackService.IsPaused
            ? AudioPlaybackService.GetPositionSeconds()
            : GetFileLengthSeconds(_loadedFilePath);
        _selectionEndSec = pos;
        if (_selectionStartSec > _selectionEndSec)
            _selectionStartSec = _selectionEndSec;
    }

    /// <summary>Clear selection (0,0).</summary>
    public static void ClearSelection()
    {
        _selectionStartSec = 0;
        _selectionEndSec = 0;
    }

    /// <summary>True if there is an active selection (start &lt; end).</summary>
    public static bool HasSelection
    {
        get
        {
            var len = GetFileLengthSeconds(_loadedFilePath);
            return len > 0 && _selectionStartSec < _selectionEndSec;
        }
    }

    /// <summary>Get file length in seconds. Returns 0 if no file or error.</summary>
    public static double GetFileLengthSeconds(string? path) =>
        string.IsNullOrEmpty(path) ? 0 : AudioPlaybackService.GetFileLengthSeconds(path);

    /// <summary>Get current playback position in seconds.</summary>
    public static double GetPlaybackPositionSeconds() => AudioPlaybackService.GetPositionSeconds();

    private static Window? GetMainWindow()
    {
        return (Application.Current?.ApplicationLifetime as IClassicDesktopStyleApplicationLifetime)?.MainWindow;
    }

    private static IStorageProvider? GetStorageProvider()
    {
        var win = GetMainWindow();
        return win?.StorageProvider;
    }

    /// <summary>New document. Core: reset editor state.</summary>
    public static void New()
    {
        AudioPlaybackService.Stop();
        CleanupLoadedTempFile();
        _loadedFilePath = null;
        _loadedFileIsTemp = false;
        _pendingSeekPositionSec = null;
        _hasUnsavedChanges = false;
        ClearEditHistory();
        _editorActionIs = string.Empty;
        _markers.Clear();
        SoundBrowserErrorLog.ErrorLogWrite("", "RecEditor: New document");
    }

    private static bool CheckEditorBusyForPlay(string action)
    {
        switch (_editorActionIs)
        {
            case "build waveform":
            case "display waveform":
            case "edit":
            case "saving":
            case "loading":
                return true;
            default:
                return false;
        }
    }

    private static bool CheckEditorBusyForRecord(string action)
    {
        switch (_editorActionIs)
        {
            case "build waveform":
            case "display waveform":
            case "edit":
            case "play":
            case "record":
            case "saving":
            case "loading":
                return true;
            default:
                return false;
        }
    }

    /// <summary>Import audio file. Core: CmdImport_Click, EditorLoadFile.</summary>
    public static async Task<(string? FilePath, string? Title, string? Error)> ImportAsync()
    {
        var provider = GetStorageProvider();
        if (provider == null)
            return (null, null, "No window available for file dialog.");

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
                    new FilePickerFileType("MP2") { Patterns = new[] { "*.mp2" } },
                    new FilePickerFileType("WAV") { Patterns = new[] { "*.wav" } },
                    FilePickerFileTypes.All
                }
            });

            if (files == null || files.Count == 0)
                return (null, null, null);

            var file = files[0];
            var path = file.Path.LocalPath;
            var title = Path.GetFileNameWithoutExtension(path);

            CleanupLoadedTempFile();
            _loadedFilePath = path;
            _loadedFileIsTemp = false;
            if (!Path.GetExtension(path).Equals(".wav", StringComparison.OrdinalIgnoreCase))
            {
                var sourceLen = GetFileLengthSeconds(path);
                if (sourceLen <= 0)
                    return (null, null, "Could not decode imported audio.");

                var workingWavPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_working_" + Guid.NewGuid().ToString("N") + ".wav");
                var (okWav, msgWav) = AudioEditService.ExtractSegment(path, 0, sourceLen, workingWavPath);
                if (!okWav)
                    return (null, null, "Could not convert imported audio to editable WAV: " + msgWav);

                _loadedFilePath = workingWavPath;
                _loadedFileIsTemp = true;
            }
            _pendingSeekPositionSec = null;
            _hasUnsavedChanges = false;
            ClearEditHistory();
            _markers.Clear();
            var loadedLen = GetFileLengthSeconds(_loadedFilePath);
            SetSelection(0, loadedLen); // full file as default selection

            // Load markers if .mrk exists (Core: EditorLoadFile)
            var markersPath = Path.ChangeExtension(path, ".mrk");
            if (File.Exists(markersPath))
            {
                try
                {
                    var text = await File.ReadAllTextAsync(markersPath);
                    foreach (var line in text.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        var s = line.Trim();
                        if (string.IsNullOrEmpty(s)) continue;
                        if (double.TryParse(s, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var sec))
                            _markers.Add(Math.Max(0, sec));
                        else if (ParseTime(s, out var sec2))
                            _markers.Add(sec2);
                    }
                    _markers.Sort();
                    SoundBrowserErrorLog.ErrorLogWrite("", $"RecEditor: Loaded {_markers.Count} markers from {markersPath}");
                }
                catch (Exception ex)
                {
                    SoundBrowserErrorLog.ErrorLogWrite("ERR", $"RecEditor Import markers: {ex.Message}");
                }
            }

            return (path, title, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"RecEditor Import: {ex.Message}");
            return (null, null, ex.Message);
        }
    }

    private static void CreateBackupForUndo()
    {
        PushCurrentStateToUndo(clearRedoHistory: true);
    }

    private static void PushCurrentStateToUndo(bool clearRedoHistory)
    {
        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return;
        try
        {
            var backupPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_undo_" + Guid.NewGuid().ToString("N") + Path.GetExtension(_loadedFilePath));
            File.Copy(_loadedFilePath, backupPath, overwrite: true);
            _undoBackupPaths.Add(backupPath);
            TrimHistory(_undoBackupPaths);
            if (clearRedoHistory)
                ClearRedoHistory();
        }
        catch (Exception ex) { SoundBrowserErrorLog.ErrorLogWrite("ERR", $"RecEditor backup: {ex.Message}"); }
    }

    private static void ClearUndoHistory()
    {
        foreach (var p in _undoBackupPaths)
        {
            try { File.Delete(p); } catch { }
        }
        _undoBackupPaths.Clear();
    }

    private static void ClearEditHistory()
    {
        ClearUndoHistory();
        ClearRedoHistory();
    }

    private static void PushCurrentStateToRedo()
    {
        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return;
        try
        {
            var backupPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_redo_" + Guid.NewGuid().ToString("N") + Path.GetExtension(_loadedFilePath));
            File.Copy(_loadedFilePath, backupPath, overwrite: true);
            _redoBackupPaths.Add(backupPath);
            TrimHistory(_redoBackupPaths);
        }
        catch (Exception ex) { SoundBrowserErrorLog.ErrorLogWrite("ERR", $"RecEditor redo backup: {ex.Message}"); }
    }

    private static void ClearRedoHistory()
    {
        foreach (var p in _redoBackupPaths)
        {
            try { File.Delete(p); } catch { }
        }
        _redoBackupPaths.Clear();
    }

    private static void TrimHistory(List<string> history)
    {
        while (history.Count > MaxUndoDepth)
        {
            var oldest = history[0];
            history.RemoveAt(0);
            try { File.Delete(oldest); } catch { }
        }
    }

    /// <summary>Cut selection: copy to clipboard then replace selection with silence.</summary>
    public static (bool Ok, string Message) Cut()
    {
        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return (false, "Import a file first.");
        var (start, end) = GetSelection();
        if (start >= end)
            return (false, "Set selection first (use Mark In / Mark Out or selection range).");
        var clipPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_clipboard.wav");
        var (okCopy, msgCopy) = AudioEditService.ExtractSegment(_loadedFilePath, start, end, clipPath);
        if (!okCopy) return (false, msgCopy);
        _clipboardPath = clipPath;
        CreateBackupForUndo();
        var (okSilence, msgSilence) = AudioEditService.ReplaceWithSilence(_loadedFilePath, start, end);
        if (!okSilence) return (false, "Cut copy succeeded but replace failed: " + msgSilence);
        _hasUnsavedChanges = true;
        ClearSelection();
        return (true, "Cut to clipboard. Use Undo to restore.");
    }

    /// <summary>Copy selection (or full file) to clipboard.</summary>
    public static (bool Ok, string Message) Copy()
    {
        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return (false, "Import a file first.");
        var (start, end) = GetSelection();
        var clipPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_clipboard.wav");
        if (start >= end)
        {
            var len = GetFileLengthSeconds(_loadedFilePath);
            if (len <= 0) return (false, "Could not get file length.");
            var (ok, msg) = AudioEditService.ExtractSegment(_loadedFilePath, 0, len, clipPath);
            if (!ok) return (false, msg);
            _clipboardPath = clipPath;
            return (true, "Copied full file to clipboard.");
        }
        var (okSeg, msgSeg) = AudioEditService.ExtractSegment(_loadedFilePath, start, end, clipPath);
        if (!okSeg) return (false, msgSeg);
        _clipboardPath = clipPath;
        return (true, "Copied selection to clipboard.");
    }

    /// <summary>Paste clipboard at current playhead position.</summary>
    public static (bool Ok, string Message) Paste()
    {
        if (string.IsNullOrEmpty(_clipboardPath) || !File.Exists(_clipboardPath))
            return (false, "Nothing to paste. Copy a selection first.");
        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return (false, "Import a file first.");
        var pos = AudioPlaybackService.IsPlaying || AudioPlaybackService.IsPaused
            ? AudioPlaybackService.GetPositionSeconds()
            : 0;
        CreateBackupForUndo();
        var (ok, msg) = AudioEditService.InsertAt(_loadedFilePath, pos, _clipboardPath);
        if (!ok) return (false, msg);
        _hasUnsavedChanges = true;
        return (true, "Pasted at position. Use Undo to restore.");
    }

    /// <summary>Undo last destructive edit (multi-level backup history).</summary>
    public static (bool Ok, string Message) Undo()
    {
        if (_undoBackupPaths.Count == 0)
            return (false, "Nothing to undo.");
        if (string.IsNullOrEmpty(_loadedFilePath))
            return (false, "No file loaded.");
        try
        {
            var backupPath = _undoBackupPaths[_undoBackupPaths.Count - 1];
            _undoBackupPaths.RemoveAt(_undoBackupPaths.Count - 1);
            if (!File.Exists(backupPath))
                return (false, "Undo backup is missing.");
            PushCurrentStateToRedo();
            File.Copy(backupPath, _loadedFilePath, overwrite: true);
            try { File.Delete(backupPath); } catch { }
            _hasUnsavedChanges = true;
            return (true, "Undo: previous state restored.");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"RecEditor Undo: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Redo last undone edit (multi-level redo history).</summary>
    public static (bool Ok, string Message) Redo()
    {
        if (_redoBackupPaths.Count == 0)
            return (false, "Nothing to redo.");
        if (string.IsNullOrEmpty(_loadedFilePath))
            return (false, "No file loaded.");
        try
        {
            var backupPath = _redoBackupPaths[_redoBackupPaths.Count - 1];
            _redoBackupPaths.RemoveAt(_redoBackupPaths.Count - 1);
            if (!File.Exists(backupPath))
                return (false, "Redo backup is missing.");
            PushCurrentStateToUndo(clearRedoHistory: false);
            File.Copy(backupPath, _loadedFilePath, overwrite: true);
            try { File.Delete(backupPath); } catch { }
            _hasUnsavedChanges = true;
            return (true, "Redo: state restored.");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"RecEditor Redo: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Save. Core: save current file; uses SaveFilePicker if new.</summary>
    public static async Task<(bool Ok, string Message)> SaveAsync(string? currentTitle)
    {
        var provider = GetStorageProvider();
        if (provider == null)
            return (false, "No window available for file dialog.");

        try
        {
            string path;
            if (!string.IsNullOrEmpty(_loadedFilePath) && File.Exists(_loadedFilePath) && !_loadedFileIsTemp)
            {
                path = _loadedFilePath;
                if (_markers.Count > 0)
                {
                    try
                    {
                        var mrkPath = Path.ChangeExtension(path, ".mrk");
                        var lines = _markers.ConvertAll(m => m.ToString(System.Globalization.CultureInfo.InvariantCulture));
                        await File.WriteAllLinesAsync(mrkPath, lines);
                    }
                    catch (Exception ex) { SoundBrowserErrorLog.ErrorLogWrite("ERR", $"RecEditor Save markers: {ex.Message}"); }
                }
                _hasUnsavedChanges = false;
                return (true, $"Saved: {Path.GetFileName(path)}");
            }

            var defaultName = string.IsNullOrEmpty(currentTitle) ? "recording" : currentTitle;
            var storageFile = await provider.SaveFilePickerAsync(new FilePickerSaveOptions
            {
                Title = I18nService.GetCaption("RecPanel.Save"),
                SuggestedFileName = defaultName + ".wav",
                DefaultExtension = "wav",
                FileTypeChoices = new[]
                {
                    new FilePickerFileType("WAV") { Patterns = new[] { "*.wav" } },
                    new FilePickerFileType("MP3") { Patterns = new[] { "*.mp3" } }
                }
            });

            if (storageFile == null)
                return (false, "Save cancelled.");

            path = storageFile.Path.LocalPath;
            if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
                return (false, "No audio to save. Import or record first.");

            var ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".mp3")
            {
                var (okMp3, msgMp3) = AudioEditService.ConvertToMp3(_loadedFilePath, path);
                if (!okMp3) return (false, msgMp3);
            }
            else
            {
                File.Copy(_loadedFilePath, path, overwrite: true);
            }
            if (_loadedFileIsTemp)
                CleanupLoadedTempFile();
            _loadedFilePath = path;
            _loadedFileIsTemp = false;
            _hasUnsavedChanges = false;
            // Save markers
            if (_markers.Count > 0)
            {
                try
                {
                    var mrkPath = Path.ChangeExtension(path, ".mrk");
                    var lines = _markers.ConvertAll(m => m.ToString(System.Globalization.CultureInfo.InvariantCulture));
                    await File.WriteAllLinesAsync(mrkPath, lines);
                }
                catch (Exception ex) { SoundBrowserErrorLog.ErrorLogWrite("ERR", $"RecEditor Save markers: {ex.Message}"); }
            }
            return (true, $"Saved: {Path.GetFileName(path)}");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"RecEditor Save: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Export. Core: export selection or full to new file.</summary>
    public static async Task<(bool Ok, string Message)> ExportAsync()
    {
        var provider = GetStorageProvider();
        if (provider == null)
            return (false, "No window available for file dialog.");

        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return (false, "Import a file first to export.");

        try
        {
            var storageFile = await provider.SaveFilePickerAsync(new FilePickerSaveOptions
            {
                Title = I18nService.GetCaption("RecPanel.Export"),
                SuggestedFileName = Path.GetFileName(_loadedFilePath),
                DefaultExtension = Path.GetExtension(_loadedFilePath).TrimStart('.'),
                FileTypeChoices = new[]
                {
                    new FilePickerFileType("WAV") { Patterns = new[] { "*.wav" } },
                    new FilePickerFileType("MP3") { Patterns = new[] { "*.mp3" } }
                }
            });

            if (storageFile == null)
                return (false, "Export cancelled.");

            var path = storageFile.Path.LocalPath;
            var ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext != ".wav" && ext != ".mp3")
                return (false, "Export supports .wav or .mp3.");
            var (start, end) = GetSelection();
            if (start < end)
            {
                if (ext == ".wav")
                {
                    var (okSel, msgSel) = AudioEditService.ExtractSegment(_loadedFilePath, start, end, path);
                    if (!okSel) return (false, msgSel);
                    return (true, $"Exported selection: {Path.GetFileName(path)}");
                }

                var tempSelectionWavPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_export_sel_" + Guid.NewGuid().ToString("N") + ".wav");
                try
                {
                    var (okSel, msgSel) = AudioEditService.ExtractSegment(_loadedFilePath, start, end, tempSelectionWavPath);
                    if (!okSel) return (false, msgSel);

                    var (okMp3, msgMp3) = AudioEditService.ConvertToMp3(tempSelectionWavPath, path);
                    if (!okMp3) return (false, msgMp3);
                    return (true, $"Exported MP3 selection: {Path.GetFileName(path)}");
                }
                finally
                {
                    try { if (File.Exists(tempSelectionWavPath)) File.Delete(tempSelectionWavPath); } catch { }
                }
            }

            if (ext == ".wav")
            {
                File.Copy(_loadedFilePath, path, overwrite: true);
                return (true, $"Exported: {Path.GetFileName(path)}");
            }

            var (okConvert, msgConvert) = AudioEditService.ConvertToMp3(_loadedFilePath, path);
            if (!okConvert) return (false, msgConvert);
            return (true, $"Exported MP3: {Path.GetFileName(path)}");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"RecEditor Export: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Save selection to new file (or full file if no selection).</summary>
    public static async Task<(bool Ok, string Message)> SaveSelectionToNewAsync()
    {
        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return (false, "Import a file first to export.");
        var (start, end) = GetSelection();
        if (start >= end)
            return await ExportAsync();

        var provider = GetStorageProvider();
        if (provider == null)
            return (false, "No window available for file dialog.");
        try
        {
            var storageFile = await provider.SaveFilePickerAsync(new FilePickerSaveOptions
            {
                Title = I18nService.GetCaption("RecPanel.Export"),
                SuggestedFileName = Path.GetFileNameWithoutExtension(_loadedFilePath) + "_selection.wav",
                DefaultExtension = "wav",
                FileTypeChoices = new[] { new FilePickerFileType("WAV") { Patterns = new[] { "*.wav" } } }
            });
            if (storageFile == null)
                return (false, "Export cancelled.");
            var path = storageFile.Path.LocalPath;
            var (ok, msg) = AudioEditService.ExtractSegment(_loadedFilePath, start, end, path);
            return (ok, ok ? $"Exported selection to {Path.GetFileName(path)}" : msg);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"RecEditor SaveSelectionToNew: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Zoom in. Handled in ViewModel (ZoomLevel).</summary>
    public static (bool Ok, string Message) ZoomIn() => (true, "Zoom in.");

    /// <summary>Zoom out. Handled in ViewModel.</summary>
    public static (bool Ok, string Message) ZoomOut() => (true, "Zoom out.");

    /// <summary>Zoom to fit. Handled in ViewModel.</summary>
    public static (bool Ok, string Message) ZoomTo() => (true, "Zoom to selection.");

    /// <summary>Clear selection.</summary>
    public static (bool Ok, string Message) Clear()
    {
        ClearSelection();
        return (true, "Selection cleared.");
    }

    /// <summary>Clear all = New document.</summary>
    public static (bool Ok, string Message) ClearAll()
    {
        New();
        return (true, "Cleared. New document.");
    }

    /// <summary>Close selection = clear selection.</summary>
    public static (bool Ok, string Message) CloseSelection()
    {
        ClearSelection();
        return (true, "Selection closed.");
    }

    /// <summary>Zoom to all. Handled in ViewModel.</summary>
    public static (bool Ok, string Message) ToAll() => (true, "Zoom to all.");

    /// <summary>View all. Handled in ViewModel.</summary>
    public static (bool Ok, string Message) All() => (true, "View all.");

    // --- Playback controls (Core: CommandPlay, CommandStop, CommandPause, CommandStartRec, commandGotoStart, commandGoToEnd, btnRewind, btnForward, btnInsertCuePoint) ---

    /// <summary>Play from start. Core: CommandPlay_Click, playSoundInRange(0,-1).</summary>
    public static (bool Ok, string Message) Play()
    {
        if (CheckEditorBusyForPlay("play"))
            return (false, "Can't play during waveform build/edit/save/load.");
        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return (false, "Import a file first to play.");
        var fromStart = _editorActionIs != "play" && _editorActionIs != "playback paused";
        var (ok, msg) = AudioPlaybackService.Play(_loadedFilePath, fromStart);
        if (!ok) return (false, msg);
        if (_pendingSeekPositionSec.HasValue)
        {
            AudioPlaybackService.Seek(_pendingSeekPositionSec.Value);
            _pendingSeekPositionSec = null;
        }
        _editorActionIs = "play";
        SoundBrowserErrorLog.ErrorLogWrite("", "RecEditor: Play");
        return (true, "Playing.");
    }

    /// <summary>Stop play or record. Core: CommandStop_Click.</summary>
    public static (bool Ok, string Message) Stop()
    {
        if (_editorActionIs is "record" or "record paused")
        {
            var (ok, pathOrError) = AudioRecordingService.StopRecording();
            _editorActionIs = "stop";
            if (ok && !string.IsNullOrEmpty(pathOrError) && File.Exists(pathOrError))
            {
                if (!string.IsNullOrEmpty(_continueAppendPath) && File.Exists(_continueAppendPath))
                {
                    var (appendOk, appendMsg) = AudioEditService.AppendWav(_continueAppendPath, pathOrError);
                    try { File.Delete(pathOrError); } catch { }
                    _continueAppendPath = null;
                    if (appendOk)
                {
                    _hasUnsavedChanges = true;
                        return (true, $"Recording appended to {Path.GetFileName(_loadedFilePath)}.");
                }
                    return (false, "Append failed: " + appendMsg);
                }
                _loadedFilePath = pathOrError;
            _hasUnsavedChanges = true;
                return (true, $"Recording saved: {Path.GetFileName(pathOrError)}");
            }
            _continueAppendPath = null;
            if (!ok)
                return (false, pathOrError);
        }
        if (_editorActionIs is "play" or "playback paused")
        {
            AudioPlaybackService.Stop();
            _editorActionIs = "stop";
            SoundBrowserErrorLog.ErrorLogWrite("", "RecEditor: Stop play");
        }
        _editorActionIs = "stop";
        _pendingSeekPositionSec = null;
        return (true, "Stopped.");
    }

    /// <summary>Pause/Resume. Core: CommandPause_Click.</summary>
    public static (bool Ok, string Message) Pause()
    {
        switch (_editorActionIs)
        {
            case "record":
                if (AudioRecordingService.PauseRecording())
                {
                    _editorActionIs = "record paused";
                    return (true, "Recording paused.");
                }
                return (false, "Could not pause recording.");
            case "play":
                if (AudioPlaybackService.Pause())
                {
                    _editorActionIs = "playback paused";
                    return (true, "Playback paused.");
                }
                return (false, "Could not pause playback.");
            case "record paused":
                if (AudioRecordingService.ResumeRecording())
                {
                    _editorActionIs = "record";
                    return (true, "Recording resumed.");
                }
                return (false, "Could not resume recording.");
            case "playback paused":
                if (AudioPlaybackService.Resume())
                {
                    _editorActionIs = "play";
                    return (true, "Playback resumed.");
                }
                return (false, "Could not resume playback.");
            default:
                return (false, "Nothing to pause. Play or record first.");
        }
    }

    /// <summary>Start recording. Core: CommandStartRec_Click, startRecording.</summary>
    public static (bool Ok, string Message) StartRecord()
    {
        if (CheckEditorBusyForRecord("record"))
            return (false, "Can't record during waveform build/edit/play/save/load.");
        _pendingSeekPositionSec = null;
        var (ok, pathOrError) = AudioRecordingService.StartRecording();
        if (ok)
        {
            _editorActionIs = "record";
            return (true, "Recording from microphone...");
        }
        return (false, pathOrError);
    }

    /// <summary>Skip to start. Core: commandGotoStart_Click.</summary>
    public static (bool Ok, string Message) SkipToStart()
    {
        if (AudioPlaybackService.IsPlaying || AudioPlaybackService.IsPaused)
        {
            AudioPlaybackService.Seek(0);
            return (true, "Position: start.");
        }
        _pendingSeekPositionSec = 0;
        _editorActionIs = "stop";
        return (true, "Position: start.");
    }

    /// <summary>Skip to end. Core: commandGoToEnd_Click.</summary>
    public static (bool Ok, string Message) SkipToEnd()
    {
        var len = GetFileLengthSeconds(_loadedFilePath);
        if (len > 0 && (AudioPlaybackService.IsPlaying || AudioPlaybackService.IsPaused))
        {
            AudioPlaybackService.Seek(len);
            return (true, "Position: end.");
        }
        if (len > 0)
            _pendingSeekPositionSec = len;
        _editorActionIs = "stop";
        return (true, "Position: end.");
    }

    /// <summary>Rewind. Core: btnRewind (seek backward).</summary>
    public static (bool Ok, string Message) Rewind()
    {
        if (AudioPlaybackService.IsPlaying || AudioPlaybackService.IsPaused)
        {
            AudioPlaybackService.SeekBackward(5);
            return (true, "Rewind 5 sec.");
        }
        return (true, "Rewind (no playback).");
    }

    /// <summary>Fast forward. Core: btnForward (seek forward).</summary>
    public static (bool Ok, string Message) FastForward()
    {
        if (AudioPlaybackService.IsPlaying || AudioPlaybackService.IsPaused)
        {
            AudioPlaybackService.SeekForward(5);
            return (true, "Fast forward 5 sec.");
        }
        return (true, "Fast forward (no playback).");
    }

    /// <summary>Insert cue/marker at current position. Core: btnInsertCuePoint_Click.</summary>
    public static (bool Ok, string Message) InsertCuePoint()
    {
        if (string.IsNullOrEmpty(_loadedFilePath))
            return (false, "Import a file first.");
        var pos = AudioPlaybackService.IsPlaying || AudioPlaybackService.IsPaused
            ? AudioPlaybackService.GetPositionSeconds()
            : 0;
        _markers.Add(pos);
        _markers.Sort();
        SoundBrowserErrorLog.ErrorLogWrite("", $"RecEditor: Insert cue at {pos:F2}s");
        return (true, $"Cue point added at {AudioPlaybackService.FormatTime(pos)}. Save to persist.");
    }

    /// <summary>Remove marker at index. Returns (ok, message).</summary>
    public static (bool Ok, string Message) RemoveMarker(int index)
    {
        if (index < 0 || index >= _markers.Count)
            return (false, "Invalid marker.");
        _markers.RemoveAt(index);
        return (true, "Marker removed.");
    }

    /// <summary>Seek playhead to marker position. If playing, seeks; otherwise sets position for next play.</summary>
    public static (bool Ok, string Message) SeekToMarker(int index)
    {
        if (index < 0 || index >= _markers.Count)
            return (false, "Invalid marker.");
        var sec = _markers[index];
        if (AudioPlaybackService.IsPlaying || AudioPlaybackService.IsPaused)
            AudioPlaybackService.Seek(sec);
        else
            _pendingSeekPositionSec = sec;
        return (true, $"Position: {AudioPlaybackService.FormatTime(sec)}");
    }

    /// <summary>Apply volume (gain) to selection. Gain is multiplier (e.g. 1.5 = +50%).</summary>
    public static (bool Ok, string Message) ApplyVolumeToSelection(double gain)
    {
        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return (false, "Import a file first.");
        var (start, end) = GetSelection();
        if (start >= end)
        {
            start = 0;
            end = GetFileLengthSeconds(_loadedFilePath);
        }
        if (end <= start)
            return (false, "No audio to process.");
        CreateBackupForUndo();
        var result = AudioEditService.ApplyGain(_loadedFilePath, start, end, gain);
        if (result.Ok) _hasUnsavedChanges = true;
        return result;
    }

    /// <summary>Insert silence of durationMs at selection start (or 0 if no selection).</summary>
    public static (bool Ok, string Message) InsertSilence(int durationMs)
    {
        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return (false, "Import a file first.");
        var (start, _) = GetSelection();
        var posSec = start;
        CreateBackupForUndo();
        var result = AudioEditService.InsertSilence(_loadedFilePath, posSec, durationMs);
        if (result.Ok) _hasUnsavedChanges = true;
        return result;
    }

    /// <summary>Trim silence: remove regions below volume (1-100) with length &gt;= minLengthMs.</summary>
    public static (bool Ok, string Message) TrimSilence(int volumeThreshold, int minLengthMs)
    {
        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return (false, "Import a file first.");
        CreateBackupForUndo();
        var result = AudioEditService.TrimSilence(_loadedFilePath, volumeThreshold, minLengthMs);
        if (result.Ok) _hasUnsavedChanges = true;
        return result;
    }

    /// <summary>Replace selection with silence.</summary>
    public static (bool Ok, string Message) ReplaceSelectionWithSilence()
    {
        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return (false, "Import a file first.");
        var (start, end) = GetSelection();
        if (start >= end)
            return (false, "Set selection first.");
        CreateBackupForUndo();
        var result = AudioEditService.ReplaceWithSilence(_loadedFilePath, start, end);
        if (result.Ok) _hasUnsavedChanges = true;
        return result;
    }

    /// <summary>Normalize selection (or full file) to peak 1.0.</summary>
    public static (bool Ok, string Message) NormalizeSelection()
    {
        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return (false, "Import a file first.");
        var (start, end) = GetSelection();
        var len = GetFileLengthSeconds(_loadedFilePath);
        if (start >= end) { start = 0; end = len; }
        if (end <= start)
            return (false, "No audio to normalize.");
        var peak = AudioEditService.GetPeakInSegment(_loadedFilePath, start, end);
        if (peak <= 0 || peak >= 1)
            return (true, "Already normalized or no signal.");
        var gain = 1.0 / peak;
        CreateBackupForUndo();
        var result = AudioEditService.ApplyGain(_loadedFilePath, start, end, gain);
        if (result.Ok) _hasUnsavedChanges = true;
        return result;
    }

    /// <summary>Apply 10-band EQ to selection, or full file if selection is empty.</summary>
    public static (bool Ok, string Message) ApplyEq10Band(IReadOnlyList<double> bandValues)
    {
        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return (false, "Import a file first.");
        if (bandValues == null || bandValues.Count != 10)
            return (false, "EQ requires 10 bands.");

        var (start, end) = GetSelection();
        if (start >= end)
        {
            start = 0;
            end = GetFileLengthSeconds(_loadedFilePath);
        }
        if (end <= start)
            return (false, "No audio to process.");

        CreateBackupForUndo();
        var result = AudioEditService.ApplyEq10Band(_loadedFilePath, start, end, bandValues);
        if (result.Ok) _hasUnsavedChanges = true;
        return result;
    }

    /// <summary>Apply tempo to selection, or full file if selection is empty. tempoMultiplier: 0.5..2.0.</summary>
    public static (bool Ok, string Message) ApplyTempoToSelection(float tempoMultiplier)
    {
        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return (false, "Import a file first.");

        var tempo = Math.Clamp(tempoMultiplier, 0.5f, 2f);
        if (Math.Abs(tempo - 1f) < 0.001f)
            return (true, "Tempo unchanged (100%).");

        var (start, end) = GetSelection();
        if (start >= end)
        {
            start = 0;
            end = GetFileLengthSeconds(_loadedFilePath);
        }
        if (end <= start)
            return (false, "No audio to process.");

        CreateBackupForUndo();
        var result = AudioEditService.ApplyTempo(_loadedFilePath, start, end, tempo);
        if (result.Ok) _hasUnsavedChanges = true;
        return result;
    }

    /// <summary>Continue recording: append to current file. Records to temp then appends. WAV only.</summary>
    public static async Task<(bool Ok, string Message)> ContinueRecordingAsync()
    {
        if (string.IsNullOrEmpty(_loadedFilePath) || !File.Exists(_loadedFilePath))
            return (false, "Import or record a file first to append.");
        if (Path.GetExtension(_loadedFilePath).Equals(".wav", StringComparison.OrdinalIgnoreCase) == false)
            return (false, "Continue recording only supports WAV. Export as WAV first.");
        if (CheckEditorBusyForRecord("continue"))
            return (false, "Can't record during play/edit.");
        // Start recording; on stop we'll append. We need to run recording synchronously or have a callback.
        _continueAppendPath = _loadedFilePath;
        var (ok, pathOrError) = AudioRecordingService.StartRecording();
        if (!ok)
        {
            _continueAppendPath = null;
            return (false, pathOrError);
        }
        _editorActionIs = "record";
        return (true, "Recording... Stop to append to current file.");
    }

    private static bool ParseTime(string s, out double seconds)
    {
        seconds = 0;
        var parts = s.Split(':');
        if (parts.Length == 2 && int.TryParse(parts[0], out var m) && double.TryParse(parts[1], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var sec))
        {
            seconds = m * 60 + sec;
            return true;
        }
        return false;
    }

    private static void CleanupLoadedTempFile()
    {
        if (!_loadedFileIsTemp || string.IsNullOrEmpty(_loadedFilePath))
            return;
        try
        {
            if (File.Exists(_loadedFilePath))
                File.Delete(_loadedFilePath);
        }
        catch
        {
            // Ignore cleanup failures for temp working files.
        }
    }
}
