using System;
using System.Collections.Generic;
using System.IO;
using ManagedBass;
using ManagedBass.Fx;
using NAudio.MediaFoundation;
using NAudio.Wave;

namespace Surfer.Services;

/// <summary>
/// Audio segment editing for Rec panel: extract, replace with silence, insert, apply gain.
/// Uses BASS decode; output is WAV (16-bit PCM). Input can be WAV/MP3/MP2.
/// </summary>
public static class AudioEditService
{
    private const int SampleRate = 44100;
    private const int Channels = 2;
    private const int BitsPerSample = 16;

    private static bool EnsureBass()
    {
        return BassDeviceService.EnsureInitialized();
    }

    /// <summary>Extract segment [startSec, endSec] to a new WAV file. Returns (ok, message).</summary>
    public static (bool Ok, string Message) ExtractSegment(string sourcePath, double startSec, double endSec, string destPath)
    {
        if (string.IsNullOrEmpty(sourcePath) || !File.Exists(sourcePath))
            return (false, "Source file not found.");
        if (!EnsureBass())
            return (false, "Could not initialize audio.");
        if (startSec < 0 || endSec <= startSec)
            return (false, "Invalid selection range.");

        int handle = 0;
        try
        {
            handle = Bass.CreateStream(sourcePath, 0, 0, BassFlags.Decode);
            if (handle == 0)
                return (false, $"Could not open: {Bass.LastError}");

            if (!Bass.ChannelGetInfo(handle, out var info))
                return (false, "Could not get stream info.");

            var ch = Math.Max(1, info.Channels);
            var bytesPerSec = (int)(info.Frequency * ch * 2); // 16-bit
            var startByte = (long)(startSec * bytesPerSec);
            var lengthSec = endSec - startSec;
            var lengthBytes = (int)(lengthSec * bytesPerSec);

            if (!Bass.ChannelSetPosition(handle, startByte, PositionFlags.Bytes))
                return (false, "Could not seek to selection start.");

            var buffer = new byte[Math.Min(65536, lengthBytes)];
            using var fs = new FileStream(destPath, FileMode.Create, FileAccess.Write, FileShare.None);
            WriteWavHeader(fs, lengthBytes, (int)info.Frequency, (short)info.Channels);
            var remaining = lengthBytes;
            while (remaining > 0)
            {
                var toRead = Math.Min(buffer.Length, remaining);
                var read = Bass.ChannelGetData(handle, buffer, toRead);
                if (read <= 0) break;
                fs.Write(buffer, 0, read);
                remaining -= read;
            }

            return (true, $"Extracted {lengthSec:F1}s to {Path.GetFileName(destPath)}");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioEditService ExtractSegment: {ex.Message}");
            return (false, ex.Message);
        }
        finally
        {
            if (handle != 0) Bass.StreamFree(handle);
        }
    }

    /// <summary>Insert silence of durationMs milliseconds at positionSec. Overwrites file. Returns (ok, message).</summary>
    public static (bool Ok, string Message) InsertSilence(string sourcePath, double positionSec, int durationMs)
    {
        if (string.IsNullOrEmpty(sourcePath) || !File.Exists(sourcePath))
            return (false, "File not found.");
        if (!EnsureBass())
            return (false, "Could not initialize audio.");
        if (durationMs <= 0 || durationMs > 3600000)
            return (false, "Duration must be 1–3600000 ms.");

        int handle = 0;
        try
        {
            handle = Bass.CreateStream(sourcePath, 0, 0, BassFlags.Decode);
            if (handle == 0)
                return (false, $"Could not open: {Bass.LastError}");
            if (!Bass.ChannelGetInfo(handle, out var info))
                return (false, "Could not get stream info.");

            var ch = Math.Max(1, info.Channels);
            var freq = (int)info.Frequency;
            var bytesPerSample = ch * 2;
            var silenceBytes = (int)((durationMs / 1000.0) * freq * bytesPerSample) * 2 / 2;
            if (silenceBytes <= 0)
                return (false, "Invalid duration.");

            var totalLen = Bass.ChannelGetLength(handle, PositionFlags.Bytes);
            if (totalLen <= 0)
                return (false, "Could not get length.");
            var totalBytes = (int)totalLen;
            var posBytes = (int)(positionSec * freq * bytesPerSample) * 2 / 2;
            posBytes = Math.Max(0, Math.Min(posBytes, totalBytes));

            var before = new byte[posBytes];
            var beforeRead = posBytes > 0 ? Bass.ChannelGetData(handle, before, posBytes) : 0;
            Bass.ChannelSetPosition(handle, posBytes, PositionFlags.Bytes);
            var afterLen = totalBytes - posBytes;
            var after = afterLen > 0 ? new byte[afterLen] : Array.Empty<byte>();
            var afterRead = afterLen > 0 ? Bass.ChannelGetData(handle, after, afterLen) : 0;

            var silence = new byte[silenceBytes];
            var total = (beforeRead > 0 ? beforeRead : 0) + silenceBytes + (afterRead > 0 ? afterRead : 0);
            var tempPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_insert_silence_" + Guid.NewGuid().ToString("N") + ".wav");
            using (var fs = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                WriteWavHeader(fs, total, freq, (short)ch);
                if (beforeRead > 0) fs.Write(before, 0, beforeRead);
                fs.Write(silence, 0, silenceBytes);
                if (afterRead > 0) fs.Write(after, 0, afterRead);
            }
            File.Copy(tempPath, sourcePath, overwrite: true);
            try { File.Delete(tempPath); } catch { }
            return (true, $"Inserted {durationMs} ms silence.");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioEditService InsertSilence: {ex.Message}");
            return (false, ex.Message);
        }
        finally
        {
            if (handle != 0) Bass.StreamFree(handle);
        }
    }

    /// <summary>Replace segment [startSec, endSec] with silence. Overwrites file with new WAV. Returns (ok, message).</summary>
    public static (bool Ok, string Message) ReplaceWithSilence(string sourcePath, double startSec, double endSec)
    {
        if (string.IsNullOrEmpty(sourcePath) || !File.Exists(sourcePath))
            return (false, "File not found.");
        if (!EnsureBass())
            return (false, "Could not initialize audio.");

        int handle = 0;
        try
        {
            handle = Bass.CreateStream(sourcePath, 0, 0, BassFlags.Decode);
            if (handle == 0)
                return (false, $"Could not open: {Bass.LastError}");
            if (!Bass.ChannelGetInfo(handle, out var info))
                return (false, "Could not get stream info.");

            var len = Bass.ChannelGetLength(handle, PositionFlags.Bytes);
            if (len <= 0)
                return (false, "Could not get length.");
            var totalBytes = (int)len;
            var ch = Math.Max(1, info.Channels);
            var freq = (int)info.Frequency;
            var bytesPerSample = ch * 2;
            var startByte = (int)(startSec * freq * bytesPerSample) * 2 / 2;
            var endByte = (int)(endSec * freq * bytesPerSample) * 2 / 2;
            startByte = Math.Max(0, Math.Min(startByte, totalBytes));
            endByte = Math.Max(startByte, Math.Min(endByte, totalBytes));

            var buffer = new byte[totalBytes];
            var chunk = new byte[65536];
            var offset = 0;
            while (offset < totalBytes)
            {
                var r = Bass.ChannelGetData(handle, chunk, Math.Min(chunk.Length, totalBytes - offset));
                if (r <= 0) break;
                Array.Copy(chunk, 0, buffer, offset, r);
                offset += r;
            }
            var read = offset;
            if (read <= 0)
                return (false, "Could not read audio.");
            for (var i = startByte; i < endByte && i < read; i++)
                buffer[i] = 0;

            var tempPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_edit_" + Guid.NewGuid().ToString("N") + ".wav");
            using (var fs = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                WriteWavHeader(fs, read, freq, (short)ch);
                fs.Write(buffer, 0, read);
            }
            File.Copy(tempPath, sourcePath, overwrite: true);
            try { File.Delete(tempPath); } catch { }
            return (true, "Selection replaced with silence.");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioEditService ReplaceWithSilence: {ex.Message}");
            return (false, ex.Message);
        }
        finally
        {
            if (handle != 0) Bass.StreamFree(handle);
        }
    }

    /// <summary>Insert clipboard audio at positionSec. Current file is replaced. Returns (ok, message).</summary>
    public static (bool Ok, string Message) InsertAt(string currentPath, double positionSec, string insertPath)
    {
        if (string.IsNullOrEmpty(currentPath) || !File.Exists(currentPath) || string.IsNullOrEmpty(insertPath) || !File.Exists(insertPath))
            return (false, "File not found.");
        if (!EnsureBass())
            return (false, "Could not initialize audio.");

        int curHandle = 0, insHandle = 0;
        try
        {
            curHandle = Bass.CreateStream(currentPath, 0, 0, BassFlags.Decode);
            insHandle = Bass.CreateStream(insertPath, 0, 0, BassFlags.Decode);
            if (curHandle == 0 || insHandle == 0)
                return (false, "Could not open stream.");

            if (!Bass.ChannelGetInfo(curHandle, out var curInfo) || !Bass.ChannelGetInfo(insHandle, out var insInfo))
                return (false, "Could not get stream info.");
            var freq = (int)curInfo.Frequency;
            var ch = Math.Max(1, curInfo.Channels);

            var curLen = Bass.ChannelGetLength(curHandle, PositionFlags.Bytes);
            var insLen = Bass.ChannelGetLength(insHandle, PositionFlags.Bytes);
            if (curLen <= 0 || insLen <= 0)
                return (false, "Could not get length.");

            var bytesPerSample = ch * 2;
            var posBytes = (int)(positionSec * freq * bytesPerSample) * 2 / 2;
            posBytes = Math.Max(0, Math.Min(posBytes, (int)curLen));

            var before = new byte[posBytes];
            var beforeRead = posBytes > 0 ? Bass.ChannelGetData(curHandle, before, posBytes) : 0;
            Bass.ChannelSetPosition(curHandle, posBytes, PositionFlags.Bytes);
            var afterLen = (int)curLen - posBytes;
            var after = afterLen > 0 ? new byte[afterLen] : Array.Empty<byte>();
            var afterRead = afterLen > 0 ? Bass.ChannelGetData(curHandle, after, afterLen) : 0;

            var insertData = new byte[(int)insLen];
            var insertRead = Bass.ChannelGetData(insHandle, insertData, (int)insLen);

            var totalLen = (beforeRead > 0 ? beforeRead : 0) + (insertRead > 0 ? insertRead : 0) + (afterRead > 0 ? afterRead : 0);
            var tempPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_paste_" + Guid.NewGuid().ToString("N") + ".wav");
            using (var fs = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                WriteWavHeader(fs, totalLen, freq, (short)ch);
                if (beforeRead > 0) fs.Write(before, 0, beforeRead);
                if (insertRead > 0) fs.Write(insertData, 0, insertRead);
                if (afterRead > 0) fs.Write(after, 0, afterRead);
            }
            File.Copy(tempPath, currentPath, overwrite: true);
            try { File.Delete(tempPath); } catch { }
            return (true, "Pasted at position.");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioEditService InsertAt: {ex.Message}");
            return (false, ex.Message);
        }
        finally
        {
            if (curHandle != 0) Bass.StreamFree(curHandle);
            if (insHandle != 0) Bass.StreamFree(insHandle);
        }
    }

    /// <summary>Apply gain (multiplier) to segment [startSec, endSec]. Overwrites file. Returns (ok, message).</summary>
    public static (bool Ok, string Message) ApplyGain(string sourcePath, double startSec, double endSec, double gain)
    {
        if (string.IsNullOrEmpty(sourcePath) || !File.Exists(sourcePath))
            return (false, "File not found.");
        if (!EnsureBass())
            return (false, "Could not initialize audio.");

        int handle = 0;
        try
        {
            handle = Bass.CreateStream(sourcePath, 0, 0, BassFlags.Decode);
            if (handle == 0)
                return (false, $"Could not open: {Bass.LastError}");
            if (!Bass.ChannelGetInfo(handle, out var info))
                return (false, "Could not get stream info.");

            var len = Bass.ChannelGetLength(handle, PositionFlags.Bytes);
            if (len <= 0) return (false, "Could not get length.");
            var totalBytes = (int)len;
            var ch = Math.Max(1, info.Channels);
            var freq = (int)info.Frequency;
            var bytesPerSample = ch * 2;
            var startByte = (int)(startSec * freq * bytesPerSample) * 2 / 2;
            var endByte = (int)(endSec * freq * bytesPerSample) * 2 / 2;
            startByte = Math.Max(0, Math.Min(startByte, totalBytes));
            endByte = Math.Max(startByte, Math.Min(endByte, totalBytes));

            var buffer = new short[totalBytes / 2];
            var read = Bass.ChannelGetData(handle, buffer, totalBytes);
            if (read <= 0) return (false, "Could not read audio.");
            var count = read / 2;
            var startIdx = startByte / 2;
            var endIdx = endByte / 2;
            for (var i = startIdx; i < endIdx && i < count; i++)
            {
                var v = (int)(buffer[i] * gain);
                buffer[i] = (short)Math.Clamp(v, short.MinValue, short.MaxValue);
            }

            var tempPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_gain_" + Guid.NewGuid().ToString("N") + ".wav");
            using (var fs = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                WriteWavHeader(fs, read, freq, (short)ch);
                var bytes = new byte[read];
                Buffer.BlockCopy(buffer, 0, bytes, 0, read);
                fs.Write(bytes, 0, read);
            }
            File.Copy(tempPath, sourcePath, overwrite: true);
            try { File.Delete(tempPath); } catch { }
            return (true, "Gain applied.");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioEditService ApplyGain: {ex.Message}");
            return (false, ex.Message);
        }
        finally
        {
            if (handle != 0) Bass.StreamFree(handle);
        }
    }

    /// <summary>Append second WAV file to first. First file is overwritten with combined content. Same format required.</summary>
    public static (bool Ok, string Message) AppendWav(string pathFirst, string pathSecond)
    {
        if (string.IsNullOrEmpty(pathFirst) || !File.Exists(pathFirst) || string.IsNullOrEmpty(pathSecond) || !File.Exists(pathSecond))
            return (false, "File not found.");
        if (!EnsureBass())
            return (false, "Could not initialize audio.");
        int h1 = 0, h2 = 0;
        try
        {
            h1 = Bass.CreateStream(pathFirst, 0, 0, BassFlags.Decode);
            h2 = Bass.CreateStream(pathSecond, 0, 0, BassFlags.Decode);
            if (h1 == 0 || h2 == 0)
                return (false, "Could not open stream.");
            if (!Bass.ChannelGetInfo(h1, out var info1) || !Bass.ChannelGetInfo(h2, out var info2))
                return (false, "Could not get stream info.");
            if (info1.Frequency != info2.Frequency || info1.Channels != info2.Channels)
                return (false, "Format mismatch (sample rate or channels).");
            var len1 = Bass.ChannelGetLength(h1, PositionFlags.Bytes);
            var len2 = Bass.ChannelGetLength(h2, PositionFlags.Bytes);
            if (len1 <= 0 || len2 <= 0)
                return (false, "Could not get length.");
            var buf1 = new byte[(int)len1];
            var buf2 = new byte[(int)len2];
            var r1 = Bass.ChannelGetData(h1, buf1, (int)len1);
            var r2 = Bass.ChannelGetData(h2, buf2, (int)len2);
            if (r1 <= 0 || r2 <= 0)
                return (false, "Could not read audio.");
            var total = r1 + r2;
            var tempPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_append_" + Guid.NewGuid().ToString("N") + ".wav");
            using (var fs = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                WriteWavHeader(fs, total, (int)info1.Frequency, (short)info1.Channels);
                fs.Write(buf1, 0, r1);
                fs.Write(buf2, 0, r2);
            }
            File.Copy(tempPath, pathFirst, overwrite: true);
            try { File.Delete(tempPath); } catch { }
            return (true, "Appended.");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioEditService AppendWav: {ex.Message}");
            return (false, ex.Message);
        }
        finally
        {
            if (h1 != 0) Bass.StreamFree(h1);
            if (h2 != 0) Bass.StreamFree(h2);
        }
    }

    /// <summary>Trim silence: remove regions below volume threshold (1-100) with length &gt;= minLengthMs. Returns (ok, message).</summary>
    public static (bool Ok, string Message) TrimSilence(string sourcePath, int volumeThreshold, int minLengthMs)
    {
        if (string.IsNullOrEmpty(sourcePath) || !File.Exists(sourcePath))
            return (false, "File not found.");
        if (!EnsureBass())
            return (false, "Could not initialize audio.");
        volumeThreshold = Math.Clamp(volumeThreshold, 1, 100);
        minLengthMs = Math.Max(0, minLengthMs);

        int handle = 0;
        try
        {
            handle = Bass.CreateStream(sourcePath, 0, 0, BassFlags.Decode);
            if (handle == 0)
                return (false, $"Could not open: {Bass.LastError}");
            if (!Bass.ChannelGetInfo(handle, out var info))
                return (false, "Could not get stream info.");

            var ch = Math.Max(1, info.Channels);
            var freq = (int)info.Frequency;
            var threshold = volumeThreshold / 100.0;
            var minSamples = (int)((minLengthMs / 1000.0) * freq) * ch;

            var len = Bass.ChannelGetLength(handle, PositionFlags.Bytes);
            if (len <= 0)
                return (false, "Could not get length.");
            var buffer = new short[(int)len / 2];
            var read = Bass.ChannelGetData(handle, buffer, (int)len);
            if (read <= 0)
                return (false, "Could not read audio.");
            var count = read / 2;

            var keepRanges = new List<(int Start, int End)>();
            var i = 0;
            while (i < count)
            {
                var peak = 0.0;
                while (i < count)
                {
                    var v = Math.Abs(buffer[i] / 32768.0);
                    if (v > peak) peak = v;
                    if (v > threshold) break;
                    i++;
                }
                if (i >= count) break;
                var audStart = i;
                while (i < count)
                {
                    var v = Math.Abs(buffer[i] / 32768.0);
                    if (v <= threshold)
                    {
                        var gapStart = i;
                        var gapPeak = 0.0;
                        while (i < count)
                        {
                            var v2 = Math.Abs(buffer[i] / 32768.0);
                            if (v2 > gapPeak) gapPeak = v2;
                            if (v2 > threshold) break;
                            i++;
                        }
                        var gapLen = i - gapStart;
                        if (gapPeak <= threshold && gapLen >= minSamples)
                        {
                            keepRanges.Add((audStart, gapStart));
                            break;
                        }
                        continue;
                    }
                    i++;
                }
                if (i >= count)
                    keepRanges.Add((audStart, count));
            }

            var outBuffer = new List<short>();
            foreach (var range in keepRanges)
            {
                for (var j = range.Start; j < range.End && j < count; j++)
                    outBuffer.Add(buffer[j]);
            }
            if (outBuffer.Count == 0)
                return (false, "All audio would be removed.");

            var outBytes = outBuffer.Count * 2;
            var tempPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_trim_" + Guid.NewGuid().ToString("N") + ".wav");
            using (var fs = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                WriteWavHeader(fs, outBytes, freq, (short)ch);
                var bytes = new byte[outBytes];
                Buffer.BlockCopy(outBuffer.ToArray(), 0, bytes, 0, outBytes);
                fs.Write(bytes, 0, outBytes);
            }
            File.Copy(tempPath, sourcePath, overwrite: true);
            try { File.Delete(tempPath); } catch { }
            return (true, "Trim silence applied.");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioEditService TrimSilence: {ex.Message}");
            return (false, ex.Message);
        }
        finally
        {
            if (handle != 0) Bass.StreamFree(handle);
        }
    }

    /// <summary>Get peak level (0-1) in segment. Returns -1 on error.</summary>
    public static double GetPeakInSegment(string sourcePath, double startSec, double endSec)
    {
        if (string.IsNullOrEmpty(sourcePath) || !File.Exists(sourcePath) || !EnsureBass())
            return -1;
        int handle = 0;
        try
        {
            handle = Bass.CreateStream(sourcePath, 0, 0, BassFlags.Decode);
            if (handle == 0) return -1;
            if (!Bass.ChannelGetInfo(handle, out var info))
                return -1;
            var ch = Math.Max(1, info.Channels);
            var freq = (int)info.Frequency;
            var bytesPerSample = ch * 2;
            var startByte = (int)(startSec * freq * bytesPerSample) * 2 / 2;
            var len = Bass.ChannelGetLength(handle, PositionFlags.Bytes);
            if (len <= 0) return -1;
            var endByte = (int)(endSec * freq * bytesPerSample) * 2 / 2;
            endByte = Math.Min(endByte, (int)len);
            if (startByte >= endByte) return -1;
            if (!Bass.ChannelSetPosition(handle, startByte, PositionFlags.Bytes))
                return -1;
            var toRead = endByte - startByte;
            var buffer = new short[toRead / 2];
            var read = Bass.ChannelGetData(handle, buffer, toRead);
            if (read <= 0) return -1;
            var peak = 0.0;
            for (var i = 0; i < read / 2; i++)
            {
                var v = Math.Abs(buffer[i] / 32768.0);
                if (v > peak) peak = v;
            }
            return Math.Min(1.0, peak);
        }
        finally
        {
            if (handle != 0) Bass.StreamFree(handle);
        }
    }

    /// <summary>
    /// Apply tempo to a segment (or whole file) and overwrite source WAV.
    /// tempoMultiplier: 0.5..2.0 (1.0 = unchanged).
    /// </summary>
    public static (bool Ok, string Message) ApplyTempo(string sourcePath, double startSec, double endSec, float tempoMultiplier)
    {
        if (string.IsNullOrEmpty(sourcePath) || !File.Exists(sourcePath))
            return (false, "File not found.");
        if (!EnsureBass())
            return (false, "Could not initialize audio.");

        var tempo = Math.Clamp(tempoMultiplier, 0.5f, 2f);
        if (Math.Abs(tempo - 1f) < 0.001f)
            return (true, "Tempo unchanged (100%).");

        try
        {
            var totalLength = AudioPlaybackService.GetFileLengthSeconds(sourcePath);
            if (totalLength <= 0)
                return (false, "Could not get file length.");

            var applyStart = Math.Clamp(startSec, 0, totalLength);
            var applyEnd = Math.Clamp(endSec, 0, totalLength);
            if (applyEnd <= applyStart)
            {
                applyStart = 0;
                applyEnd = totalLength;
            }

            // Full-file processing is a direct tempo render.
            if (applyStart <= 0.0001 && applyEnd >= totalLength - 0.0001)
            {
                var processedPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_tempo_" + Guid.NewGuid().ToString("N") + ".wav");
                var fullResult = RenderTempoToWav(sourcePath, processedPath, tempo);
                if (!fullResult.Ok)
                {
                    try { if (File.Exists(processedPath)) File.Delete(processedPath); } catch { }
                    return fullResult;
                }
                File.Copy(processedPath, sourcePath, overwrite: true);
                try { File.Delete(processedPath); } catch { }
                return (true, $"Tempo applied: {(int)(tempo * 100)}%.");
            }

            // Partial selection processing: before + tempo(selection) + after.
            var beforePath = Path.Combine(Path.GetTempPath(), "Surfer_rec_tempo_before_" + Guid.NewGuid().ToString("N") + ".wav");
            var selectionPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_tempo_sel_" + Guid.NewGuid().ToString("N") + ".wav");
            var processedSelectionPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_tempo_sel_out_" + Guid.NewGuid().ToString("N") + ".wav");
            var afterPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_tempo_after_" + Guid.NewGuid().ToString("N") + ".wav");
            var assembledPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_tempo_assembled_" + Guid.NewGuid().ToString("N") + ".wav");

            try
            {
                if (applyStart > 0)
                {
                    var beforeResult = ExtractSegment(sourcePath, 0, applyStart, beforePath);
                    if (!beforeResult.Ok) return beforeResult;
                }

                var selectionResult = ExtractSegment(sourcePath, applyStart, applyEnd, selectionPath);
                if (!selectionResult.Ok) return selectionResult;

                var tempoResult = RenderTempoToWav(selectionPath, processedSelectionPath, tempo);
                if (!tempoResult.Ok) return tempoResult;

                if (applyEnd < totalLength)
                {
                    var afterResult = ExtractSegment(sourcePath, applyEnd, totalLength, afterPath);
                    if (!afterResult.Ok) return afterResult;
                }

                if (File.Exists(beforePath))
                    File.Copy(beforePath, assembledPath, overwrite: true);
                else
                    File.Copy(processedSelectionPath, assembledPath, overwrite: true);

                if (File.Exists(beforePath))
                {
                    var appendSel = AppendWav(assembledPath, processedSelectionPath);
                    if (!appendSel.Ok) return appendSel;
                }

                if (File.Exists(afterPath))
                {
                    var appendAfter = AppendWav(assembledPath, afterPath);
                    if (!appendAfter.Ok) return appendAfter;
                }

                File.Copy(assembledPath, sourcePath, overwrite: true);
                return (true, $"Tempo applied to selection: {(int)(tempo * 100)}%.");
            }
            finally
            {
                try { if (File.Exists(beforePath)) File.Delete(beforePath); } catch { }
                try { if (File.Exists(selectionPath)) File.Delete(selectionPath); } catch { }
                try { if (File.Exists(processedSelectionPath)) File.Delete(processedSelectionPath); } catch { }
                try { if (File.Exists(afterPath)) File.Delete(afterPath); } catch { }
                try { if (File.Exists(assembledPath)) File.Delete(assembledPath); } catch { }
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioEditService ApplyTempo: {ex.Message}");
            return (false, ex.Message);
        }
    }

    private static (bool Ok, string Message) RenderTempoToWav(string sourcePath, string destPath, float tempoMultiplier)
    {
        var tempo = Math.Clamp(tempoMultiplier, 0.5f, 2f);
        var tempoPercent = (tempo - 1f) * 100f;
        int decodeHandle = 0;
        int tempoHandle = 0;
        try
        {
            decodeHandle = Bass.CreateStream(sourcePath, 0, 0, BassFlags.Decode);
            if (decodeHandle == 0)
                return (false, $"Could not open source stream: {Bass.LastError}");

            tempoHandle = BassFx.TempoCreate(decodeHandle, BassFlags.Decode);
            if (tempoHandle == 0)
                return (false, $"Could not create tempo stream: {Bass.LastError}");

            if (!Bass.ChannelSetAttribute(tempoHandle, ChannelAttribute.Tempo, tempoPercent))
                return (false, "Could not set tempo attribute.");

            if (!Bass.ChannelGetInfo(tempoHandle, out var info))
                return (false, "Could not get stream info.");

            using var fs = new FileStream(destPath, FileMode.Create, FileAccess.Write, FileShare.None);
            WriteWavHeader(fs, 0, (int)info.Frequency, (short)Math.Max(1, info.Channels));

            var buffer = new byte[65536];
            var totalDataBytes = 0;
            while (true)
            {
                var read = Bass.ChannelGetData(tempoHandle, buffer, buffer.Length);
                if (read <= 0)
                    break;
                fs.Write(buffer, 0, read);
                totalDataBytes += read;
            }

            fs.Position = 0;
            WriteWavHeader(fs, totalDataBytes, (int)info.Frequency, (short)Math.Max(1, info.Channels));
            return (true, "Tempo rendered.");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioEditService RenderTempoToWav: {ex.Message}");
            return (false, ex.Message);
        }
        finally
        {
            if (tempoHandle != 0) Bass.StreamFree(tempoHandle);
            if (decodeHandle != 0) Bass.StreamFree(decodeHandle);
        }
    }

    /// <summary>
    /// Apply 10-band peaking EQ to segment [startSec, endSec]. If endSec <= startSec, applies to whole file.
    /// Band values are normalized 0..1 where 0.5 = 0 dB.
    /// </summary>
    public static (bool Ok, string Message) ApplyEq10Band(string sourcePath, double startSec, double endSec, IReadOnlyList<double> bandValues)
    {
        if (string.IsNullOrEmpty(sourcePath) || !File.Exists(sourcePath))
            return (false, "File not found.");
        if (!EnsureBass())
            return (false, "Could not initialize audio.");
        if (bandValues == null || bandValues.Count != 10)
            return (false, "EQ requires 10 bands.");

        int handle = 0;
        try
        {
            handle = Bass.CreateStream(sourcePath, 0, 0, BassFlags.Decode);
            if (handle == 0)
                return (false, $"Could not open: {Bass.LastError}");
            if (!Bass.ChannelGetInfo(handle, out var info))
                return (false, "Could not get stream info.");

            var len = Bass.ChannelGetLength(handle, PositionFlags.Bytes);
            if (len <= 0)
                return (false, "Could not get length.");

            var channels = Math.Max(1, info.Channels);
            var sampleRate = Math.Max(1, (int)info.Frequency);
            var bytesPerFrame = channels * 2; // 16-bit PCM
            var totalBytes = (int)len;
            var buffer = new short[totalBytes / 2];
            var read = Bass.ChannelGetData(handle, buffer, totalBytes);
            if (read <= 0)
                return (false, "Could not read audio.");
            var readSamples = read / 2;
            var frameCount = readSamples / channels;
            if (frameCount <= 0)
                return (false, "No audio samples.");

            var totalSeconds = read / (double)(sampleRate * channels * 2);
            if (endSec <= startSec)
            {
                startSec = 0;
                endSec = totalSeconds;
            }
            startSec = Math.Clamp(startSec, 0, totalSeconds);
            endSec = Math.Clamp(endSec, 0, totalSeconds);
            if (endSec <= startSec)
                return (false, "Invalid EQ range.");

            var startFrame = (int)Math.Clamp((long)(startSec * sampleRate), 0, frameCount);
            var endFrame = (int)Math.Clamp((long)(endSec * sampleRate), 0, frameCount);
            if (endFrame <= startFrame)
                return (false, "Invalid EQ range.");

            // Standard 10-band centers used by the Rec panel UI.
            var centerFrequencies = new[] { 80.0, 170.0, 310.0, 600.0, 1000.0, 3000.0, 6000.0, 12000.0, 14000.0, 16000.0 };
            const double q = 1.0;
            const double maxGainDb = 12.0;

            var filtersPerChannel = new List<BiquadFilter>[channels];
            for (var ch = 0; ch < channels; ch++)
                filtersPerChannel[ch] = new List<BiquadFilter>(10);

            for (var i = 0; i < 10; i++)
            {
                var normalized = Math.Clamp(bandValues[i], 0, 1);
                var gainDb = (normalized - 0.5) * 2.0 * maxGainDb;
                if (Math.Abs(gainDb) < 0.05)
                    continue;
                for (var ch = 0; ch < channels; ch++)
                {
                    filtersPerChannel[ch].Add(BiquadFilter.CreatePeaking(centerFrequencies[i], sampleRate, q, gainDb));
                }
            }

            // If all EQ bands are effectively unity, treat as no-op.
            var anyFilter = false;
            for (var ch = 0; ch < channels; ch++)
            {
                if (filtersPerChannel[ch].Count > 0)
                {
                    anyFilter = true;
                    break;
                }
            }
            if (!anyFilter)
                return (true, "EQ unchanged (all bands near 0 dB).");

            for (var frame = startFrame; frame < endFrame; frame++)
            {
                var baseIndex = frame * channels;
                for (var ch = 0; ch < channels; ch++)
                {
                    var s = buffer[baseIndex + ch] / 32768.0;
                    var chain = filtersPerChannel[ch];
                    for (var fi = 0; fi < chain.Count; fi++)
                        s = chain[fi].Process(s);
                    var v = (int)Math.Round(s * 32767.0);
                    buffer[baseIndex + ch] = (short)Math.Clamp(v, short.MinValue, short.MaxValue);
                }
            }

            var tempPath = Path.Combine(Path.GetTempPath(), "Surfer_rec_eq_" + Guid.NewGuid().ToString("N") + ".wav");
            using (var fs = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                WriteWavHeader(fs, read, sampleRate, (short)channels);
                var bytes = new byte[read];
                Buffer.BlockCopy(buffer, 0, bytes, 0, read);
                fs.Write(bytes, 0, read);
            }
            File.Copy(tempPath, sourcePath, overwrite: true);
            try { File.Delete(tempPath); } catch { }
            return (true, "EQ applied.");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioEditService ApplyEq10Band: {ex.Message}");
            return (false, ex.Message);
        }
        finally
        {
            if (handle != 0)
                Bass.StreamFree(handle);
        }
    }

    private sealed class BiquadFilter
    {
        private readonly double _b0;
        private readonly double _b1;
        private readonly double _b2;
        private readonly double _a1;
        private readonly double _a2;
        private double _x1;
        private double _x2;
        private double _y1;
        private double _y2;

        private BiquadFilter(double b0, double b1, double b2, double a1, double a2)
        {
            _b0 = b0;
            _b1 = b1;
            _b2 = b2;
            _a1 = a1;
            _a2 = a2;
        }

        public static BiquadFilter CreatePeaking(double centerHz, int sampleRate, double q, double gainDb)
        {
            var fs = Math.Max(1.0, sampleRate);
            var nyquist = fs * 0.5;
            var f = Math.Clamp(centerHz, 10.0, nyquist * 0.95);
            var w0 = 2.0 * Math.PI * f / fs;
            var cos = Math.Cos(w0);
            var sin = Math.Sin(w0);
            var a = Math.Pow(10.0, gainDb / 40.0);
            var alpha = sin / (2.0 * Math.Max(0.001, q));

            var b0 = 1.0 + alpha * a;
            var b1 = -2.0 * cos;
            var b2 = 1.0 - alpha * a;
            var a0 = 1.0 + alpha / a;
            var a1 = -2.0 * cos;
            var a2 = 1.0 - alpha / a;

            // Normalize to direct form I.
            return new BiquadFilter(
                b0 / a0,
                b1 / a0,
                b2 / a0,
                a1 / a0,
                a2 / a0);
        }

        public double Process(double x)
        {
            var y = _b0 * x + _b1 * _x1 + _b2 * _x2 - _a1 * _y1 - _a2 * _y2;
            _x2 = _x1;
            _x1 = x;
            _y2 = _y1;
            _y1 = y;
            return y;
        }
    }

    /// <summary>Convert WAV (or other PCM-readable) file to MP3 using Media Foundation on Windows.</summary>
    public static (bool Ok, string Message) ConvertToMp3(string sourcePath, string destPath, int bitRateKbps = 192)
    {
        if (string.IsNullOrEmpty(sourcePath) || !File.Exists(sourcePath))
            return (false, "Source file not found.");
        if (string.IsNullOrEmpty(destPath))
            return (false, "Destination path is invalid.");
        if (!OperatingSystem.IsWindows())
            return (false, "MP3 export is currently supported on Windows only.");

        try
        {
            var targetBitrate = Math.Clamp(bitRateKbps, 64, 320) * 1000;
            MediaFoundationApi.Startup();
            try
            {
                using var reader = new AudioFileReader(sourcePath);
                MediaFoundationEncoder.EncodeToMp3(reader, destPath, targetBitrate);
            }
            finally
            {
                MediaFoundationApi.Shutdown();
            }
            return (true, $"Encoded MP3: {Path.GetFileName(destPath)}");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"AudioEditService ConvertToMp3: {ex.Message}");
            return (false, ex.Message);
        }
    }

    private static void WriteWavHeader(Stream stream, int dataBytes, int sampleRate = SampleRate, short channels = Channels)
    {
        var byteRate = sampleRate * channels * 2;
        var blockAlign = (short)(channels * 2);
        var fileSize = 36 + dataBytes;
        using var bw = new BinaryWriter(stream);
        bw.Write(new[] { 'R', 'I', 'F', 'F' });
        bw.Write(fileSize);
        bw.Write(new[] { 'W', 'A', 'V', 'E' });
        bw.Write(new[] { 'f', 'm', 't', ' ' });
        bw.Write(16);
        bw.Write((short)1);
        bw.Write(channels);
        bw.Write(sampleRate);
        bw.Write(byteRate);
        bw.Write(blockAlign);
        bw.Write((short)16);
        bw.Write(new[] { 'd', 'a', 't', 'a' });
        bw.Write(dataBytes);
    }
}
