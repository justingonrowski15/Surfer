# Surfer App – Not Implemented List

This document lists features and requirements that are **not implemented** or **not fully implemented** in the Surfer Avalonia application, relative to client requirements and Core reference.

**Date:** February 2025  
**Scope:** Surfer .NET 9 / Avalonia desktop app (Windows).

---

## 1. Waveform (client-required architecture)

| Item | Status | Notes |
|------|--------|--------|
| **Hierarchical / multi-resolution (pyramid) waveform model** | Implemented | `WaveformPeakService.ComputePyramid` builds multiple levels (256–32768 bars); `WaveformPyramid` and `GetLevelForBarCount` select level by zoom/view width. |
| **Resolution-independent waveform data** | Implemented | Pyramid levels are time-based (bars over full duration), not pixel-based; stored in `WaveformPyramid` with `TotalSamples`/`SampleRate`/`DurationSeconds`. |
| **Sample-accurate waveform across zoom/DPI** | Implemented | RecPanelViewModel uses pyramid level selected by `(waveformViewWidth * ZoomLevel)`; zoom changes call `ApplyWaveformLevel()` so displayed bars match zoom. |
| **Cached/persistent waveform (e.g. DB or modern structure)** | Implemented | `WaveformCacheService`: in-memory cache (key = path + last write time), optional disk persistence under `LocalSettingsPath/waveformcache` (`.wfc` + `.meta`). |

---

## 2. Faders / mixer-style interaction (client-required UX)

| Item | Status | Notes |
|------|--------|--------|
| **Continuous effect while dragging** | Not fully implemented | Standard `Slider` with binding; no guaranteed continuous audio updates during drag (depends on binding/update rate). |
| **Custom mixer-style fader control** | Not implemented | No custom control; uses built-in Avalonia `Slider`. |
| **High-resolution value mapping (not pixel-bound)** | Not implemented | Linear 0–1 binding; no explicit dB scale or high-resolution mapping. |
| **Debounced backend vs immediate UI feedback** | Not implemented | No separation of UI update rate vs audio/control update rate. |
| **Live, broadcast-mixer feel** | Not implemented | Goal was “live, responsive interaction”; current sliders are standard UI. |

---

## 3. Fault tolerance and stability (client-required)

| Item | Status | Notes |
|------|--------|--------|
| **Robust global exception handling** | Not implemented | No `AppDomain.CurrentDomain.UnhandledException` or equivalent. |
| **Unobserved task exception handling** | Not implemented | No central handler for unobserved task exceptions. |
| **Crash avoidance / “never exit”** | Not implemented | Unhandled exceptions can still terminate the process. |
| **Self-healing on non-fatal errors** | Not implemented | No generic “affected function restarts in background, user continues” strategy. |
| **Log-and-continue / controlled restart** | Not implemented | Only local try/catch and startup fallback; no app-wide recovery policy. |

---

## 4. Audio / BASS (full parity and robustness)

| Item | Status | Notes |
|------|--------|--------|
| **Centralized BASS init and lifecycle** | Not implemented | Each service (Playback, Recording, WaveformPeak, AudioEdit) inits BASS on demand; no single device/lifecycle manager. |
| **Device loss and reinitialization** | Not implemented | No handling for audio device disconnect/reconnect. |
| **Thread affinity and cleanup order** | Partial | Cleanup in each service; no documented global order or thread rules. |
| **Full Core-style BASS stack** | Not implemented | No ASIO, WASAPI, mix, encode equivalents to Core. |
| **Loop handling** | Not implemented | No loop module in Surfer. |
| **Tempo / FX in Rec panel** | Not implemented | Tempo change and some effects show “requires ManagedBass.Fx tempo” / “require waveform DSP”; not wired. |

---

## 5. Major screens / editors (Core parity)

| Feature | Status | Notes |
|---------|--------|--------|
| **Playlist Editor (full logic)** | Skeleton only | Window and ViewModel exist; grid, where-clause, layout, statistics not fully implemented. |
| **Fade Editor (full logic)** | Skeleton only | Window and ViewModel exist; multi-track fade, PFL, waveforms, drop-ins not in Surfer. |
| **Cue Editor (full logic)** | Skeleton only | Window and ViewModel exist; cue points, loop, power intro logic not fully implemented. |
| **Rec Editor (full logic)** | Skeleton only | RecPanel has recording/playback/waveform; Rec Editor window and full edit logic not complete. |
| **Music Scheduler (full logic)** | Skeleton only | Window and ViewModel exist; scheduler permissions and i18n not in Surfer. |
| **MetaData Search (full form)** | Partial | MetaDataSearchWindow and data service exist; full form/behavior vs Core not complete. |
| **Grouping (full logic)** | Skeleton only | Window and ViewModel exist; full grouping UI/logic not in Surfer. |
| **Categorization (full logic)** | Skeleton only | Window and ViewModel exist; full categorization UI/logic not in Surfer. |
| **SwitchOut / Copy (full)** | Skeleton only | SwitchOut window exists; full copy/dispo and file handling not in Surfer. |
| **Update (version check)** | Skeleton only | Update window exists; version check and update logic not in Surfer. |
| **Commercials** | Skeleton only | Commercials window exists; no full Commercials module. |
| **News** | Skeleton only | News window exists; News and internet news logic not in Surfer. |
| **Simple CLX editor** | Not implemented | CLX in Sound Browser only; no dedicated Simple CLX editor. |
| **Player Screen** | Not implemented | No Player screen / resolution layout in Surfer. |
| **Song Database (form)** | Not implemented | Data layer (D42DataService) exists; no dedicated Song Database form. |
| **Database (admin form)** | Not implemented | DatabaseService only; no DB admin form. |

---

## 6. SwitchOut / mixer / system

| Feature | Status | Notes |
|---------|--------|--------|
| **Full SwitchOut Copy** | Not implemented | SetRadioArray, InitRadioPathsFlex, FillRadioPathsGrid, ProcessCopyAdDispoAndFiles, etc. not in Surfer. |
| **Mixer UI / service** | Not implemented | No Mixer screen or ComMixer-style service. |

---

## 7. Settings / system integration

| Feature | Status | Notes |
|---------|--------|--------|
| **Settings (full Core parity)** | Partial | Settings window and ConfigService exist; ComSetings2, ComRegionalSettings, ComBassSettings not mirrored. |
| **Skins** | Not implemented | No ComSkin / skin editor in Surfer. |
| **System tray / Taskbar** | Not implemented | No tray or taskbar integration. |
| **Screen / resolution (player)** | Not implemented | No ComScreen / player resolution logic. |

---

## 8. Users and permissions

| Feature | Status | Notes |
|---------|--------|--------|
| **Users (DB)** | Not implemented | LoginDataGet uses fixed credentials and bypass; no Users DB login. |
| **Full permissions wiring** | Not implemented | Permissions not wired to UI per module (Surfer, MAM, PlaylistEditor, etc.). |
| **User activity / log** | Not implemented | No ComUserActivity / user log. |

---

## 9. Internationalisation and config

| Feature | Status | Notes |
|---------|--------|--------|
| **Internationalisation (full)** | Partial | I18nService with GetCaption, SetLanguage exists; not all modules/captions from Core. |
| **INI-driven config (full)** | Partial | ConfigService and file-based config exist; not all INI-driven startup/options from Core. |
| **Own definitions (full)** | Partial | SurferOwnDefinitions exists; not all Core defs (e.g. defSoundBrowserFontSize, defJingleCartFontSize, defSurferJingles*, defSoundBuffer, defApplication*) mirrored. |
| **Layout (e.g. LayoutSimpleDispo)** | Not implemented | Not in Surfer. |
| **Compacting (CompactingOrder)** | Not implemented | Not in Surfer. |

---

## 10. Other Core modules (not in Surfer)

| Feature | Status | Notes |
|---------|--------|--------|
| **Update database (ComUpdateDatabase)** | Not implemented | DB update logic not in Surfer. |
| **Time/calendar (ComTime, CommonCalendar)** | Not implemented | Not in Surfer. |
| **Tags (ComTags)** | Not implemented | Not in Surfer. |
| **OnAir (ComOnAirListener, ComOnAirChange)** | Not implemented | Not in Surfer. |
| **Power intro (ComPowerIntro)** | Not implemented | Not in Surfer. |
| **MMS (ComMMS, etc.)** | Not implemented | Not in Surfer. |
| **UAC captions** | Not implemented | Not in Surfer. |
| **Translucent (Win32)** | N/A | Win32-only; not applicable to Avalonia. |
| **ElasticForms / WinForms Dialog** | N/A | WinForms; replaced by Avalonia. |

---

## 11. Packaging and delivery

| Item | Status | Notes |
|------|--------|--------|
| **.NET 9 self-contained desktop executable** | Not verified | Build and packaging not confirmed in this document. |

---

## Summary

- **Waveform:** No hierarchical/multi-resolution model; single-resolution peaks only.  
- **Faders:** Standard sliders; no custom mixer-style, continuous-drag, or dB UX.  
- **Fault tolerance:** No global exception handling or “never exit” / self-healing.  
- **Audio:** No centralized BASS lifecycle, device loss handling, or full Core BASS stack.  
- **Screens:** Many Tools windows are skeletons; full logic for Playlist, Fade, Cue, Rec Editor, Scheduler, Grouping, Categorization, SwitchOut, Update, Commercials, News not implemented.  
- **Mixer, Player Screen, DB admin forms, Skins, tray, full permissions, user log, and several Core utility modules** are not implemented.

---

*Generated from codebase review and SURFER_FUNCTIONS_NOT_IMPLEMENTED.md. For implemented items, see project docs and code.*
