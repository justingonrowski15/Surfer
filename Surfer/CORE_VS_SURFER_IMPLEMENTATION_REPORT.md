# Core vs Surfer – Implementation Report

This report compares the **Core folder** (`Surfer/Surfer/Core/Migrated/` – 264 C# files, WinForms/VB6-origin logic) with the **Surfer Avalonia app** (Views, ViewModels, Services). It lists what is **implemented** in Surfer (with Core reference) and what is **not implemented** so you can plan further work.

**Note:** Core is excluded from the Surfer build (WinForms/Windows-only). Surfer re-implements or mirrors logic in Avalonia/MVVM and cross-platform services.

---

## Part 1 – Implemented in Surfer (from Core)

### 1.1 Login & database

| Feature | Core reference | Surfer implementation |
|--------|----------------|------------------------|
| Login (form + logic) | Login.cs, LoginLogic, ComLogin | LoginView, LoginWindow, LoginViewModel, **LoginDataGet** |
| DB-backed login | GetUser, Users table | LoginDataGet: TryGetUserFromDatabase, CurrentUserId, CurrentLogin |
| Database init / check | 42NETDatabase, ComDB | **DatabaseService** (d42Database, d42Structure, etc.), App startup |
| Splash / progress | Own_ProgressBar | SplashScreen, SplashScreenViewModel |

### 1.2 Sound Browser (main screen)

| Feature | Core reference | Surfer implementation |
|--------|----------------|------------------------|
| Songs list + categories | modSoundBrowser_DataGet | MainView (Songs tab), **SoundBrowserDataGet**, D42DataService |
| Jingles, CLX, Voice, Wavs, Info tabs | modSoundBrowser_DataGet | MainView tabs, **SoundBrowserDataGet**, **WavDataService** |
| Song detail (right panel) | dt42song / t42Song load | D42DataService.LoadSongDetailAsync, MainViewModel detail bindings |
| MAM button → metadata dialog | btnMam, DialogMetaData | OpenMetadataEditorCommand, **MetadataEditorWindow** |

### 1.3 MAM / Metadata editor

| Feature | Core reference | Surfer implementation |
|--------|----------------|------------------------|
| MAM dialog open | DialogMetaData, ComUsers_Permissions_Extract_12_MAM | MetadataEditorWindow, **MetadataEditorViewModel**, **MAMDataGet** |
| Load dropdowns (categories, style, language, performer, etc.) | getAngleArray_Main, MAM dropdowns | MAMDataGet.LoadAllDropdownDataForMAMAsync, D42DataService |
| Load song detail for MAM | metadata form load from t42Song | MAMDataGet.LoadSongDetailForMAMAsync, LoadSongDetailAsync |
| **New song** button | PerformMetaDataAction("new") | NewSongCommand – clear form, add-new mode |
| **Change** button | PerformMetaDataAction("change") | ChangeCommand – reload from source |
| **Cancel** button | PerformMetaDataAction("cancel") | CancelCommand – RequestClose(false) |
| **Edit** button | PerformMetaDataAction("edit") | EditCommand – IsEditMode = true |
| **Save** button | PerformMetaDataAction("save"), SaveThisSound | SaveCommand – MAMDataGet.SaveSongForMAMAsync (songs only) |
| **Delete** button | PerformMetaDataAction("delete"), recordDelete_Songs | DeleteCommand – confirm dialog, MAMDataGet.DeleteSongForMAMAsync (songs only) |
| **OK** button | Close with accept | OkCommand – RequestClose(true) |
| Update song in DB | ComDB_MetaData SaveThisSound, 42MetaData SaveSongMetaData | D42DataService.UpdateSongDetailAsync, MAMDataGet.SaveSongForMAMAsync |
| Delete song in DB | recordDelete_Songs | D42DataService.DeleteSongAsync, MAMDataGet.DeleteSongForMAMAsync |

### 1.4 Users & permissions

| Feature | Core reference | Surfer implementation |
|--------|----------------|------------------------|
| Users table / login | LoginLogic, Users | LoginDataGet: ProcessLogin, DB auth |
| UserPermissions, JobID | ComUsers_Permissions_Extract | **PermissionsService** (ReadPermission, HasSurferAccess), JobID = 2 for Surfer |
| Permission flags (Surfer access) | modComUsers_Permissions_Extract_04_Surfer | PermissionsService.ReadPermission, LoginDataGet checks before allow |

### 1.5 Config, settings, definitions, utilities

| Feature | Core reference | Surfer implementation |
|--------|----------------|------------------------|
| INI / config | ComININews, kernel32 INI | **ConfigService**, **ConfigGlobals** (cross-platform file INI) |
| App/player settings | ComSettings, ComSettings_Player, ComSetings2 | **SettingsService**, **SettingsViewModel**, **SettingsWindow** |
| Station settings, CheckStationSettings | ComSettings_Player | SettingsService.CheckStationSettings, CheckAndCreateLocalSettings |
| Own definitions | modOwn_Definitions | **SurferOwnDefinitions** (Services) |
| Own functions | Own_Functions (ClearHunText, CopyFile, CheckNumeric, GetAvailableElement*, etc.) | **SurferOwnFunctions** (ClearHunText, CopyFile, CheckNumeric, array helpers) |
| Error logging | ErrorLogWrite | **SoundBrowserErrorLog** |

### 1.6 Internationalisation

| Feature | Core reference | Surfer implementation |
|--------|----------------|------------------------|
| Captions by key | Common_Internationalisation_* (Surfer, MetaData, etc.) | **I18nService** (GetCaption(key), GetCaption(key, variables), SetLanguage EN/HU) |
| Login / Settings labels | sysCaptions_* | I18nService used for Login and Settings keys |

### 1.7 Tools menu – windows (skeleton or with data)

| Feature | Core reference | Surfer implementation |
|--------|----------------|------------------------|
| Playlist Editor | ComEvents_PlaylistEditor, Playflex_getPlaylistWhere, ComPlaylistLayout | PlaylistEditorWindow, **PlaylistEditorViewModel**, **PlaylistEditorDataService** (d42Playlist, GetPlaylistWhere) |
| Fade Editor | FadeEditor_Common_* (PFL, waveforms) | FadeEditorWindow, FadeEditorViewModel (tracks, PFL, waveform placeholder); also **bottom panel** on main |
| Cue Editor | 42NetCueEditor, ComCueEditor_*, CueEditor_PowerIntro | CueEditorWindow, CueEditorViewModel (cue points, loop, power intro) |
| Rec Editor | 42RecEditor, Receditor | RecEditorWindow, RecEditorViewModel; also **bottom panel** on main |
| Music Scheduler | ComUsers_Permissions_Extract_06_MusicScheduler | MusicSchedulerWindow, MusicSchedulerViewModel |
| MetaData Search | 42MetaDataSearchForm | MetaDataSearchWindow, MetaDataSearchViewModel |
| Grouping | 42NetGrouping, ComGrouping_Layout | GroupingWindow, GroupingViewModel |
| Categorization | 42NetCategorization | CategorizationWindow, CategorizationViewModel |
| SwitchOut / Copy | ModSwitchOutCopy (SetRadioArray, ProcessCopyAdDispoAndFiles) | SwitchOutWindow, **SwitchOutViewModel**, **SwitchOutDataService** (GetRadioList from d42Structure, ProcessCopyDispo) |
| Commercials | ComUsers_Permissions_Extract_08_Commercials | CommercialsWindow, CommercialsViewModel |
| News | ComUsers_Permissions_Extract_09_News | NewsWindow, NewsViewModel |
| Update | Update, UpdateFormLogic | UpdateWindow, UpdateViewModel |

### 1.8 Jingle Palette & main layout

| Feature | Core reference | Surfer implementation |
|--------|----------------|------------------------|
| Jingle Palette | 42JinglePalette, DialogJinglePalette | JinglePaletteView, JinglePaletteViewModel, JinglePaletteWindow; **bottom panel** on main when “Jingle” clicked |
| Top bar: Fade / Rec / Jingle | fadeeditor, voicerecorder, jinglepalette | MainView buttons → bottom panel (resizable) for Fade Editor, Voice Recorder, Jingle Palette |
| Settings from menu | – | Tools → Settings → SettingsWindow |

### 1.9 Dialogs

| Feature | Core reference | Surfer implementation |
|--------|----------------|------------------------|
| Confirm (OK/Cancel) | MessageBox OKCancel | **ConfirmDialogWindow** (used for MAM Delete) |

---

## Part 2 – Not implemented in Surfer (Core has it)

### 2.1 Major screens – full logic missing (skeleton only)

| Feature | Core files | Gap in Surfer |
|--------|------------|----------------|
| **Playlist Editor** (full) | ComEvents_PlaylistEditor, ComPlaylistLayout, PlaylistStatisticSoundSelect, Playflex_getPlaylistWhere | Data layer started (PlaylistEditorDataService); full grid behaviour, where-clause execution, statistics, layout not implemented |
| **Fade Editor** (full) | FadeEditor_Common_* (SetPFL, SetPFLValues, SetPFLSlide, SetPFLDropIns, SetCLXPFL, DrawWaveForm, PlayNew, PFLOptions, DisplayFunctions) | UI skeleton + bottom panel; no BASS/PFL playback, no real waveforms, no drop-ins |
| **Cue Editor** (full) | 42NetCueEditor, CueEditor2, ComCueEditor_*, CueEditor_PowerIntro, ComCueEditor_Loop24 | UI skeleton; no cue point edit/save, no power intro logic, no loop persistence |
| **Rec Editor** (full) | 42RecEditor, Receditor, ComRecEditor_* | UI skeleton + bottom panel; no recording, no MMS/audio pipeline |
| **Music Scheduler** (full) | ComUsers_Permissions_Extract_06_MusicScheduler, Common_Internationalisation_MusicScheduler* | Window only; no scheduler rules, no calendar/templates |
| **MetaData Search** (full) | 42MetaDataSearchForm | Window only; no search form, no query execution |
| **Grouping** (full) | 42NetGrouping, ComGrouping_Layout, ComDB_MetaData_Grouping* | Window only; no grouping UI/logic |
| **Categorization** (full) | 42NetCategorization, ComDB_MetaData_Categorization* | Window only; no categorization UI/DB |
| **Update** (full) | Update, UpdateFormLogic | Window only; no version check, no update download/install |
| **Song Database (form)** | 42SongDatabase | No dedicated song-DB admin form (only D42DataService for data) |
| **Database (form)** | 42Database, 42NETDatabase | No DB admin form (only DatabaseService for connectivity) |
| **Player Screen** | PlayerScreen (Change_Resolution, GetScreenResolutionPlayer) | No player screen / resolution UI |
| **Simple CLX (editor)** | ComUsers_Permissions_Extract_10_SimpleCLX | CLX in Sound Browser only; no dedicated Simple CLX editor |

### 2.2 MAM / metadata – partial

| Feature | Core files | Gap in Surfer |
|--------|------------|----------------|
| Save **Jingle / CLX / Voice** | Save logic per flag (S/C/V) | Save only implemented for **songs**; status message for other types |
| Delete **Jingle / CLX / Voice** | recordDelete_* for other tables | Delete only for **songs**; status message for other types |
| MAM permission layout (D/S/C/V/R buttons) | setPermissionLayout_12_Mam, GetFirstAvailableFlagButtonByPermission | Placeholders in MAMDataGet; not wired to UI visibility |
| New song **INSERT** (add new record) | SaveThisSound when metaDataAddNew | Only **UPDATE** existing song; no INSERT new song in DB |

### 2.3 SwitchOut / mixer / audio

| Feature | Core files | Gap in Surfer |
|--------|------------|----------------|
| **SwitchOut** (full) | SwitchOutCopy: InitRadioPathsFlex, FillRadioPathsGrid, GridEditText, GridEditCBO, ProcessCopyAdDispoAndFiles, GetAngleArray_Structures | SwitchOutDataService has GetRadioList, ProcessCopyDispo (paths); no grid edit, no full file copy/dispo logic |
| **Mixer** | MixerOwnSwitchOut, ComMixer, ComMixerAPI | No mixer UI or service |
| **BASS** (devices, ASIO, WASAPI, mix, encode) | ComBass*, bass.cs, Bass24, bassmix, ComBassAsio24, Com24Wasapi, etc. | ManagedBass referenced but no equivalent to Core BASS usage |
| **Waveform drawing** | ComDrawWaveForm, FadeEditor_Common_DrawWaveForm | No waveform rendering in Surfer |
| **Loop** | ComLoop, ComLoop24 | No loop handling |

### 2.4 Settings / system / UI

| Feature | Core files | Gap in Surfer |
|--------|------------|----------------|
| **Regional / BASS settings** (full) | ComRegionalSettings, ComBassSettings | Settings screen has basic fields; no full regional/BASS wiring |
| **Skins** | ComSkin, ComSkinForm, ComSkinEditor, ComSkinFormEditor | No skins |
| **System tray / Taskbar** | ComSystray, ComTaskBar | No tray/taskbar |
| **Screen / resolution** | ComScreen, PlayerScreen (Change_Resolution) | No screen/resolution logic |
| **Translucent windows** | Translucent, ComTranslucent (SetLayeredWindowAttributes) | Win32-only; not in Surfer |
| **ElasticForms** (form sizing) | ElasticForms | WinForms; not in Surfer |

### 2.5 Permissions / activity

| Feature | Core files | Gap in Surfer |
|--------|------------|----------------|
| **Full permission layout** per module | ComUsers_Permissions_Extract_* (03 PlaylistEditor, 06 MusicScheduler, 08 Commercials, 09 News, 10 SimpleCLX, 12 MAM), ComUsers_Permissions_Common | Surfer has PermissionsService and Surfer access check; per-feature permission flags not wired to UI (e.g. disable buttons by permission) |
| **User activity / log** | ComUserActivity, ComUserActivityMainStructures, ComUsers_LogEvents, ComUsers_LogPlayer | No activity logging in Surfer |

### 2.6 Internationalisation / config

| Feature | Core files | Gap in Surfer |
|--------|------------|----------------|
| **Full i18n** (all modules) | Common_Internationalisation_* (Surfer, MetaData, News, Commercials, MusicScheduler, SimpleCLX, AdminTools, UAC, etc.) | I18nService has basic keys (Login, Settings); most screens still use hardcoded English text |
| **INI-driven startup** (e.g. browser path) | ComININews, LoginLogic.Initialize | ConfigService exists; not all INI keys/startup paths mirrored |
| **Layout / compacting** | LayoutSimpleDispo, CompactingOrder | No layout/compacting logic |

### 2.7 Other Core modules (no Surfer equivalent)

| Feature | Core files | Gap in Surfer |
|--------|------------|----------------|
| **Message / MsgBox** | Message.cs, MsgBox.cs | Replaced by Avalonia dialogs (e.g. ConfirmDialogWindow) |
| **Dialog** (generic) | Dialog.cs | Avalonia windows used instead |
| **Update database** | ComUpdateDatabase | No DB update/versioning logic |
| **File/network utils** | ComFileStuffs, ComFileOperations, ComReadWriteAPI, ComNetwork, ComFolderBrowse, etc. | Surfer uses BCL where needed; no 1:1 module |
| **Time/calendar** | ComTime, ComTime24, CommonCalendar | No dedicated time/calendar module |
| **Tags** (e.g. audio) | ComTags | No tags module |
| **OnAir** | ComOnAirListener, ComOnAirChange | No on-air listener |
| **Power intro** (standalone) | ComPowerIntro | No power intro module |
| **MMS** | ComMMS, ComMMSCustomDSP, ComMMSOthers | No MMS |
| **UAC** (captions) | Common_Internationalisation_UAC | No UAC-specific i18n |
| **Spell check, SMTP, Sync, etc.** | ComSpellCheck, ComSMTP, ComSynchronizer, etc. | Various; not implemented in Surfer |

---

## Part 3 – Summary tables

### Implemented in Surfer (by area)

| Area | Items |
|------|--------|
| **Login & DB** | Login (form + DB auth), DatabaseService, Splash |
| **Sound Browser** | Songs, Jingles, CLX, Voice, Wavs, Info tabs; song detail; MAM button |
| **MAM** | Full dialog, load dropdowns/detail, New/Change/Cancel/Edit/Save/Delete/OK (Save/Delete for songs with DB), ConfirmDialog |
| **Users & permissions** | DB login, PermissionsService, Surfer access by JobID |
| **Config & settings** | ConfigService, SettingsService, SettingsWindow, SurferOwnDefinitions, SurferOwnFunctions, SoundBrowserErrorLog |
| **I18n** | I18nService (EN/HU, keys for Login/Settings) |
| **Tools** | PlaylistEditor (data started), Fade/Cue/Rec/MusicScheduler/MetaDataSearch/Grouping/Categorization/SwitchOut/Commercials/News/Update (skeletons or data); Jingle Palette; bottom panel (Fade/Rec/Jingle) |

### Not implemented (by area)

| Area | Items |
|------|--------|
| **Screens (full logic)** | Playlist Editor (full), Fade Editor (BASS/waveforms), Cue Editor (cue/loop persistence), Rec Editor (recording), Music Scheduler, MetaData Search, Grouping, Categorization, Update, Song DB form, Database form, Player Screen, Simple CLX editor |
| **MAM** | Save/Delete for Jingle/CLX/Voice; new song INSERT; permission layout (D/S/C/V/R) in UI |
| **SwitchOut / audio** | Full SwitchOut grid + file copy/dispo; Mixer; BASS integration; Waveform; Loop |
| **Settings / system** | Full regional/BASS; Skins; System tray; Taskbar; Screen/resolution; Translucent |
| **Permissions / activity** | Per-feature permission UI; User activity log |
| **I18n / config** | Full captions for all modules; INI-driven startup; Layout/compacting |
| **Other** | MsgBox (replaced), Update DB, Time/calendar, Tags, OnAir, Power intro, MMS, UAC, Spell/SMTP/Sync, etc. |

---

## Part 4 – Suggested next steps (for more work on Surfer)

1. **MAM:** Implement Save/Delete for Jingle, CLX, Voice (and INSERT for new song) if your DB schema supports it.
2. **Playlist Editor:** Finish grid behaviour, where-clause execution, and statistics using PlaylistEditorDataService.
3. **Fade Editor:** Integrate BASS (or chosen audio lib) for PFL playback and add waveform display (e.g. from file or stream).
4. **Cue Editor:** Persist cue points and loop in/out (DB or file) and wire power intro.
5. **Rec Editor:** Add recording pipeline (audio device → file) and basic editor.
6. **Permissions:** Wire PermissionsService to UI (disable/hide buttons by permission per module).
7. **I18n:** Add caption keys for all screens and bind to I18nService.
8. **SwitchOut:** Implement full grid edit and file copy/dispo from Core logic.
9. **Music Scheduler / MetaData Search / Grouping / Categorization / Update:** Choose one and implement full flow from Core.
10. **Mixer / BASS / Waveform:** If Surfer must match Core audio behaviour, add a dedicated audio layer and waveform control.

---

*Report generated from Core folder (`Surfer/Surfer/Core/Migrated/`) and Surfer app (Views, ViewModels, Services). Core is reference-only and excluded from build.*
