# Surfer App – Functions Not Yet Implemented (vs. Core Folder)

This report lists **Core folder** features/functions that are **not yet implemented** in the Surfer app (Avalonia). It is based on a comparison of `Surfer/Surfer/Core/Migrated/` (~264 files) with Surfer’s Views, ViewModels, and Services.

---

## 1. Implemented in Surfer (Core-style or equivalent)

| Feature | Core reference | Surfer implementation |
|--------|----------------|------------------------|
| Login | Login.cs, ComLogin.cs | LoginView, LoginViewModel, **LoginDataGet** |
| Database init | 42NETDatabase, ComDB | **DatabaseService**, App.axaml.cs |
| Sound Browser – Songs | modSoundBrowser_DataGet | MainView (Songs tab), **SoundBrowserDataGet** |
| Sound Browser – Jingles, CLX, Voice, Wavs, Info | modSoundBrowser_DataGet | MainView (tabs), **SoundBrowserDataGet** |
| MAM / Metadata editor | DialogMetaData, ComUsers_Permissions_Extract_12_MAM | MetadataEditorWindow, **MAMDataGet** |
| Jingle Palette (basic) | 42JinglePalette, DialogJinglePalette | JinglePaletteView, JinglePaletteViewModel |
| Splash / progress | Own_ProgressBar | SplashScreen, SplashScreenViewModel |
| Error logging | ErrorLogWrite | **SoundBrowserErrorLog** |
| **Own definitions** | modOwn_Definitions | **SurferOwnDefinitions** (Services) |
| **INI / config** | ComININews, kernel32 INI | **ConfigService**, **ConfigGlobals** (cross-platform file INI) |
| **Settings** | ComSettings, ComSettings_Player | **SettingsService**, **SettingsViewModel**, **SettingsWindow** |
| **Own functions** | Own_Functions | **SurferOwnFunctions** (ClearHunText, CopyFile, CheckNumeric, GetAvailableElement*, etc.) |
| **Playlist Editor** (skeleton) | ComEvents_PlaylistEditor, Playflex_getPlaylistWhere | PlaylistEditorWindow, **PlaylistEditorViewModel** – opened from Tools menu |
| **Fade Editor** (skeleton) | FadeEditor_Common_* | FadeEditorWindow, **FadeEditorViewModel** – opened from Tools menu |
| **Cue Editor** (skeleton) | 42NetCueEditor, ComCueEditor_* | CueEditorWindow, **CueEditorViewModel** – opened from Tools menu |
| **Rec Editor** (skeleton) | 42RecEditor, Receditor | RecEditorWindow, **RecEditorViewModel** – opened from Tools menu |
| **Music Scheduler** (skeleton) | ComUsers_Permissions_Extract_06_MusicScheduler | MusicSchedulerWindow, **MusicSchedulerViewModel** – opened from Tools menu |
| **MetaData Search Form** (skeleton) | 42MetaDataSearchForm | MetaDataSearchWindow, **MetaDataSearchViewModel** – opened from Tools menu |
| **Grouping** (skeleton) | 42NetGrouping, ComGrouping_Layout | GroupingWindow, **GroupingViewModel** – opened from Tools menu |
| **Categorization** (skeleton) | 42NetCategorization | CategorizationWindow, **CategorizationViewModel** – opened from Tools menu |
| **SwitchOut / Copy** (skeleton) | ModSwitchOutCopy | SwitchOutWindow, **SwitchOutViewModel** – opened from Tools menu |
| **Update** (skeleton) | Update, UpdateFormLogic | UpdateWindow, **UpdateViewModel** – opened from Tools menu |

All new windows are opened from the main window **Tools** menu (top bar).

---

## 2. Not implemented in Surfer (Core has, Surfer does not)

### 2.1 Major features (screens / editors)

*Skeleton windows exist for Playlist Editor, Fade Editor, Cue Editor, Rec Editor, Music Scheduler, MetaData Search, Grouping, Categorization, SwitchOut, Update (opened from Tools menu). Full Core logic not yet implemented.*

| Feature | Core files | Description |
|--------|------------|-------------|
| **Playlist Editor** | ComUsers_Permissions_Extract_03_PlaylistEditor, ComEvents_PlaylistEditor, ComPlaylistLayout, Playflex_getPlaylistWhere, PlaylistStatisticSoundSelect | Playlist grid, where-clause, layout, statistics. Skeleton window only; full logic not in Surfer. |
| **Fade Editor** | FadeEditor_Common_*, FadeEditorCommon_Underlay (PFL, waveforms, drop-ins) | Multi-track fade/PFL editor. Skeleton window only; waveforms and full logic not in Surfer. |
| **Cue Editor** | 42NetCueEditor, ComCueEditor_*, CueEditor_PowerIntro, ComCueEditor_Loop24 | Cue points, loop, power intro. Skeleton window only; full logic not in Surfer. |
| **Rec Editor** | 42RecEditor, Receditor, ComRecEditor_* | Recording editor. Skeleton window only; full logic not in Surfer. |
| **Music Scheduler** | ComUsers_Permissions_Extract_06_MusicScheduler, Common_Internationalisation_MusicScheduler* | Scheduler permissions and i18n. Skeleton window only; full logic not in Surfer. |
| **Commercials** | ComUsers_Permissions_Extract_08_Commercials | Commercials permissions. No Commercials module in Surfer. |
| **News** | ComUsers_Permissions_Extract_09_News, ComInternetNews, Common_Internationalisation_News* | News and internet news. No News module in Surfer. |
| **Simple CLX (editor)** | ComUsers_Permissions_Extract_10_SimpleCLX | Simple CLX permissions/editor. Surfer has CLX in Sound Browser only, no dedicated Simple CLX editor. |
| **Player Screen** | PlayerScreen (modPlayerScreen – resolution, screen layout) | Player UI / resolution. No Player screen in Surfer. |
| **MetaData Search Form** | 42MetaDataSearchForm | Dedicated metadata search form. Skeleton window only; full form not in Surfer. |
| **Grouping** | 42NetGrouping, ComGrouping_Layout | Grouping UI. Skeleton window only; full logic not in Surfer. |
| **Categorization** | 42NetCategorization | Categorization UI. Skeleton window only; full logic not in Surfer. |
| **Song Database (form)** | 42SongDatabase | Song database form. Surfer has data layer (D42DataService), no dedicated form. |
| **Database (form)** | 42Database, 42NETDatabase | Database form / UI. Surfer has DatabaseService only, no DB admin form. |
| **Update** | Update (UpdateFormLogic) | Update / version form. Skeleton window only; version check logic not in Surfer. |

### 2.2 SwitchOut / Copy / Mixer

| Feature | Core files | Description |
|--------|------------|-------------|
| **SwitchOut / Copy** | SwitchOutCopy (ModSwitchOutCopy – SetRadioArray, InitRadioPathsFlex, FillRadioPathsGrid, GridEditText, GridEditCBO, ProcessCopyAdDispoAndFiles, GetAngleArray_Structures) | Full SwitchOut copy/dispo and file handling. Surfer has Info tab “SwitchOut command” only, no full feature. |
| **Mixer** | MixerOwnSwitchOut, ComMixer, ComMixerAPI | Mixer output and API. No Mixer UI or service in Surfer. |

### 2.3 Settings, skins, system

| Feature | Core files | Description |
|--------|------------|-------------|
| **Settings** | ComSettings, ComSettings_Player, ComSetings2, ComRegionalSettings, ComBassSettings | App/player/regional/BASS settings. No Settings screen in Surfer. |
| **Skins** | ComSkin, ComSkinForm, ComSkinEditor, ComSkinFormEditor | Skins and skin editor. No Skins in Surfer. |
| **System tray / Taskbar** | ComSystray, ComTaskBar | Tray and taskbar integration. Not in Surfer. |
| **Screen / resolution** | ComScreen, PlayerScreen (Change_Resolution, GetScreenResolutionPlayer) | Screen metrics and player resolution. Not in Surfer. |

### 2.4 Audio / BASS

| Feature | Core files | Description |
|--------|------------|-------------|
| **BASS integration** | ComBass*, bass.cs, Bass24, bassmix, ComBassAsio24, Com24Wasapi, Com24Flac, ComBassEnc24, ComBassMix24, ComBassSynth | Full BASS usage (devices, ASIO, WASAPI, mix, encode). Surfer references ManagedBass but has no equivalent to Core’s BASS logic. |
| **Waveform drawing** | ComDrawWaveForm, ComDrawWaveForm2, ComDrawWaveForm24, ComDrawWaveFormOld | Waveform draw. Not in Surfer. |
| **Loop** | ComLoop, ComLoop24 | Loop handling. Not in Surfer. |

### 2.5 Users, permissions, activity

| Feature | Core files | Description |
|--------|------------|-------------|
| **Users (DB)** | LoginLogic.GetUser, ReadPermissions (Users / UserPermissions tables) | DB-backed login and permissions. Surfer has LoginDataGet with fixed credentials and bypass; no Users DB. |
| **Permissions (full)** | ComUsers_Permissions_Extract, ComUsers_Permissions_Common, modComUsers_Permissions_Extract_04_Surfer (Sound Browser), _12_MAM, _03_PlaylistEditor, _06_MusicScheduler, _08_Commercials, _09_News, _10_SimpleCLX | Full permission layout per module. Surfer has placeholders (e.g. MAMDataGet); permissions not wired to UI. |
| **User activity / log** | ComUserActivity, ComUserActivityMainStructures, ComUsers_LogEvents, ComUsers_LogPlayer | User activity and log. Not in Surfer. |

### 2.6 Internationalisation, config, utilities

| Feature | Core files | Description |
|--------|------------|-------------|
| **Internationalisation** | Common_Internationalisation_*, Common_Internationalization_* (Surfer, Player, MAM, News, Commercials, MusicScheduler, SimpleCLX, AdminTools, etc.) | Captions and language. Surfer has no i18n layer. |
| **INI / config** | ComININews (e.g. Browser path), LoginLogic.Initialize (INI files) | INI-based config and startup checks. Surfer has no INI-driven config. |
| **Own definitions** | Own_Definitions (defSoundBrowserFontSize, defJingleCartFontSize, defSurferJingles*, defSoundBuffer, defApplication*, etc.) | Global defs for browser, jingle, buffer, app size. Not mirrored in Surfer. |
| **Own functions** | Own_Functions (ClearHunText, CopyFile, CheckNumeric, GetAvailableElement*, etc.) | Helpers for text, file, numeric, arrays. Partially replaceable by BCL; no dedicated Surfer module. |
| **Layout** | LayoutSimpleDispo | Layout logic. Not in Surfer. |
| **Compacting** | CompactingOrder | Compacting order logic. Not in Surfer. |

### 2.7 Other Core modules (not in Surfer)

| Feature | Core files | Description |
|--------|------------|-------------|
| **Message / MsgBox** | Message.cs, MsgBox.cs | WinForms message boxes. Surfer uses Avalonia dialogs. |
| **Translucent** | Translucent (SetLayeredWindowAttributes – Win32) | Window translucency. Win32-only; not in Surfer. |
| **ElasticForms** | ElasticForms | Form sizing. WinForms; not in Surfer. |
| **Dialog** | Dialog.cs | Generic dialog. WinForms; not in Surfer. |
| **Update database** | ComUpdateDatabase | DB update logic. Not in Surfer. |
| **File/network/utils** | ComFileStuffs, ComFileOperations, ComReadWriteAPI, ComNetwork, ComFolderBrowse, ComCreateDir, etc. | File/network helpers. Surfer uses standard BCL where needed; no 1:1 module. |
| **Time/calendar** | ComTime, ComTime24, CommonCalendar | Time and calendar. Not in Surfer. |
| **Tags** | ComTags | Tags (e.g. audio). Not in Surfer. |
| **OnAir** | ComOnAirListener, ComOnAirChange | On-air listener/change. Not in Surfer. |
| **Power intro** | ComPowerIntro | Power intro. Not in Surfer. |
| **MMS** | ComMMS, ComMMSCustomDSP, ComMMSOthers | MMS. Not in Surfer. |
| **UAC** | Common_Internationalisation_UAC | UAC/captions. Not in Surfer. |

---

## 3. Summary table

| Category | Not implemented in Surfer |
|----------|----------------------------|
| **Major screens** | Playlist Editor, Fade Editor, Cue Editor, Rec Editor, Music Scheduler, Commercials, News, Simple CLX editor, Player Screen, MetaData Search Form, Grouping, Categorization, Song Database form, Database form, Update |
| **SwitchOut / audio** | Full SwitchOut Copy, Mixer |
| **Settings / system** | Settings, Skins, System tray, Taskbar, Screen/resolution |
| **Audio** | Full BASS integration, Waveform drawing, Loop |
| **Users** | Users DB login, Full permissions wiring, User activity/log |
| **i18n / config** | Internationalisation, INI config, Own definitions/functions, Layout, Compacting |
| **Other** | Message/MsgBox (replaced by Avalonia), Translucent, ElasticForms, Dialog, Update DB, various Com* utils, Time/calendar, Tags, OnAir, Power intro, MMS, UAC |

---

## 4. Suggested implementation order (if aligning with Core)

1. **Playlist Editor** – **Done.** PlaylistEditorDataService (d42Playlist, GetPlaylistWhere), grid + where-clause UI.
2. **Settings** – **Done.** ComSettings_Player (station INI, CheckStationSettings), player path, Reload/Save.
3. **Users DB + permissions** – **Done.** LoginDataGet: TryGetUserFromDatabase, CurrentUserId/CurrentLogin, ReadPermissions(JobID=2). PermissionsService.HasSurferAccess, ReadPermission.
4. **Fade Editor** – **Done (UI).** Tracks list, PFL checkbox, waveform placeholder.
5. **Cue Editor** – **Done (UI).** Cue points list, Loop In/Out, Power intro checkbox.
6. **SwitchOut Copy** – **Done.** SwitchOutDataService: GetRadioList (d42Structure.strRadios), ProcessCopyDispo (create paths). Tools → SwitchOut.
7. **Music Scheduler, Commercials, News** – **Done (skeletons).** Music Scheduler, Commercials, News windows + menu; per-product logic can be added.
8. **Internationalisation** – **Done.** I18nService: GetCaption(key), GetCaption(key, variables), SetLanguage (English/Hungarian); captions for Login and Settings keys.

---

*Generated by comparing Surfer app (Views, ViewModels, Services) with Core folder (Surfer/Surfer/Core/Migrated).*
