# Surfer vs Core – Alignment Review

This document summarizes the review of Surfer app code against the Core folder (Surfer.Core.LegacyLogic / migrated VB6 logic) and the changes made so that Surfer follows Core logic and coding style while **remaining fully Avalonia-based** (no WinForms, no Windows-only APIs).

---

## 1. What Was Already Aligned (Previous Work)

| Area | Surfer Implementation | Core Reference | Status |
|------|------------------------|----------------|--------|
| **Sound Browser – Songs** | `SoundBrowserDataGet` (GetSongCategoryAsync, LoadSongsAsync, SongFlxQuery_Player, SetTableArray_*, GetThis*) | modSoundBrowser_DataGet | ✅ Core-style API + ErrorLogWrite |
| **Sound Browser – Jingles, CLX, Voice, Wavs, Info** | `SoundBrowserDataGet` (GetJingleCategoriesAsync, LoadJinglesAsync, SignalFlxQuery, GetCLXCategoriesAsync, LoadCLXItemsAsync, InitCLXLength, GetVoiceCategoriesAsync, LoadVoiceItemsAsync, GetWavFoldersAsync, LoadWavFilesAsync, GetInfoItems) | modSoundBrowser_DataGet (GetSignalGroups, DataGetSignal, GetCLXGroups, DataGetCLX, GetVoiceGroups, DataGetVoice, flxMp3Path, Info) | ✅ Core-style API + ErrorLogWrite |
| **MAM Dialog** | `MAMDataGet` (LoadAllDropdownDataForMAMAsync, LoadSongDetailForMAMAsync, SetPermissionLayout_12_Mam, GetFirstAvailableFlagButtonByPermission) | DialogMetaData, ComUsers_Permissions_Extract_12_MAM | ✅ Core-style API + ErrorLogWrite |

---

## 2. Changes Made in This Review

### 2.1 Login (Core: Login.cs, ComLogin)

| Before | After |
|--------|--------|
| LoginViewModel: hardcoded admin/admin123, no passwTries, no Core bypass | **LoginDataGet** (Core-style): ProcessLogin(username, password) → (Success, ErrorMessage), passwTries (max 4), admin bypass (password 01101 → admin, 0110101 → admin debug / SkipPreload), try/catch + ErrorLogWrite. |
| No central login logic | LoginViewModel calls LoginDataGet.ProcessLogin; ErrorMessage from result; ResetLoginCheck in ctor. |

- **File added:** `Surfer/Services/LoginDataGet.cs`
- **File updated:** `Surfer/ViewModels/LoginViewModel.cs` (uses LoginDataGet, supports 01101/0110101, SkipPreload for 0110101)

### 2.2 Database Init (Core: 42NETDatabase, ComDB)

| Before | After |
|--------|--------|
| DatabaseService and App did not log failures in Core style | **DatabaseService.InitializeDatabaseAsync**: catch blocks call SoundBrowserErrorLog.ErrorLogWrite("ERR", ...) before returning DatabaseInitResult. |
| App showed dialog on DB failure but did not log | **App.axaml.cs**: when !result.Success, calls SoundBrowserErrorLog.ErrorLogWrite("ERR", "App: Database init failed - ...") before ShowDatabaseFailedAndShutdown. |

- **Files updated:** `Surfer/Services/DatabaseService.cs`, `Surfer/App.axaml.cs`

### 2.3 D42DataService (Core: DB access, ErrorLogWrite pattern)

| Before | After |
|--------|--------|
| catch (Exception ex) { return (list, ex.Message); } – no logging | Every catch that returns (list, ex.Message) or null now calls **SoundBrowserErrorLog.ErrorLogWrite("ERR", "D42DataService: ...")** (or "D42DataService LoadSongDetail: ...") before return. |

- **File updated:** `Surfer/Services/D42DataService.cs`

### 2.4 WavDataService (Core: file access, ErrorLogWrite pattern)

| Before | After |
|--------|--------|
| catch (Exception ex) { return (list, ex.Message); } – no logging | Catch blocks call **SoundBrowserErrorLog.ErrorLogWrite("ERR", "WavDataService LoadFolders/LoadWavFiles: ...")** before return. |

- **File updated:** `Surfer/Services/WavDataService.cs`

---

## 3. Core Logic Preserved, Avalonia Preserved

- **No WinForms / Windows-only code:** All UI remains Avalonia (AXAML, ViewModels, bindings). Core-style layers (LoginDataGet, SoundBrowserDataGet, MAMDataGet, ErrorLogWrite) are data/business logic only.
- **Core patterns used:** try/catch in public methods, ErrorLogWrite(level, message), static helper classes, same method names and flow where applicable (GetSongCategory, ProcessLogin, passwTries, admin bypass, etc.).
- **Database:** Surfer continues to use DatabaseService + D42DataService (SQL Server); Core’s ADO/WinForms UI is not used; only the logic and logging style are aligned.

---

## 4. Summary Table

| Component | Core-style layer | ErrorLogWrite | Notes |
|-----------|------------------|---------------|--------|
| Login | LoginDataGet | ✅ | passwTries (max 4), 01101/0110101, ProcessLogin → (success, errorMessage) |
| Database init | (existing DatabaseService) | ✅ | Log on cancel/SqlException/Exception; App logs on !result.Success |
| Sound Browser (Songs, Jingles, CLX, Voice, Wavs, Info) | SoundBrowserDataGet | ✅ | All tabs use SoundBrowserDataGet |
| MAM Dialog | MAMDataGet | ✅ | Dropdowns + song detail via MAMDataGet |
| D42DataService | (underlying data) | ✅ | All catch blocks log before return |
| WavDataService | (underlying data) | ✅ | Catch blocks log before return |

---

## 5. Possible Future Alignment (Not Done Here)

- **Users table login:** Core LoginLogic.GetUser uses SQL (Users / UserPermissions). Surfer currently uses LoginDataGet with fixed admin/admin123 + 01101/0110101. If a Users DB is added, ProcessLogin can call a DB check and ReadPermissions in the same way as Core.
- **INI file checks:** Core LoginLogic.Initialize checks INI files; Surfer does not. Can be added in a startup layer with ErrorLogWrite if required.
- **Permission flags:** Core MAM uses GlobalPermissions.PERM_APP_12_mam_* for button visibility. MAMDataGet has placeholder permission methods; real permissions can be wired later with Avalonia bindings.
