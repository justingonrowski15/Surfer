# Surfer vs. Core Folder

Quick reference: what each is, how they differ, and how Surfer follows Core logic without using Core code.

---

## What Is What

| | **Surfer (app)** | **Core folder** |
|---|------------------|------------------|
| **Location** | `Surfer/` (Views, ViewModels, Services, App, etc.) | `Surfer/Surfer/Core/Migrated/` |
| **Role** | The running application | Legacy reference / migrated VB6 logic (not compiled) |
| **UI** | **Avalonia** (AXAML, MVVM, cross-platform) | **WinForms** (Form, Control, MessageBox, Windows-only) |
| **Build** | Included in build | **Excluded** from build (`Surfer.csproj` – Compile Remove) |
| **Size** | App + ~6 services + ViewModels + Views | ~264 C# files |

---

## Why Core Code Is Not Used in Surfer

1. **Different UI:** Core uses `System.Windows.Forms`; Surfer uses Avalonia. WinForms and Avalonia cannot be mixed in one app.
2. **Windows-only:** Core uses Win32 (`user32.dll`, `kernel32.dll`, etc.); Surfer targets Windows, macOS, Linux, mobile, browser.
3. **Architecture:** Core is form/code-behind; Surfer is MVVM + services.

So Core is used **only as a reference**: Surfer reimplements the **logic and coding style** in Avalonia and in its own services.

---

## How Surfer Follows Core (Logic & Style Only)

Surfer does **not** reference or compile Core. Instead it has **Core-style layers** in `Surfer/Services/` that mirror Core naming and flow:

| **Area** | **Core (reference)** | **Surfer (implementation)** |
|----------|----------------------|-----------------------------|
| Login | Login.cs, ComLogin (ProcessLogin, passwTries, 01101/0110101) | `LoginDataGet` – ProcessLogin, passwTries (max 4), admin bypass |
| Database init | 42NETDatabase, ComDB | `DatabaseService` – InitializeDatabaseAsync, ErrorLogWrite on failure |
| Sound Browser – Songs | modSoundBrowser_DataGet (GetSongCategory, LoadSongs, SongFlxQuery_Player, SetTableArray_*, GetThis*) | `SoundBrowserDataGet` – GetSongCategoryAsync, LoadSongsAsync, SongFlxQuery_Player, SetTableArray_*, GetThis* |
| Sound Browser – Jingles, CLX, Voice, Wavs, Info | GetSignalGroups, DataGetSignal, GetCLXGroups, DataGetCLX, GetVoiceGroups, DataGetVoice, flxMp3Path, GetInfoItems | `SoundBrowserDataGet` – GetJingleCategoriesAsync, LoadJinglesAsync, SignalFlxQuery, GetCLXCategoriesAsync, LoadCLXItemsAsync, InitCLXLength, GetVoiceCategoriesAsync, LoadVoiceItemsAsync, GetWavFoldersAsync, LoadWavFilesAsync, GetInfoItems |
| MAM dialog | DialogMetaData, ComUsers_Permissions_Extract_12_MAM | `MAMDataGet` – LoadAllDropdownDataForMAMAsync, LoadSongDetailForMAMAsync, SetPermissionLayout_12_Mam |
| Error logging | ErrorLogWrite(level, message) | `SoundBrowserErrorLog.ErrorLogWrite(level, message)`; used in D42DataService, WavDataService, DatabaseService, App |

---

## One-Line Summary

**Surfer** = Avalonia app that implements **Core’s logic and coding style** in its own services (LoginDataGet, SoundBrowserDataGet, MAMDataGet, ErrorLogWrite); **Core folder** = WinForms/Windows reference code, excluded from build.
