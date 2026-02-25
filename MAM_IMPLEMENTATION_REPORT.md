# MAM Dialog Implementation Report

Date: 2026-02-11

## Scope

This report summarizes the current implementation status of the MAM dialog across:

- UI behavior
- validation/focus flow
- persistence (save/load)
- per sound type behavior (Song, Jingle, CLX, Voice)

## Implemented

### 1) Core dialog behavior

- MAM window/viewmodel wiring is active.
- Sidebar tab switching works.
- Status message + bottom command bar actions are wired.
- Loading overlay and waveform panel are implemented.

### 2) Permissions / flags

- D/S/R/C/V flag visibility driven by permission service.
- Active flag highlight follows `SoundType`.

### 3) New Song flow

- New song import flow works (file picker -> form prefill -> waveform load).
- Required field validation for **limited** set is implemented:
  - `Title`
  - `Path`
  - `PathExtension`
  - `Length`
- On validation failure:
  - warning dialog appears
  - dialog switches to proper tab
  - first invalid control is focused and shaken
  - inline field warning/border state is updated.
- Insert + copy media + marker save + cache/event notifications are implemented.

### 4) Existing Song save

- Existing song uses `UpdateSongFormData` and persists broader core fields when columns exist.
- Mapped update fields include:
  - Basic: title, short info, year, version, performer, publisher, author1, category, style, language, origin, ages, mttv, radio, genre
  - Timing/cues: intro, start cue, end cue, next cue, fade cue, loop start, loop end
  - Audio attrs: length(ms/filelength), volume, bpm
  - Day filter command
- Column-existence checks are used before writing optional fields.

### 5) Existing non-song consistency mode

- For existing `Jingles`/`CLX`/`Voice`, title-only edit mode is enforced in UI:
  - advanced tabs disabled
  - non-title input area blocked
  - title remains the primary editable field for supported save path.

### 6) Categories / Trash

- Commands implemented:
  - new/delete category
  - restore/permanent delete
  - send expired to trash
- Filter change handlers now trigger reload while the tab is active.

### 7) Read-only enforcement

- Major tab content containers bind to global input enablement (`AreAllInputControlsEnabled`).
- Read-only mode now blocks edits more consistently across the dialog.

## Partial / Unimplemented

### A) Full-field DB parity for all tabs (Song)

Implemented: All advanced tab fields (Content, SCS, Production, On Air, Connection, Provys) now load and save to DB via column-existence checks.

### B) Rich metadata persistence for Jingle / CLX / Voice

- **Jingle**: Title + Intro (md_07_Intro1) implemented.
- **CLX**: Title + Opener, Bed/Loop, Vish, Closer (strCLXComp) implemented.
- **Voice**: Title only; no additional metadata columns exposed.

### C) Field-level permissions matrix

- **Flag-level**: D/S/R/C/V visibility implemented.
- **Tab-level**: Per-tab permissions (mam_00_D, mam_01_D, etc.) now enforced. UserPermissions.Command checked. Legacy: users with no mam_XX_* entries get all tabs.

### D) Automated tests

- **Unit tests**: `Surfer.Tests` project with xUnit. `TimeFormatHelper` (26 tests) and `PermissionsService.GetMamTabPermissionCode` (23 tests). Run: `dotnet test Surfer.Tests\Surfer.Tests.csproj`.
- **Manual**: MAM_REGRESSION_TEST_PLAN.md for manual smoke testing.
- **Integration**: No automated DB/integration tests yet.

## Persistence Matrix (Current)

- **Song / Existing**
  - **Persisted**: core metadata listed above + cue/audio fields + filter/radio + all advanced tabs (Content, SCS, Production, On Air, Connection, Provys).
  - **Export**: Export button exports full metadata to CSV (all loaded fields).
- **Song / New**
  - **Persisted**: insert form fields + copied media + marker file + pictures.
  - **Validated pre-save**: limited required fields only.
- **Jingle / Existing**
  - **Persisted**: title + Intro (md_07_Intro1) when column exists.
  - **MAM UI**: Intro field shown in Basic data when SoundType = Jingles.
  - **Validation**: Intro must be MM:SS.mmm format; save blocked if invalid; focus/shake on error.
- **CLX / Existing**
  - **Persisted**: title + composition fields (Opener, Bed/Loop, Vish, Closer) from strCLXComp.
  - **MAM UI**: CLX composition fields shown in Basic data when SoundType = CLX.
- **Voice / Existing**
  - **Persisted**: title (current path).

## Recommended Next Steps

1. ~~Define exact DB mapping table for every visible field~~ – Implemented via column-existence checks.
2. ~~Expand Song update mapping for remaining advanced tabs~~ – Done.
3. ~~Decide whether non-song tabs should be hidden vs disabled~~ – Tabs are hidden when `AreAdvancedTabsEnabled` is false (Jingle/CLX/Voice).
4. Add automated smoke tests (partial: TimeFormatHelper unit tests added) for:
   - new-song required validation
   - existing-song save round-trip on mapped fields
   - non-song title-only behavior.
