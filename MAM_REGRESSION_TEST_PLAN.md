# MAM Regression Test Plan

Date: 2026-02-11

## Preconditions

- Use desktop app build (`Surfer.csproj`).
- Have at least one item of each type: Song, Jingle, CLX, Voice.
- Ensure DB is reachable and writable.

## Smoke Suite

### 1) New Song validation/focus

1. Open MAM and click `New song`.
2. Try Save with missing values.
3. Verify:
   - warning dialog appears
   - first invalid control gets focus
   - field border/message warning appears
4. Fill required fields (`Title`, valid `Path`, allowed extension, `Length` loaded).
5. Save again.
6. Verify success dialog and new song ID assigned.

### 2) New Song persistence

1. Set representative values for mapped fields.
2. Save.
3. Reopen saved item.
4. Verify mapped fields persisted.
5. Verify media file was copied and marker `.mrk` created.

### 3) Existing Song save round-trip

1. Open existing Song.
2. Enter Edit mode.
3. Change fields in these groups:
   - Basic core metadata
   - cue/timing fields
   - volume/BPM
4. Save and reopen.
5. Verify values persisted.

### 4) Existing non-song edit/save

For Jingle:
1. Open Jingle and click Edit.
2. Verify advanced tabs are disabled; Basic data shows Title + Intro.
3. Change Title and Intro (e.g. `00:30.000`), save.
4. Reopen and verify Title and Intro persisted.

For CLX:
1. Open CLX and click Edit.
2. Verify advanced tabs are disabled; Basic data shows Title + Opener, Bed/Loop, Vish, Closer.
3. Change Title and composition fields, save.
4. Reopen and verify Title and composition persisted.

For Voice:
1. Open Voice and click Edit.
2. Verify advanced tabs disabled; only title is editable.
3. Change title and save; reopen and verify persisted.

### 5) Read-only mode behavior

1. Open Song without clicking Edit.
2. Verify input controls are disabled/read-only.
3. Click Edit.
4. Verify controls become editable (Song path).

### 6) Categories/Trash commands

1. Categories:
   - create category
   - delete category
   - verify list refreshes
2. Trash:
   - restore item
   - permanently delete item
   - send expired items
   - verify list refreshes and status feedback.

## Negative Tests

- Use invalid file extension for new song path and confirm validation message.
- Simulate save error (DB unavailable) and confirm error dialog/status message.
- Cancel confirmation dialogs and verify no destructive action occurs.

### 7) Tab-level permissions

1. **Admin / legacy user** (no `mam_XX_*` tab codes in UserPermissions):
   - Open MAM and verify all tabs are enabled for Song, Jingle, CLX, Voice as applicable.
2. **Restricted user** (with specific `mam_00_D`, `mam_01_D` only, e.g. BasicData + Content for Song):
   - Open Song: only BasicData and Content tabs enabled; others disabled.
   - Open Jingle: verify tab mapping respects `mam_00_S`, etc.
3. **Tab switching when current tab not permitted**:
   - User has only Content tab; open Song; if BasicData was active, verify focus switches to first permitted tab (Content).
4. **CLX special mapping**: CLX BasicData = `mam_07_C`, CLX Categories = `mam_08_C`; verify correct tab enable/disable.

### 8) Export metadata

1. Open any item (Song, Jingle, CLX, Voice).
2. Click Export, choose path, save CSV.
3. Verify CSV contains:
   - Basic fields (Item ID, Sound Type, Title, etc.)
   - For Song: Content, SCS, Production, On Air, Connection, Provys tab fields.
   - For Jingle: Jingle Intro (when present).
   - For CLX: CLX Opener, Bed/Loop, Vish, Closer.
4. Verify no crashes; values with commas/quotes are properly escaped.

## Exit Criteria

- No crashes during scenarios above.
- Validation/focus behavior works consistently.
- Mapped fields persist after reopen.
- Jingle Intro and CLX composition persist; Voice remains title-only.
