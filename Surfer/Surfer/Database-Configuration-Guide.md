# Surfer Application - Database Configuration Guide

## Overview

The Surfer application requires **6 main databases** for full functionality. This guide details each database's purpose, structure, configuration, and usage within the Surfer application.

---

## Database Summary

| Database | Access File | SQL Server Name | Password | Primary Purpose |
|----------|-------------|-----------------|----------|-----------------|
| **d42Database** | `42Database.mdb` | `d42Database` | `esabatad` | Songs, Jingles, Voices, Metadata |
| **d42Structure** | `42Structure.mdb` | `d42Structure` | `erutcurts` | User Permissions, Radio Stations, Structures |
| **d42Commercials** | `42Commertials.mdb` | `d42Commercials` | `slaitremmoc` | Commercial/Advertisement Content |
| **d42News** | `42News.mdb` | `d42News` | `swen` | News Feeds, Categories, Scheduling |
| **d42Playlist** | `42Playlist.mdb` | `d42Playlist` | `margorp` | Playlist Management, Program Scheduling |
| **d42AirLog** | `42AirLog.mdb` | `d42AirLog` | `golria` | Air Log Tracking, Selection Tables |

---

## 1. d42Database (Songs/Main Database)

### Purpose
Primary database for audio content metadata including songs, jingles, voices, and all related metadata.

### Key Tables

#### Main Content Tables
- **t42Song** - Songs metadata with extensive fields (200+ metadata fields)
- **t42SongArchive** - Archived songs
- **dt42Jingle** - Jingles metadata
- **dt42JingleArchive** - Archived jingles
- **dt42Voice** - Voice recordings metadata
- **dt42VoiceArchive** - Archived voices
- **dt42Commercials** - Commercials metadata (also in commercials DB)
- **dt42CommercialsArchive** - Archived commercials

#### Metadata Foreign Key Tables
- **tblMDPerformer** - Performers/Artists (ID, title, bio)
- **tblMDAuthor** - Authors/Composers (ID, title, role, bio)
- **tblMDPublisher** - Publishers (ID, title)
- **tblMDLanguage** - Languages (ID, title)
- **tblMDSongCategory** - Song Categories (ID, title, color, shortTitle)
- **tblMDSongStyle** - Musical Styles (ID, title)
- **tblMDSongTempo** - Tempo classifications (ID, title)
- **tblMDSongMood** - Mood classifications (ID, title)

### Key Metadata Fields (t42Song)
Organized by category prefixes:

- **md_00_*** - Basic info (ID, Title, PerfID, Category, Year, etc.)
- **md_01_*** - Contents (Text, Description, Genre, Keywords)
- **md_02_*** - MSM/Contributor info (Contributor, Cast)
- **md_03_*** - Production (RecordDate, Source, Quality, etc.)
- **md_04_*** - On-Air tracking (FirstDate, LastDate, RadioID)
- **md_05_*** - Contact/Rights (ContactType, Rights, Permissions)
- **md_06_*** - Remarks (JobNumber, AdditionalInfo, EventsLog)
- **md_07_*** - Songs/Jingles specific (StartCue, Intro1-4, FadeIn/Out, Loop, BPM, Style, etc.)
- **md_08_*** - Commercials specific (VoiceCommand)

### Usage in Surfer
- **Sound Browser** - Browse and search songs, jingles, voices
- **Metadata Editor** - Edit song metadata, performers, authors
- **Categorization** - Manage song categories and classifications
- **Archiving** - Archive/restore songs and jingles
- **Search & Filter** - Advanced search with metadata filters

### Configuration
```ini
Path: {CommonPath}\database\42Database.mdb
SQL Server: d42Database
Password: esabatad (reversed: "database")
Connection: "songs" or "song"
```

---

## 2. d42Structure (Structures Database)

### Purpose
Manages organizational structure, user permissions, radio stations, and system configuration.

### Key Tables

#### Structure Tables
- **strRadios** - Radio station definitions (ID, Title, ShTitle)
- **strLicenceInfo** - License information (customerNR, created, computer)
- **strUserGroups** - User group definitions
- **strUsers** - User accounts
- **strPermissions** - Permission matrix for users/groups

#### Selection Tables
- **selector_{radio}_song** - Song selections per radio
- **selector_{radio}_performer** - Performer selections per radio

### Usage in Surfer
- **User Management** - User authentication and permissions
- **Radio Station Management** - Configure radio stations
- **Permission System** - Control access to features
- **User Activity Logging** - Track user actions
- **Station-Specific Selections** - Manage selections per radio station

### Configuration
```ini
Path: {CommonPath}\database\42Structure.mdb
SQL Server: d42Structure
Password: erutcurts (reversed: "structure")
Connection: "structure" or "structures"
```

---

## 3. d42Commercials (Commercials Database)

### Purpose
Manages commercial/advertisement content and scheduling.

### Key Tables
- **dt42Commercials** - Commercial metadata
- **dt42CommercialsArchive** - Archived commercials
- **Commercial-specific fields** - VoiceCommand, scheduling fields

### Usage in Surfer
- **Commercial Browser** - Browse and search commercials
- **Commercial Scheduling** - Schedule commercials in playlists
- **Commercial Metadata** - Manage commercial information
- **Radio-Specific Fields** - dCommand{radioID}, dPiece{radioID} fields per radio

### Configuration
```ini
Path: {CommonPath}\database\42Commertials.mdb
SQL Server: d42Commercials
Password: slaitremmoc (reversed: "commercials")
Connection: "commercials"
Note: File name has typo "Commertials" (not "Commercials")
```

---

## 4. d42News (News Database)

### Purpose
Manages news feeds, categories, scheduling, and news content.

### Key Tables
- **t42NewsFeeds** - News feed definitions
- **t42NewsFeedsArchive** - Archived news feeds
- **t42NewsDispo** - News disposition/scheduling
- **t42NewsDispoArchive** - Archived news disposition
- **t42NewsCategories** - News categories
- **t42NewsSubCategories** - News subcategories
- **t42NewsInBlocks** - News block definitions
- **t42NewsInBlockItems** - Items within news blocks
- **t42Readers** - News reader definitions
- **t42NewsOptions** - News configuration options

### Usage in Surfer
- **News Browser** - Browse and search news items
- **News Scheduling** - Schedule news in playlists
- **News Categories** - Organize news by categories
- **News Blocks** - Create news block templates
- **News Reader Management** - Assign readers to news items

### Configuration
```ini
Path: {CommonPath}\database\42News.mdb
SQL Server: d42News
Password: swen (reversed: "news")
Connection: "news"
```

---

## 5. d42Playlist (Playlist Database)

### Purpose
Manages playlists, program scheduling, and playlist items.

### Key Tables

#### Program/Playlist Tables
- **Program tables** (dynamically named) - Playlist items with 83+ fields
  - Fields include: Flag_01, PlayTitle_02, ID_34, PerfID_20, Category_19
  - PlayLength_21, StartCue_22, FadeIn_29, FadeOut_30
  - ClxItems_35, ClxCompilation_36, PlayMode_38
  - SignalTitle_45, SignalMsLength_46, etc.

### Program Table Key Fields
- **Basic Info**: Flag_01, PlayTitle_02, ID_34, Path_17
- **Playback**: PlayLength_21, StartCue_22, FadeIn_29, FadeOut_30
- **Cues**: Intro1_24, Intro2_25, Loop1_23, Loop2_27, NextStart_26
- **Volume**: Volume_18, ClxVolume_53, Duck_55
- **Metadata**: Category_19, PerfID_20, PerfID2_39
- **Signals**: SignalTitle_45, SignalMsLength_46, SignalVolume_49
- **Scheduling**: PlayListDay_76, PlayListHour_77, PlayListOrder_78
- **Commands**: DropInCommand_79, SlideCommandX_80, SlideCommandY_81

### Usage in Surfer
- **Playlist Editor** - Create and edit playlists
- **Program Scheduling** - Schedule programs and items
- **Playlist Management** - Organize playlists by day/hour
- **Item Insertion** - Add songs, jingles, commercials, news to playlists
- **Template Management** - Create playlist templates

### Configuration
```ini
Path: {CommonPath}\database\42Playlist.mdb
SQL Server: d42Playlist
Password: margorp (reversed: "program")
Connection: "playlist"
```

---

## 6. d42AirLog (Air Log Database)

### Purpose
Tracks what has been played on-air, selection tables, and air log history.

### Key Tables

#### Air Log Tables
- **air_{radio}_song** - Songs played on-air per radio station
- **air_{radio}_performer** - Performers played on-air per radio
- **air_{radio}_comm** - Commercials played on-air
- **air_{radio}_jingle** - Jingles played on-air
- **air_{radio}_voice** - Voices played on-air

### Usage in Surfer
- **Air Log Tracking** - Track what has been played
- **Selection Management** - Manage selection tables per radio
- **Play History** - View play history and statistics
- **Rotation Control** - Control song rotation based on air log
- **Reporting** - Generate reports on air play

### Configuration
```ini
Path: {CommonPath}\database\42AirLog.mdb
SQL Server: d42AirLog
Password: golria (reversed: "airlog")
Connection: "airlog"
```

---

## Database Relationships

### Primary Relationships

```
d42Database (Songs)
    ├── t42Song → PerfID_20 → tblMDPerformer
    ├── t42Song → md_00_Author1/2/3 → tblMDAuthor
    ├── t42Song → md_00_Publisher → tblMDPublisher
    ├── t42Song → md_00_Language → tblMDLanguage
    └── t42Song → md_07_PrimCat → tblMDSongCategory

d42Playlist
    ├── Program Tables → ID_34 → d42Database.t42Song
    ├── Program Tables → PerfID_20 → d42Database.tblMDPerformer
    └── Program Tables → Category_19 → d42Database.tblMDSongCategory

d42Structure
    ├── strUsers → User Groups → strPermissions
    └── strRadios → Selection Tables → d42AirLog

d42AirLog
    ├── air_{radio}_song → ID → d42Database.t42Song
    └── air_{radio}_performer → PerfID → d42Database.tblMDPerformer
```

---

## Configuration Files

### Database Settings File
**Location**: `{CommonPath}\data\42SettingsDatabase.ini`

```ini
[Database]
Mode=mssql                    ; or "access"
Server=YourServerName
Instance=YourInstanceName
MasterLogin=sa
MasterPassword=YourPassword
```

### Common Path Configuration
**Location**: `C:\ProgramData\42NET\localsettings\42Player.ini`

```ini
[Common]
CommonPath=C:\NET42\42NET\
```

---

## Connection Strings

### SQL Server Mode
```
Provider=SQLNCLI10;
Data Source={Server}\{Instance};
Initial Catalog={DatabaseName};
MARS Connection=True;
Persist Security Info=False;
User Id=d42user;
Password=123456
```

### Access Mode
```
Provider=Microsoft.Jet.OLEDB.4.0;
Data source={Path}\{DatabaseFile}.mdb;
Jet OLEDB:Database Password={Password}
```

---

## Database Passwords (Reversed)

All database passwords are reversed words:
- `esabatad` = "database" reversed
- `erutcurts` = "structure" reversed
- `slaitremmoc` = "commercials" reversed
- `swen` = "news" reversed
- `margorp` = "program" reversed
- `golria` = "airlog" reversed

---

## Usage Patterns in Surfer

### 1. Application Startup
1. Reads `42SettingsDatabase.ini` to determine database mode
2. Initializes connections to all 6 databases
3. Validates database accessibility
4. Loads user permissions from `d42Structure`
5. Loads radio station configuration

### 2. Sound Browsing
- Queries `d42Database` for songs/jingles/voices
- Joins with metadata tables (performers, authors, categories)
- Filters by category, performer, style, etc.

### 3. Playlist Management
- Reads/writes to `d42Playlist` program tables
- References `d42Database` for song metadata
- Updates `d42AirLog` when items are played

### 4. User Operations
- Authenticates against `d42Structure.strUsers`
- Checks permissions from `d42Structure.strPermissions`
- Logs activities to `d42Structure` activity tables

### 5. News/Commercial Management
- Manages content in `d42News` and `d42Commercials`
- Schedules items in `d42Playlist`
- Tracks air play in `d42AirLog`

---

## Required Database Files

### For Access Mode
All files must exist in `{CommonPath}\database\`:
- ✅ `42Database.mdb`
- ✅ `42Structure.mdb`
- ✅ `42Commertials.mdb` (note spelling)
- ✅ `42News.mdb`
- ✅ `42Playlist.mdb`
- ✅ `42AirLog.mdb`

### For SQL Server Mode
All databases must exist on SQL Server:
- ✅ `d42Database`
- ✅ `d42Structure`
- ✅ `d42Commercials`
- ✅ `d42News`
- ✅ `d42Playlist`
- ✅ `d42AirLog`

---

## Troubleshooting

### Common Issues

1. **Database Not Found**
   - Check `CommonPath` in `42Player.ini`
   - Verify database files exist in `{CommonPath}\database\`
   - Check file permissions

2. **Connection Failed**
   - Verify SQL Server is running (if using SQL mode)
   - Check connection string in `42SettingsDatabase.ini`
   - Verify user credentials (d42user / 123456)

3. **Password Errors**
   - Verify database passwords match (reversed words)
   - Check if database was created with different password

4. **Missing Tables**
   - Run database creation scripts
   - Check `ComDB_CreateDatabase.cs` for table creation queries

---

## Summary

The Surfer application requires **all 6 databases** to function properly:

1. **d42Database** - Core content (songs, jingles, voices, metadata)
2. **d42Structure** - System structure (users, permissions, radios)
3. **d42Commercials** - Commercial content
4. **d42News** - News content and scheduling
5. **d42Playlist** - Playlist and program management
6. **d42AirLog** - Air log tracking and history

Each database serves a specific purpose and they work together to provide the complete Surfer functionality. Missing any database will result in limited functionality or errors in the corresponding features.
