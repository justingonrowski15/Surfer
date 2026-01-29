# Surfer Database Quick Reference

## All 6 Databases Required ✅

| # | Database | File | SQL Name | Password | Purpose |
|---|----------|------|----------|----------|---------|
| 1 | **d42Database** | `42Database.mdb` | `d42Database` | `esabatad` | Songs, Jingles, Voices, Metadata |
| 2 | **d42Structure** | `42Structure.mdb` | `d42Structure` | `erutcurts` | Users, Permissions, Radios |
| 3 | **d42Commercials** | `42Commertials.mdb` | `d42Commercials` | `slaitremmoc` | Commercials/Ads |
| 4 | **d42News** | `42News.mdb` | `d42News` | `swen` | News Feeds, Categories |
| 5 | **d42Playlist** | `42Playlist.mdb` | `d42Playlist` | `margorp` | Playlists, Programs |
| 6 | **d42AirLog** | `42AirLog.mdb` | `d42AirLog` | `golria` | Air Log, History |

## Key Tables

### d42Database
- `t42Song` - Songs (200+ metadata fields)
- `dt42Jingle` - Jingles
- `dt42Voice` - Voices
- `tblMDPerformer` - Performers
- `tblMDAuthor` - Authors
- `tblMDSongCategory` - Categories

### d42Structure
- `strRadios` - Radio stations
- `strUsers` - User accounts
- `strPermissions` - Permissions
- `strUserGroups` - User groups

### d42Playlist
- `Program` tables - Playlist items (83+ fields)

### d42AirLog
- `air_{radio}_song` - Air log per radio
- `air_{radio}_performer` - Performer air log

## Configuration Path

```
{CommonPath}\database\
```

Where `CommonPath` is defined in:
`C:\ProgramData\42NET\localsettings\42Player.ini`

## Connection Strings

**Access Mode:**
```
Provider=Microsoft.Jet.OLEDB.4.0;
Data source={CommonPath}\database\{File}.mdb;
Jet OLEDB:Database Password={Password}
```

**SQL Server Mode:**
```
Provider=SQLNCLI10;
Data Source={Server}\{Instance};
Initial Catalog={SQLName};
User Id=d42user;
Password=123456
```

## Surfer Features → Databases

| Feature | Primary Database | Secondary Database |
|---------|-----------------|-------------------|
| Sound Browser | d42Database | - |
| User Login | d42Structure | - |
| Playlist Editor | d42Playlist | d42Database |
| News Manager | d42News | d42Playlist |
| Commercial Manager | d42Commercials | d42Playlist |
| Air Log | d42AirLog | d42Database |
| Permissions | d42Structure | - |

## Password Reference (Reversed Words)

- `esabatad` = database
- `erutcurts` = structure  
- `slaitremmoc` = commercials
- `swen` = news
- `margorp` = program
- `golria` = airlog

## Quick Check

To verify all databases are configured:

1. Check `{CommonPath}\database\` folder contains all 6 .mdb files
2. Check `42SettingsDatabase.ini` has correct server/instance
3. Verify SQL Server has all 6 databases (if using SQL mode)
4. Test connection with user `d42user` / password `123456`

---

**Note:** All 6 databases are **REQUIRED** for Surfer to function properly.
