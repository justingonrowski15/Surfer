using System;
using System.Collections.Generic;
using System.Globalization;
using System.Threading;

namespace Surfer.Services;

/// <summary>
/// Core-style internationalisation (Common_Internationalisation_*, Common_Internationalisation_XML).
/// Load captions by key; default English. Can be extended to load from XML/JSON resources.
/// </summary>
public static class I18nService
{
    private static int _languageIndex = 1; // 0 = Hungarian, default = 1 English
    private static readonly Dictionary<string, string> Captions = new(StringComparer.OrdinalIgnoreCase);

    static I18nService()
    {
        SetLanguageEnglish();
        SetThreadCulture("en-US"); // Default English; DatePicker uses thread culture
    }

    /// <summary>Raised when language is changed so ViewModels can refresh caption bindings.</summary>
    public static event EventHandler? LanguageChanged;

    /// <summary>Language index: 0 = Hungarian, 1 = English (default).</summary>
    public static int LanguageIndex
    {
        get => _languageIndex;
        set
        {
            _languageIndex = value;
            if (value == 0)
            {
                SetLanguageHungarian();
                SetThreadCulture("hu-HU");
            }
            else
            {
                SetLanguageEnglish();
                SetThreadCulture("en-US");
            }
            LanguageChanged?.Invoke(null, EventArgs.Empty);
        }
    }

    /// <summary>Set thread culture so DatePicker and other controls use the app language.</summary>
    private static void SetThreadCulture(string cultureName)
    {
        try
        {
            var culture = new CultureInfo(cultureName);
            Thread.CurrentThread.CurrentCulture = culture;
            Thread.CurrentThread.CurrentUICulture = culture;
        }
        catch
        {
            // Ignore if culture not available
        }
    }

    /// <summary>Get caption by key. Returns key if not found.</summary>
    public static string GetCaption(string key)
    {
        return Captions.TryGetValue(key, out var text) ? text : key;
    }

    /// <summary>Get caption with variable substitution (Core: GetThisLangText). Variables separated by |.</summary>
    public static string GetCaption(string key, string variables)
    {
        var str = GetCaption(key);
        if (string.IsNullOrEmpty(variables)) return str;
        var vars = variables.Split('|');
        for (int i = 0; i < vars.Length; i++)
            str = str.Replace("%(var" + (i + 1) + ")", vars[i], StringComparison.OrdinalIgnoreCase);
        return str.Replace("\\n", Environment.NewLine);
    }

    private static void SetLanguageEnglish()
    {
        Captions.Clear();
        Captions["Login.Title"] = "42NET LOG IN";
        Captions["Login.Name"] = "NAME:";
        Captions["Login.Password"] = "PASSWORD:";
        Captions["Login.UsernameWatermark"] = "Username";
        Captions["Login.PasswordWatermark"] = "Password";
        Captions["Login.SkipPreload"] = "Skip preload";
        Captions["Login.LoginButton"] = "Login";
        Captions["Login.CancelButton"] = "Cancel";
        Captions["Login.Settings"] = "Settings";
        Captions["Login.PleaseUsername"] = "Please enter username.";
        Captions["Login.PleasePassword"] = "Please enter password.";
        Captions["Login.InvalidCredentials"] = "Invalid username or password.";
        Captions["Login.TooManyAttempts"] = "Too many failed attempts. Please try again later.";
        Captions["Login.NoPermission"] = "No permission to use Surfer. Contact administrator.";
        Captions["Settings.ApplicationPath"] = "Application path";
        Captions["Settings.CommonPath"] = "Common path";
        Captions["Settings.Saved"] = "Settings saved.";
        Captions["Surfer.Start.Loading"] = "Loading...";
        Captions["Surfer.Start.ListPerformers"] = "List of performers ...";
        Captions["Surfer.Start.ListSongs"] = "List of songs ...";
        Captions["Surfer.Start.OpeningDatabase"] = "Opening database";
        Captions["Surfer.Start.LoadingPermissions"] = "Loading permissions";
        Captions["Tools.Menu"] = "Tools";
        Captions["Tools.Settings"] = "Settings";
        Captions["Tools.PlaylistEditor"] = "Playlist Editor";
        Captions["Tools.FadeEditor"] = "Fade Editor";
        Captions["Tools.CueEditor"] = "Cue Editor";
        Captions["Tools.RecEditor"] = "Rec Editor";
        Captions["Tools.MusicScheduler"] = "Music Scheduler";
        Captions["Tools.MetaDataSearch"] = "MetaData Search";
        Captions["Tools.Grouping"] = "Grouping";
        Captions["Tools.Categorization"] = "Categorization";
        Captions["Tools.SwitchOut"] = "SwitchOut / Copy";
        Captions["Tools.Commercials"] = "Commercials";
        Captions["Tools.News"] = "News";
        Captions["Tools.Update"] = "Update";
        Captions["Main.Tabs.Songs"] = "Songs";
        Captions["Main.Tabs.Wavs"] = "Wavs";
        Captions["Main.Tabs.Jingles"] = "Jingles";
        Captions["Main.Tabs.CLX"] = "CLX";
        Captions["Main.Tabs.Voice"] = "Voice";
        Captions["Main.Tabs.Info"] = "Info";
        Captions["MAM.NewSong"] = "New song";
        Captions["MAM.Change"] = "Change";
        Captions["MAM.Cancel"] = "Cancel";
        Captions["MAM.Edit"] = "Edit";
        Captions["MAM.Save"] = "Save";
        Captions["MAM.Delete"] = "Delete";
        Captions["MAM.OK"] = "OK";
        Captions["Tools.JinglePalette"] = "Jingle Palette";
        Captions["Main.TopButton.Fade"] = "Fade";
        Captions["Main.TopButton.Rec"] = "Rec";
        Captions["Main.TopButton.Jingle"] = "CART";
        Captions["Main.Search.Watermark"] = "Search";
        Captions["Main.AdvancedSearch"] = "Advanced search";
        Captions["Main.Category"] = "Category";
        Captions["Main.Folders"] = "Folders";
        Captions["Main.JingleCategory"] = "Jingle category";
        Captions["Main.CLXCategory"] = "CLX category";
        Captions["Main.VoiceCategory"] = "Voice category";
        Captions["Main.Order"] = "Order";
        Captions["Main.Reload"] = "Reload";
        Captions["Main.LoadFullList"] = "Load full list";
        Captions["Main.Status"] = "Status";
        Captions["Main.Loading"] = "Loading...";
        Captions["Main.Close"] = "Close";
        Captions["Main.CloseButton"] = "✕ Close";
        Captions["Main.OnAir"] = "ON AIR";

        // MetaData Search
        Captions["MetaDataSearch.Title"] = "MetaData Search";
        Captions["MetaDataSearch.SearchFilters"] = "Search filters";
        Captions["MetaDataSearch.Category"] = "Category";
        Captions["MetaDataSearch.Performer"] = "Performer";
        Captions["MetaDataSearch.TitleLabel"] = "Title";
        Captions["MetaDataSearch.Version"] = "Version";
        Captions["MetaDataSearch.ShortInfo"] = "Short info";
        Captions["MetaDataSearch.YearRange"] = "Year range";
        Captions["MetaDataSearch.YearFrom"] = "From (e.g. 2020)";
        Captions["MetaDataSearch.YearTo"] = "To (e.g. 2025)";
        Captions["MetaDataSearch.RecordDate"] = "Record date";
        Captions["MetaDataSearch.UseRecordDate"] = "Filter by record date";
        Captions["MetaDataSearch.Contains"] = "Contains...";
        Captions["MetaDataSearch.Search"] = "Search";
        Captions["MetaDataSearch.Clear"] = "Clear";
        Captions["MetaDataSearch.StatusDefault"] = "Search songs by metadata criteria. Select filters and click Search.";
        Captions["MetaDataSearch.StatusSetFilter"] = "Set at least one filter and try again.";
        Captions["MetaDataSearch.StatusSearching"] = "Searching...";
        Captions["MetaDataSearch.StatusFound"] = "Found %(var1) item(s).";
        Captions["MetaDataSearch.StatusError"] = "Search failed. Please check your filters and try again.";
        Captions["MetaDataSearch.StatusLoadError"] = "Could not load filter options. Search may still work with text fields.";
        Captions["MetaDataSearch.StatusCleared"] = "Filters cleared.";
        Captions["MetaDataSearch.ResultPerformer"] = "Performer";
        Captions["MetaDataSearch.ResultTitle"] = "Title";
        Captions["MetaDataSearch.ResultLength"] = "Length";
        Captions["MetaDataSearch.ResultModified"] = "Modified";

        // Rec Panel (Voice Recorder)
        Captions["RecPanel.SoundTitle"] = "Sound title";
        Captions["RecPanel.New"] = "new";
        Captions["RecPanel.Import"] = "import";
        Captions["RecPanel.Cut"] = "cut";
        Captions["RecPanel.Copy"] = "copy";
        Captions["RecPanel.Paste"] = "paste";
        Captions["RecPanel.Undo"] = "undo";
        Captions["RecPanel.Redo"] = "redo";
        Captions["RecPanel.Save"] = "save";
        Captions["RecPanel.Export"] = "export";
        Captions["RecPanel.ToNew"] = "to new";
        Captions["RecPanel.ZoomIn"] = "zoom";
        Captions["RecPanel.ZoomOut"] = "zoom";
        Captions["RecPanel.ZoomTo"] = "zoom to";
        Captions["RecPanel.Clear"] = "clear";
        Captions["RecPanel.ClearAll"] = "clear all";
        Captions["RecPanel.CloseSelection"] = "close selection";
        Captions["RecPanel.ToAll"] = "to all";
        Captions["RecPanel.All"] = "all";
        Captions["RecPanel.Play"] = "Play";
        Captions["RecPanel.Stop"] = "Stop";
        Captions["RecPanel.Pause"] = "Pause";
        Captions["RecPanel.Record"] = "Record";
        Captions["RecPanel.SkipBackward"] = "Skip backward to start";
        Captions["RecPanel.SkipForward"] = "Skip forward to end";
        Captions["RecPanel.Rewind"] = "Rewind";
        Captions["RecPanel.FastForward"] = "Fast forward";
        Captions["RecPanel.Cue"] = "CUE";
        Captions["RecPanel.MarkIn"] = "Mark In";
        Captions["RecPanel.MarkOut"] = "Mark Out";
        Captions["RecPanel.ContinueRecording"] = "continue recording";
        Captions["RecPanel.NewRecording"] = "new recording";
        Captions["RecPanel.Effects"] = "Effects";
        Captions["RecPanel.Markers"] = "Markers";
        Captions["RecPanel.Volume"] = "Volume";
        Captions["RecPanel.Silence"] = "Silence";
        Captions["RecPanel.EQ"] = "EQ";
        Captions["RecPanel.Tempo"] = "Tempo";
        Captions["RecPanel.Normalize"] = "Normalize";
    }

    private static void SetLanguageHungarian()
    {
        Captions.Clear();
        Captions["Login.Title"] = "42NET BEJELENTKEZÉS";
        Captions["Login.Name"] = "NÉV:";
        Captions["Login.Password"] = "JELSZÓ:";
        Captions["Login.UsernameWatermark"] = "Felhasználónév";
        Captions["Login.PasswordWatermark"] = "Jelszó";
        Captions["Login.SkipPreload"] = "Előbetöltés kihagyása";
        Captions["Login.LoginButton"] = "Bejelentkezés";
        Captions["Login.CancelButton"] = "Mégse";
        Captions["Login.Settings"] = "Beállítások";
        Captions["Login.PleaseUsername"] = "Kérjük, adja meg a felhasználónevet.";
        Captions["Login.PleasePassword"] = "Kérjük, adja meg a jelszót.";
        Captions["Login.InvalidCredentials"] = "Érvénytelen felhasználónév vagy jelszó.";
        Captions["Login.TooManyAttempts"] = "Túl sok sikertelen kísérlet. Próbálja később.";
        Captions["Login.NoPermission"] = "Nincs jogosultsága a Surfer használatához. Forduljon az adminisztrátorhoz.";
        Captions["Settings.ApplicationPath"] = "Alkalmazás útvonal";
        Captions["Settings.CommonPath"] = "Közös útvonal";
        Captions["Settings.Saved"] = "Beállítások mentve.";
        Captions["Surfer.Start.Loading"] = "Betöltés...";
        Captions["Surfer.Start.ListPerformers"] = "Előadók listája ...";
        Captions["Surfer.Start.ListSongs"] = "Dalok listája ...";
        Captions["Surfer.Start.OpeningDatabase"] = "Adatbázis megnyitása";
        Captions["Surfer.Start.LoadingPermissions"] = "Jogosultságok betöltése";
        Captions["Tools.Menu"] = "Eszközök";
        Captions["Tools.Settings"] = "Beállítások";
        Captions["Tools.PlaylistEditor"] = "Lejátszási lista szerkesztő";
        Captions["Tools.FadeEditor"] = "Átvezetés szerkesztő";
        Captions["Tools.CueEditor"] = "Cue szerkesztő";
        Captions["Tools.RecEditor"] = "Felvétel szerkesztő";
        Captions["Tools.MusicScheduler"] = "Zenei ütemező";
        Captions["Tools.MetaDataSearch"] = "Metaadat keresés";
        Captions["Tools.Grouping"] = "Csoportosítás";
        Captions["Tools.Categorization"] = "Kategorizálás";
        Captions["Tools.SwitchOut"] = "SwitchOut / Másolás";
        Captions["Tools.Commercials"] = "Reklámok";
        Captions["Tools.News"] = "Hírek";
        Captions["Tools.Update"] = "Frissítés";
        Captions["Main.Tabs.Songs"] = "Dalok";
        Captions["Main.Tabs.Wavs"] = "Wav";
        Captions["Main.Tabs.Jingles"] = "Szignálok";
        Captions["Main.Tabs.CLX"] = "CLX";
        Captions["Main.Tabs.Voice"] = "Voice";
        Captions["Main.Tabs.Info"] = "Info";
        Captions["MAM.NewSong"] = "Új dal";
        Captions["MAM.Change"] = "Változtatás";
        Captions["MAM.Cancel"] = "Mégse";
        Captions["MAM.Edit"] = "Szerkesztés";
        Captions["MAM.Save"] = "Mentés";
        Captions["MAM.Delete"] = "Törlés";
        Captions["MAM.OK"] = "OK";
        Captions["Tools.JinglePalette"] = "Szignál paletta";
        Captions["Main.TopButton.Fade"] = "Átvezetés";
        Captions["Main.TopButton.Rec"] = "Felvétel";
        Captions["Main.TopButton.Jingle"] = "CART";
        Captions["Main.Search.Watermark"] = "Keresés";
        Captions["Main.AdvancedSearch"] = "Részletes keresés";
        Captions["Main.Category"] = "Kategória";
        Captions["Main.Folders"] = "Mappák";
        Captions["Main.JingleCategory"] = "Szignál kategória";
        Captions["Main.CLXCategory"] = "CLX kategória";
        Captions["Main.VoiceCategory"] = "Voice kategória";
        Captions["Main.Order"] = "Rendezés";
        Captions["Main.Reload"] = "Újratöltés";
        Captions["Main.LoadFullList"] = "Teljes lista betöltése";
        Captions["Main.Status"] = "Állapot";
        Captions["Main.Loading"] = "Betöltés...";
        Captions["Main.Close"] = "Bezárás";
        Captions["Main.CloseButton"] = "✕ Bezárás";
        Captions["Main.OnAir"] = "ADÁS";

        // MetaData Search
        Captions["MetaDataSearch.Title"] = "Metaadat keresés";
        Captions["MetaDataSearch.SearchFilters"] = "Keresési szűrők";
        Captions["MetaDataSearch.Category"] = "Kategória";
        Captions["MetaDataSearch.Performer"] = "Előadó";
        Captions["MetaDataSearch.TitleLabel"] = "Cím";
        Captions["MetaDataSearch.Version"] = "Verzió";
        Captions["MetaDataSearch.ShortInfo"] = "Rövid infó";
        Captions["MetaDataSearch.YearRange"] = "Év tartomány";
        Captions["MetaDataSearch.YearFrom"] = "Tól (pl. 2020)";
        Captions["MetaDataSearch.YearTo"] = "Ig (pl. 2025)";
        Captions["MetaDataSearch.RecordDate"] = "Felvétel dátuma";
        Captions["MetaDataSearch.UseRecordDate"] = "Szűrés felvétel dátuma szerint";
        Captions["MetaDataSearch.Contains"] = "Tartalmazza...";
        Captions["MetaDataSearch.Search"] = "Keresés";
        Captions["MetaDataSearch.Clear"] = "Törlés";
        Captions["MetaDataSearch.StatusDefault"] = "Keresés metaadat szűrőkkel. Válasszon szűrőket és kattintson a Keresésre.";
        Captions["MetaDataSearch.StatusSetFilter"] = "Állítson be legalább egy szűrőt.";
        Captions["MetaDataSearch.StatusSearching"] = "Keresés...";
        Captions["MetaDataSearch.StatusFound"] = "%(var1) találat.";
        Captions["MetaDataSearch.StatusError"] = "Keresés sikertelen. Ellenőrizze a szűrőket.";
        Captions["MetaDataSearch.StatusLoadError"] = "Szűrő lista betöltése sikertelen. A szöveges mezőkkel még lehet keresni.";
        Captions["MetaDataSearch.StatusCleared"] = "Szűrők törölve.";
        Captions["MetaDataSearch.ResultPerformer"] = "Előadó";
        Captions["MetaDataSearch.ResultTitle"] = "Cím";
        Captions["MetaDataSearch.ResultLength"] = "Hossz";
        Captions["MetaDataSearch.ResultModified"] = "Módosítva";

        // Rec Panel (Voice Recorder)
        Captions["RecPanel.SoundTitle"] = "Hanganyag címe";
        Captions["RecPanel.New"] = "új";
        Captions["RecPanel.Import"] = "importál";
        Captions["RecPanel.Cut"] = "vágás";
        Captions["RecPanel.Copy"] = "másolás";
        Captions["RecPanel.Paste"] = "beillesztés";
        Captions["RecPanel.Undo"] = "visszavonás";
        Captions["RecPanel.Redo"] = "mégis";
        Captions["RecPanel.Save"] = "mentés";
        Captions["RecPanel.Export"] = "exportál";
        Captions["RecPanel.ToNew"] = "új fájlba";
        Captions["RecPanel.ZoomIn"] = "nagyítás";
        Captions["RecPanel.ZoomOut"] = "kicsinyítés";
        Captions["RecPanel.ZoomTo"] = "nagyítás erre";
        Captions["RecPanel.Clear"] = "törlés";
        Captions["RecPanel.ClearAll"] = "mind törlése";
        Captions["RecPanel.CloseSelection"] = "kijelölés bezárása";
        Captions["RecPanel.ToAll"] = "mindre";
        Captions["RecPanel.All"] = "mind";
        Captions["RecPanel.Play"] = "Lejátszás";
        Captions["RecPanel.Stop"] = "Stop";
        Captions["RecPanel.Pause"] = "Szünet";
        Captions["RecPanel.Record"] = "Felvétel";
        Captions["RecPanel.SkipBackward"] = "Ugrás elejére";
        Captions["RecPanel.SkipForward"] = "Ugrás végére";
        Captions["RecPanel.Rewind"] = "Vissza";
        Captions["RecPanel.FastForward"] = "Előre";
        Captions["RecPanel.Cue"] = "CUE";
        Captions["RecPanel.MarkIn"] = "Kijelölés kezdete";
        Captions["RecPanel.MarkOut"] = "Kijelölés vége";
        Captions["RecPanel.ContinueRecording"] = "felvétel folytatása";
        Captions["RecPanel.NewRecording"] = "új felvétel";
        Captions["RecPanel.Effects"] = "Effektek";
        Captions["RecPanel.Markers"] = "Markerek";
        Captions["RecPanel.Volume"] = "Hangerő";
        Captions["RecPanel.Silence"] = "Szünet";
        Captions["RecPanel.EQ"] = "Hangszín";
        Captions["RecPanel.Tempo"] = "Tempó";
        Captions["RecPanel.Normalize"] = "Normalizál";
    }
}
