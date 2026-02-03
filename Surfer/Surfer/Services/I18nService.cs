using System;
using System.Collections.Generic;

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
            if (value == 0) SetLanguageHungarian(); else SetLanguageEnglish();
            LanguageChanged?.Invoke(null, EventArgs.Empty);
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
        Captions["Main.TopButton.Jingle"] = "Jingle";
        Captions["Main.Search.Watermark"] = "Search";
        Captions["Main.AdvancedSearch"] = "Advanced search";
        Captions["Main.Category"] = "Category";
        Captions["Main.Folders"] = "Folders";
        Captions["Main.JingleCategory"] = "Jingle category";
        Captions["Main.CLXCategory"] = "CLX category";
        Captions["Main.VoiceCategory"] = "Voice category";
        Captions["Main.Order"] = "Order";
        Captions["Main.Reload"] = "Reload";
        Captions["Main.Status"] = "Status";
        Captions["Main.Loading"] = "Loading...";
        Captions["Main.Close"] = "Close";
        Captions["Main.CloseButton"] = "✕ Close";
        Captions["Main.OnAir"] = "ON AIR";
    }

    private static void SetLanguageHungarian()
    {
        Captions.Clear();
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
        Captions["Main.TopButton.Jingle"] = "Szignál";
        Captions["Main.Search.Watermark"] = "Keresés";
        Captions["Main.AdvancedSearch"] = "Részletes keresés";
        Captions["Main.Category"] = "Kategória";
        Captions["Main.Folders"] = "Mappák";
        Captions["Main.JingleCategory"] = "Szignál kategória";
        Captions["Main.CLXCategory"] = "CLX kategória";
        Captions["Main.VoiceCategory"] = "Voice kategória";
        Captions["Main.Order"] = "Rendezés";
        Captions["Main.Reload"] = "Újratöltés";
        Captions["Main.Status"] = "Állapot";
        Captions["Main.Loading"] = "Betöltés...";
        Captions["Main.Close"] = "Bezárás";
        Captions["Main.CloseButton"] = "✕ Bezárás";
        Captions["Main.OnAir"] = "ADÁS";
    }
}
