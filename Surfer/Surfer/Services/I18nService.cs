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

    /// <summary>Language index: 0 = Hungarian, 1 = English (default).</summary>
    public static int LanguageIndex
    {
        get => _languageIndex;
        set { _languageIndex = value; if (value == 0) SetLanguageHungarian(); else SetLanguageEnglish(); }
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
    }
}
