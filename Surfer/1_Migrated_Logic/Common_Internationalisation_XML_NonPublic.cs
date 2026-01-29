
using System;
using System.Collections.Generic;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_XML_NonPublic
    {
        public static List<string> languageCodes = new List<string>();
        public static List<string> languageEnglishTitles = new List<string>();

        private static void addThisLanguage(string selCode, string selTitle)
        {
            try
            {
                languageCodes.Add(selCode);
                languageEnglishTitles.Add(selTitle);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"addThisLanguage: {ex.Message} {ex.Message}");
            }
        }

        public static void addAllLanguages()
        {
            try
            {
                addThisLanguage("aa", "Afar");
                addThisLanguage("ab", "Abkhazian");
                addThisLanguage("ae", "Avestan");
                addThisLanguage("af", "Afrikaans");
                addThisLanguage("ak", "Akan");
                addThisLanguage("am", "Amharic");
                addThisLanguage("an", "Aragonese");
                addThisLanguage("ar", "Arabic");
                addThisLanguage("as", "Assamese");
                addThisLanguage("av", "Avaric");
                addThisLanguage("ay", "Aymara");
                addThisLanguage("az", "Azerbaijani");
                addThisLanguage("ba", "Bashkir");
                addThisLanguage("be", "Belarusian");
                addThisLanguage("bg", "Bulgarian");
                addThisLanguage("bh", "Bihari");
                addThisLanguage("bi", "Bislama");
                addThisLanguage("bm", "Bambara");
                addThisLanguage("bn", "Bengali; Bangla");
                addThisLanguage("bo", "Tibetan");
                addThisLanguage("br", "Breton");
                addThisLanguage("bs", "Bosnian");
                addThisLanguage("ca", "Catalan");
                addThisLanguage("ce", "Chechen");
                addThisLanguage("ch", "Chamorro");
                addThisLanguage("co", "Corsican");
                addThisLanguage("cr", "Cree");
                addThisLanguage("cs", "Czech");
                addThisLanguage("cu", "Church Slavic");
                addThisLanguage("cv", "Chuvash");
                addThisLanguage("cy", "Welsh");
                addThisLanguage("da", "Danish");
                addThisLanguage("de", "German");
                addThisLanguage("dv", "Divehi; Maldivian");
                addThisLanguage("dz", "Dzongkha; Bhutani");
                addThisLanguage("ee", "Ɛwɛ");
                addThisLanguage("el", "Greek");
                addThisLanguage("en", "English");
                addThisLanguage("eo", "Esperanto");
                addThisLanguage("es", "Spanish");
                addThisLanguage("et", "Estonian");
                addThisLanguage("eu", "Basque");
                addThisLanguage("fa", "Persian");
                addThisLanguage("ff", "Fulah");
                addThisLanguage("fi", "Finnish");
                addThisLanguage("fj", "Fijian; Fiji");
                addThisLanguage("fo", "Faroese");
                addThisLanguage("fr", "French");
                addThisLanguage("fy", "Western Frisian");
                addThisLanguage("ga", "Irish");
                addThisLanguage("gd", "Scottish Gaelic");
                addThisLanguage("gl", "Galician");
                addThisLanguage("gn", "Guarani");
                addThisLanguage("gu", "Gujarati");
                addThisLanguage("gv", "Manx");
                addThisLanguage("ha", "Hausa");
                addThisLanguage("he", "Hebrew (formerly iw)");
                addThisLanguage("hi", "Hindi");
                addThisLanguage("ho", "Hiri Motu");
                addThisLanguage("hr", "Croatian");
                addThisLanguage("ht", "Haitian; Haitian Creole");
                addThisLanguage("hu", "Hungarian");
                addThisLanguage("hy", "Armenian");
                addThisLanguage("hz", "Herero");
                addThisLanguage("ia", "Interlingua");
                addThisLanguage("id", "Indonesian (formerly in)");
                addThisLanguage("ie", "Interlingue; Occidental");
                addThisLanguage("ig", "Igbo");
                addThisLanguage("ii", "Sichuan Yi; Nuosu");
                addThisLanguage("ik", "Inupiak; Inupiaq");
                addThisLanguage("io", "Ido");
                addThisLanguage("is", "Icelandic");
                addThisLanguage("it", "Italian");
                addThisLanguage("iu", "Inuktitut");
                addThisLanguage("ja", "Japanese");
                addThisLanguage("jv", "Javanese");
                addThisLanguage("ka", "Georgian");
                addThisLanguage("kg", "Kongo");
                addThisLanguage("ki", "Kikuyu; Gikuyu");
                addThisLanguage("kj", "Kuanyama; Kwanyama");
                addThisLanguage("kk", "Kazakh");
                addThisLanguage("kl", "Kalaallisut; Greenlandic");
                addThisLanguage("km", "Central Khmer; Cambodian");
                addThisLanguage("kn", "Kannada");
                addThisLanguage("ko", "Korean");
                addThisLanguage("kr", "Kanuri");
                addThisLanguage("ks", "Kashmiri");
                addThisLanguage("ku", "Kurdish");
                addThisLanguage("kv", "Komi");
                addThisLanguage("kw", "Cornish");
                addThisLanguage("ky", "Kirghiz");
                addThisLanguage("la", "Latin");
                addThisLanguage("lb", "Letzeburgesch; Luxembourgish");
                addThisLanguage("lg", "Ganda");
                addThisLanguage("li", "Limburgish; Limburger; Limburgan");
                addThisLanguage("ln", "Lingala");
                addThisLanguage("lo", "Lao; Laotian");
                addThisLanguage("lt", "Lithuanian");
                addThisLanguage("lu", "Luba-Katanga");
                addThisLanguage("lv", "Latvian; Lettish");
                addThisLanguage("mg", "Malagasy");
                addThisLanguage("mh", "Marshallese");
                addThisLanguage("mi", "Maori");
                addThisLanguage("mk", "Macedonian");
                addThisLanguage("ml", "Malayalam");
                addThisLanguage("mn", "Mongolian");
                addThisLanguage("mo", "Moldavian");
                addThisLanguage("mr", "Marathi");
                addThisLanguage("ms", "Malay");
                addThisLanguage("mt", "Maltese");
                addThisLanguage("my", "Burmese");
                addThisLanguage("na", "Nauru");
                addThisLanguage("nb", "Norwegian Bokmal");
                addThisLanguage("nd", "Ndebele, North");
                addThisLanguage("ne", "Nepali");
                addThisLanguage("ng", "Ndonga");
                addThisLanguage("nl", "Dutch");
                addThisLanguage("nn", "Norwegian Nynorsk");
                addThisLanguage("no", "Norwegian");
                addThisLanguage("nr", "Ndebele, South");
                addThisLanguage("nv", "Navajo; Navaho");
                addThisLanguage("ny", "Chichewa; Nyanja");
                addThisLanguage("oc", "Occitan; Provençal");
                addThisLanguage("oj", "Ojibwa");
                addThisLanguage("om", "(Afan) Oromo");
                addThisLanguage("or", "Oriya");
                addThisLanguage("os", "Ossetian; Ossetic");
                addThisLanguage("pa", "Panjabi; Punjabi");
                addThisLanguage("pi", "Pali");
                addThisLanguage("pl", "Polish");
                addThisLanguage("ps", "Pashto; Pushto");
                addThisLanguage("pt", "Portuguese");
                addThisLanguage("qu", "Quechua");
                addThisLanguage("rm", "Romansh");
                addThisLanguage("rn", "Rundi; Kirundi");
                addThisLanguage("ro", "Romanian");
                addThisLanguage("ru", "Russian");
                addThisLanguage("rw", "Kinyarwanda");
                addThisLanguage("sa", "Sanskrit");
                addThisLanguage("sc", "Sardinian");
                addThisLanguage("sd", "Sindhi");
                addThisLanguage("se", "Northern Sami");
                addThisLanguage("sg", "Sango; Sangro");
                addThisLanguage("si", "Sinhala; Sinhalese");
                addThisLanguage("sk", "Slovak");
                addThisLanguage("sl", "Slovenian");
                addThisLanguage("sm", "Samoan");
                addThisLanguage("sn", "Shona");
                addThisLanguage("so", "Somali");
                addThisLanguage("sq", "Albanian");
                addThisLanguage("sr", "Serbian");
                addThisLanguage("ss", "Swati; Siswati");
                addThisLanguage("st", "Sesotho; Sotho, Southern");
                addThisLanguage("su", "Sundanese");
                addThisLanguage("sv", "Swedish");
                addThisLanguage("sw", "Swahili");
                addThisLanguage("ta", "Tamil");
                addThisLanguage("te", "Telugu");
                addThisLanguage("tg", "Tajik");
                addThisLanguage("th", "Thai");
                addThisLanguage("ti", "Tigrinya");
                addThisLanguage("tk", "Turkmen");
                addThisLanguage("tl", "Tagalog");
                addThisLanguage("tn", "Tswana; Setswana");
                addThisLanguage("to", "Tonga");
                addThisLanguage("tr", "Turkish");
                addThisLanguage("ts", "Tsonga");
                addThisLanguage("tt", "Tatar");
                addThisLanguage("tw", "Twi");
                addThisLanguage("ty", "Tahitian");
                addThisLanguage("ug", "Uighur");
                addThisLanguage("uk", "Ukrainian");
                addThisLanguage("ur", "Urdu");
                addThisLanguage("uz", "Uzbek");
                addThisLanguage("ve", "Venda");
                addThisLanguage("vi", "Vietnamese");
                addThisLanguage("vo", "Volapük; Volapuk");
                addThisLanguage("wa", "Walloon");
                addThisLanguage("wo", "Wolof");
                addThisLanguage("xh", "Xhosa");
                addThisLanguage("yi", "Yiddish (formerly ji)");
                addThisLanguage("yo", "Yoruba");
                addThisLanguage("za", "Zhuang");
                addThisLanguage("zh", "Chinese");
                addThisLanguage("zu", "Zulu");
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"addAllLanguages: {ex.Message} {ex.Message}");
            }
        }

        public static string getThisLanguageNameByCode(string selCode)
        {
            try
            {
                if (languageCodes.Count == 0)
                {
                    return selCode;
                }

                string codeToFind = selCode.ToLower();

                for (int i = 0; i < languageCodes.Count; i++)
                {
                    string thisCode = languageCodes[i].ToLower();
                    if (thisCode == codeToFind)
                    {
                        return languageEnglishTitles[i];
                    }
                }

                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"getThisLanguageNameByCode: {ex.Message} {ex.Message}");
                return string.Empty;
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging functionality
            Console.WriteLine($"[{level}] {message}");
        }
    }
}

