```csharp
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_MetaData
    {
        public static string[] sysCaptions_common_metadata = new string[301];

        public static void setLanguageMetadata_English()
        {
            try
            {
                // role cbo
                sysCaptions_common_metadata[0] = modCommon_Internationalisation_Expression.sysCaptions_common_expression[6];
                sysCaptions_common_metadata[1] = "Male perfomer";
                sysCaptions_common_metadata[2] = "Female performer";
                sysCaptions_common_metadata[3] = "Duet";
                sysCaptions_common_metadata[4] = "Group";
                sysCaptions_common_metadata[5] = "Instrumental";
                
                sysCaptions_common_metadata[6] = "Acapella";
                sysCaptions_common_metadata[7] = "Mixed chorus";
                sysCaptions_common_metadata[8] = "Piano";
                
                sysCaptions_common_metadata[20] = "Title";
                sysCaptions_common_metadata[21] = "ID";
                sysCaptions_common_metadata[22] = "Sound type";
                sysCaptions_common_metadata[23] = "State";
                sysCaptions_common_metadata[24] = "Created";
                sysCaptions_common_metadata[25] = "Modified";
                
                sysCaptions_common_metadata[26] = "Song";
                sysCaptions_common_metadata[27] = "Jingle";
                sysCaptions_common_metadata[28] = "CLX";
                sysCaptions_common_metadata[29] = "Voice";
                sysCaptions_common_metadata[30] = "Commercials";
                
                sysCaptions_common_metadata[31] = "Basic data";
                sysCaptions_common_metadata[32] = "Properties";
                sysCaptions_common_metadata[33] = "Content";
                sysCaptions_common_metadata[34] = "SCS";
                sysCaptions_common_metadata[35] = "Production";
                sysCaptions_common_metadata[36] = "On air";
                sysCaptions_common_metadata[37] = "Connection";
                sysCaptions_common_metadata[38] = "Remark";
                sysCaptions_common_metadata[39] = "Categories";
                
                sysCaptions_common_metadata[40] = "Cue points";
                sysCaptions_common_metadata[41] = "Trash";
                
                sysCaptions_common_metadata[42] = "Properties of song";
                sysCaptions_common_metadata[43] = "Properties of jingle";
                sysCaptions_common_metadata[44] = "Properties of compilation";
                sysCaptions_common_metadata[45] = "SCS - (Staff, Cast, Speakers)";
                sysCaptions_common_metadata[46] = "Search";
                sysCaptions_common_metadata[47] = "Search";
                sysCaptions_common_metadata[49] = "Check";
                
                sysCaptions_common_metadata[50] = "New song";
                sysCaptions_common_metadata[51] = "New jingle";
                sysCaptions_common_metadata[52] = "New CLX";
                sysCaptions_common_metadata[53] = "New voice";
                sysCaptions_common_metadata[54] = "New commercial";
                
                sysCaptions_common_metadata[55] = "Change";
                sysCaptions_common_metadata[56] = "Cancel";
                sysCaptions_common_metadata[57] = "Edit";
                sysCaptions_common_metadata[58] = "Save";
                sysCaptions_common_metadata[59] = "Delete";
                sysCaptions_common_metadata[60] = "Modify";
                
                sysCaptions_common_metadata[61] = "Title";
                sysCaptions_common_metadata[62] = "Transl. title";
                sysCaptions_common_metadata[63] = "Altern. title";
                sysCaptions_common_metadata[64] = "Item title";
                sysCaptions_common_metadata[65] = "Classification";
                sysCaptions_common_metadata[66] = "Version";
                sysCaptions_common_metadata[67] = "External ID";
                sysCaptions_common_metadata[68] = "Opus Nr";
                sysCaptions_common_metadata[69] = "Radio station";
                
                sysCaptions_common_metadata[70] = "Category";
                sysCaptions_common_metadata[71] = "Song category";
                sysCaptions_common_metadata[72] = "Jingle category";
                sysCaptions_common_metadata[73] = "CLX category";
                sysCaptions_common_metadata[74] = "Voice category";
                sysCaptions_common_metadata[75] = "Genre";
                sysCaptions_common_metadata[76] = "Style";
                sysCaptions_common_metadata[77] = "Language";
                sysCaptions_common_metadata[78] = "Origin";
                sysCaptions_common_metadata[79] = "Ages";
                
                sysCaptions_common_metadata[80] = "Mttv 83. §";
                sysCaptions_common_metadata[81] = "Community med.";
                sysCaptions_common_metadata[82] = "Own production";
                sysCaptions_common_metadata[83] = "Show type";
                
                sysCaptions_common_metadata[84] = "Sound";
                sysCaptions_common_metadata[85] = "Length";
                sysCaptions_common_metadata[86] = "File length";
                sysCaptions_common_metadata[87] = "Format";
                sysCaptions_common_metadata[88] = "File path";
                sysCaptions_common_metadata[89] = "Year";
                
                sysCaptions_common_metadata[90] = "Original";
                sysCaptions_common_metadata[91] = "Version";
                sysCaptions_common_metadata[92] = "Mix";
                sysCaptions_common_metadata[93] = "Domestic";
                sysCaptions_common_metadata[94] = "Foreign";
                
                sysCaptions_common_metadata[95] = "Performer 1";
                sysCaptions_common_metadata[96] = "Performer 2";
                sysCaptions_common_metadata[97] = "Performer 3";
                sysCaptions_common_metadata[98] = "Additional";
                sysCaptions_common_metadata[99] = "performers";
                
                sysCaptions_common_metadata[100] = "Perform. mode";
                
                sysCaptions_common_metadata[101] = "Album";
                sysCaptions_common_metadata[102] = "Track Nr";
                sysCaptions_common_metadata[103] = "Publisher";
                sysCaptions_common_metadata[104] = "Author 1";
                sysCaptions_common_metadata[105] = "Author 2";
                sysCaptions_common_metadata[106] = "Author 3";
                sysCaptions_common_metadata[107] = "Additional";
                sysCaptions_common_metadata[108] = "authors";
                sysCaptions_common_metadata[109] = "Author role";
                
                sysCaptions_common_metadata[110] = "Published y/d";
                
                sysCaptions_common_metadata[111] = "First day";
                sysCaptions_common_metadata[112] = "Last day";
                sysCaptions_common_metadata[113] = "To delete";
                
                sysCaptions_common_metadata[114] = "gr";
                
                sysCaptions_common_metadata[115] = "Text";
                sysCaptions_common_metadata[116] = "Online picture";
                sysCaptions_common_metadata[117] = "First performer";
                sysCaptions_common_metadata[118] = "Author";
                sysCaptions_common_metadata[119] = "Additional performers";
                
                sysCaptions_common_metadata[120] = "Song/single";
                sysCaptions_common_metadata[121] = "no picture";
                
                sysCaptions_common_metadata[122] = "Genre";
                sysCaptions_common_metadata[123] = "Keywords";
                sysCaptions_common_metadata[124] = "Short info";
                sysCaptions_common_metadata[125] = "Description";
                
                sysCaptions_common_metadata[126] = "Kiemelés";
                sysCaptions_common_metadata[127] = "Fit";
                sysCaptions_common_metadata[128] = "Tempo";
                sysCaptions_common_metadata[129] = "Starting";
                
                sysCaptions_common_metadata[130] = "Ending";
                sysCaptions_common_metadata[131] = "Bpm";
                sysCaptions_common_metadata[132] = "Nincs kiemelve";
                sysCaptions_common_metadata[133] = "HIT 1";
                sysCaptions_common_metadata[134] = "HIT 2";
                sysCaptions_common_metadata[135] = "HIT 3";
                sysCaptions_common_metadata[136] = "Indul";
                sysCaptions_common_metadata[137] = "Nem indul";
                sysCaptions_common_metadata[138] = "Beúszik";
                sysCaptions_common_metadata[139] = "Lezár";
                
                sysCaptions_common_metadata[140] = "Úszik";
                sysCaptions_common_metadata[141] = "Úszva zár";
                
                sysCaptions_common_metadata[142] = "General";
                sysCaptions_common_metadata[143] = "Newsblock";
                sysCaptions_common_metadata[144] = "Commercial break";
                
                sysCaptions_common_metadata[145] = "*Adásban látható";
                sysCaptions_common_metadata[146] = "*Automatikus szerkesztésben";
                sysCaptions_common_metadata[147] = "Day filter";
                sysCaptions_common_metadata[148] = ": Bal duplaklikk: minden óra tiltása / Jobb duplaklikk: minden óra engedélyezése";
                sysCaptions_common_metadata[149] = "Óra: Bal duplaklikk: minden nap tiltása / Jobb duplaklikk: minden nap engedélyezése";
                
                sysCaptions_common_metadata[150] = "disbl. all";
                sysCaptions_common_metadata[151] = "enabl. all";
                
                sysCaptions_common_metadata[152] = "Korhatár nélkül";
                sysCaptions_common_metadata[153] = "Nem közzétehetõ";
                
                sysCaptions_common_metadata[154] = "Engedélyez minden napot és órát?";
                sysCaptions_common_metadata[155] = "Tilt minden napot és órát?";
                
                sysCaptions_common_metadata[156] = "Cue points";
                
                sysCaptions_common_metadata[157] = "CLX title";
                sysCaptions_common_metadata[158] = "Ref. length";
                sysCaptions_common_metadata[159] = "Settings";
                sysCaptions_common_metadata[160] = "Starting jingle";
                
                sysCaptions_common_metadata[161] = "Underlay jingle";
                sysCaptions_common_metadata[162] = "Underlay volume";
                sysCaptions_common_metadata[163] = "Break jingle";
                sysCaptions_common_metadata[164] = "Ending jingle";
                
                sysCaptions_common_metadata[165] = "Starting";
                sysCaptions_common_metadata[166] = "Underlay";
                sysCaptions_common_metadata[167] = "Break";
                sysCaptions_common_metadata[168] = "Ending";
                sysCaptions_common_metadata[169] = "No file found";
                
                sysCaptions_common_metadata[170] = "Közremûködõ";
                sysCaptions_common_metadata[171] = "Közremûködõ";
                sysCaptions_common_metadata[172] = "biográfiai ";
                sysCaptions_common_metadata[173] = "adatai";
                sysCaptions_common_metadata[174] = "Közremûködõ";
                sysCaptions_common_metadata[175] = "szerepe";
                sysCaptions_common_metadata[176] = "Editor";
                sysCaptions_common_metadata[177] = "Editor 2";
                
                sysCaptions_common_metadata[178] = "Cast";
                sysCaptions_common_metadata[179] = "No sound file found in folder";
                
                sysCaptions_common_metadata[180] = "Recording";
                sysCaptions_common_metadata[181] = "Time";
                sysCaptions_common_metadata[182] = "Record place";
                sysCaptions_common_metadata[183] = "Record mode";
                sysCaptions_common_metadata[184] = "Digitalizer";
                sysCaptions_common_metadata[185] = "Módosítás";
                sysCaptions_common_metadata[186] = "Modified";
                sysCaptions_common_metadata[187] = "Mod. place";
                sysCaptions_common_metadata[188] = "Mod. mode";
                sysCaptions_common_metadata[189] = "Modifier";
                
                sysCaptions_common_metadata[190] = "Forrás";
                sysCaptions_common_metadata[191] = "Forráshordozó";
                sysCaptions_common_metadata[192] = "Quality";
                sysCaptions_common_metadata[193] = "MFN azonosító";
                sysCaptions_common_metadata[194] = "Archív objektum";
                sysCaptions_common_metadata[195] = "rögzítõje";
                
                sysCaptions_common_metadata[196] = "Adatfelvitel";
                sysCaptions_common_metadata[197] = "Adatf. helye";
                sysCaptions_common_metadata[198] = "Adatf. módja";
                sysCaptions_common_metadata[199] = "Adatok rögzítõje";
                
                sysCaptions_common_metadata[200] = "Adatok módosítása";
                sysCaptions_common_metadata[201] = "Lektorálá";
                sysCaptions_common_metadata[202] = "Érvényesség";
                sysCaptions_common_metadata[203] = "dátuma";
                sysCaptions_common_metadata[204] = "Szerzõi jog";
                sysCaptions_common_metadata[205] = "lejárati dátuma";
                
                sysCaptions_common_metadata[206] = "Elõadó kép kiválasztása";
                sysCaptions_common_metadata[207] = "Voice kép kiválasztása";
                sysCaptions_common_metadata[208] = "Dal kép kiválasztása";
                sysCaptions_common_metadata[209] = "Elõadó";
                
                sysCaptions_common_metadata[210] = "Elsõ sugárzás dátuma";
                sysCaptions_common_metadata[211] = "Elsõ sugárzás idõpontja";
                sysCaptions_common_
