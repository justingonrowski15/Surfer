```csharp
using System;
using System.Linq;
using System.Windows.Forms;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDividePerformers
    {
        private static string[] dividerArray;
        private const string collabDividers = "feat feat. ft ft. featuring vs. vs vers vers. versus & , and with pres pres. presents - /";

        public static string GetDividers()
        {
            try
            {
                return collabDividers;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"getDividers: {ex.Message}");
                return string.Empty;
            }
        }

        public static void CreateDivideArray()
        {
            try
            {
                string dividerCommand = collabDividers.Trim().ToLower();

                if (dividerCommand.Length == 0)
                {
                    MessageBox.Show("Adja meg az elválasztókat", "", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                dividerArray = dividerCommand.Split(' ');
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"createDivideArray: {ex.Message}");
            }
        }

        public static bool CheckDividerInString(string selPerformer)
        {
            try
            {
                string selPerformerLCase = selPerformer.Trim().ToLower();
                bool dividerStringFound = false;

                for (int i = 0; i < dividerArray.Length; i++)
                {
                    string selDivider = " " + dividerArray[i].Trim() + " ";
                    if (selDivider == " , ") selDivider = ",";

                    int p = selPerformerLCase.IndexOf(selDivider, StringComparison.Ordinal);

                    if (p >= 0)
                    {
                        dividerStringFound = true;
                        break;
                    }
                }

                return dividerStringFound;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"checkDividerInString: {ex.Message}");
                return false;
            }
        }

        public static string DividePerformer(string selPerformer, string objTextType, object objPerformer1, object objPerformer2, object objPerformer3, object objCollab1, object objCollab2)
        {
            try
            {
                string selPerformerLCase = selPerformer.ToLower();

                CreateDivideArray();

                string performer1 = selPerformer;
                string performer2 = string.Empty;
                string performer3 = string.Empty;
                string collab1 = string.Empty;
                string collab2 = string.Empty;

                int[] foundP = new int[11];
                string[] foundCollab = new string[11];
                int a = 0;

                for (int i = 0; i < dividerArray.Length; i++)
                {
                    string selDivider = " " + dividerArray[i].Trim() + " ";
                    if (selDivider == " , ") selDivider = ",";

                    int p2 = selPerformerLCase.IndexOf(selDivider, StringComparison.Ordinal);

                    if (p2 >= 0)
                    {
                        foundP[a] = p2;
                        foundCollab[a] = selDivider;
                        a++;
                    }
                }

                if (foundP[0] > 0 || foundP[1] > 0)
                {
                    int p2 = foundP[0];
                    collab1 = foundCollab[0];

                    if (foundP[1] > 0 && foundP[1] < foundP[0])
                    {
                        p2 = foundP[1];
                        collab1 = foundCollab[1];
                    }

                    performer1 = selPerformer.Substring(0, p2);
                    performer2 = selPerformer.Substring(p2 + collab1.Length);
                    collab1 = CorrectCollabString(collab1.Trim());

                    for (int j = 0; j < dividerArray.Length; j++)
                    {
                        string selDivider = " " + dividerArray[j].Trim() + " ";
                        if (selDivider == " , ") selDivider = ",";
                        int p3 = performer2.ToLower().IndexOf(selDivider, StringComparison.Ordinal);

                        if (p3 >= 0)
                        {
                            performer3 = performer2.Substring(p3 + selDivider.Length);
                            performer2 = performer2.Substring(0, p3);
                            collab2 = CorrectCollabString(selDivider.Trim());
                            break;
                        }
                    }
                }

                if (objTextType == "caption")
                {
                    ((Control)objPerformer1).Text = performer1.Replace("&", "&&");
                    ((Control)objPerformer2).Text = performer2.Replace("&", "&&");
                    ((Control)objPerformer3).Text = performer3.Replace("&", "&&");
                    ((Control)objCollab1).Text = collab1.Replace("&", "&&");
                    ((Control)objCollab2).Text = collab2.Replace("&", "&&");
                }
                else
                {
                    ((Control)objPerformer1).Text = performer1;
                    ((Control)objPerformer2).Text = performer2;
                    ((Control)objPerformer3).Text = performer3;
                    ((Control)objCollab1).Text = collab1;
                    ((Control)objCollab2).Text = collab2;
                }

                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"DividePerformer: {ex.Message}");
                return string.Empty;
            }
        }

        private static bool CheckWellKnownArtists_WithAnd(string selPerformer)
        {
            try
            {
                string[] knownArtists = new[]
                {
                    "kool & the gang", "kool and the gang", "the good, the bad and dread", "(the) good, the bad and the queen", "touch and go", "touch & go", "jam and spoon", "john & yoko", "wu-2",
                    "ac/dc", "earth , wind & fire", "earth , wind And fire", "eagle-eye cherry", "jazz & az", "jazz&az", "kc & the sunshine band", "kc and the sunshine band",
                    "kartina and the waves", "katrina & the waves", "bon -bon", "amadou & mariam", "anna & the barbies", "anna and the barbies",
                    "baldwin and the whiffles", "baldwin & the whiffles", "bambi & the boys", "bambi and the boys", "barefoot & shitfaced", "barefoot and shitfaced", "bar -kays", "beavis and butt-head", "bill haley & his comets", "bill haley and his comets", "bin -jip",
                    "bird and the bee", "brandy and monica", "brintkley and parker", "sly and robbie", "sly and the family stone", "keyser and shuriken", "sneekie and toyboy", "toots and the maytals", "pumpkin and the profile", "all -stars", "chris joss and his orchestra", "balwin and the whiffles", "les elgart and his orchestra", "herman kelly And life",
                    "dick dale and his del tones", "badmarsh amd shri", "me first and the gimme gimmes", "mcalmont and butler", "dzihan and kamien", "die and skitz", "urban S And bab", "juliette and the licks", "reverend and makers", "kinny and horne",
                    "trolle and siebenhaar", "tegan and sara", "tilly and the wall", "bird and the bee (the)", "rae & christian", "shirley & company", "shirley and company", "ozzy & ol'dirty", "c & c music factory", "tito & tarantula", "eric b & rakim",
                    "bill & ben chapman", "bill & ben baggio", "maceo & the macks", "birds & brass", "bt & the roots", "huey lewis & the news", "huey lewis and the news", "simon & garfunkel", "emerson lake & palmer", "greenboy & quantic", "kraak & smaak", "collén & webb", "kinny & horne", "makossa & megablast",
                    "layo & bushwacka!", "brancaccio & aisher", "palov & mishkin", "bost & bim", "deekline & wizard", "tumi & the volume", "milk and sugar", "milk & sugar", "lola & symbien", "soerii & poolek", "chase & status", "hall & oates", "hall and oates",
                    "istván, a király", "mumm - ra", "runéd.m.c.", "nick cave & the bad seeds", "nick cave and the bad seeds", "vmoto-rock\"",
                    "nitus and the rollin' dice"
                };

                return knownArtists.Contains(selPerformer);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"checkWellKnownArtists_WithAnd: {ex.Message}");
                return false;
            }
        }

        public static string DividePerformer_ByRef(string selPerformer, ref string objPerformer1, ref string objPerformer2, ref string objPerformer3, ref string objCollab1, ref string objCollab2)
        {
            try
            {
                string selPerformerLCase = selPerformer.Trim().ToLower();

                if (CheckWellKnownArtists_WithAnd(selPerformer.ToLower()))
                {
                    objPerformer1 = selPerformer;
                    objPerformer2 = string.Empty;
                    objPerformer3 = string.Empty;
                    objCollab1 = string.Empty;
                    objCollab2 = string.Empty;
                    return string.Empty;
                }

                CreateDivideArray();

                string performer1 = selPerformer;
                string performer2 = string.Empty;
                string performer3 = string.Empty;
                string collab1 = string.Empty;
                string collab2 = string.Empty;

                int[] foundP = new int[11];
                string[] foundCollab = new string[11];
                int a = 0;

                for (int i = 0; i < dividerArray.Length; i++)
                {
                    string selDivider = " " + dividerArray[i].Trim() + " ";
                    if (selDivider == " , ") selDivider = ",";

                    int p2 = selPerformerLCase.IndexOf(selDivider, StringComparison.Ordinal);

                    if (p2 >= 0)
                    {
                        foundP[a] = p2;
                        foundCollab[a] = selDivider;
                        a++;
                    }
                }

                if (foundP[0] > 0 || foundP[1] > 0)
                {
                    int p2 = foundP[0];
                    collab1 = foundCollab[0];

                    if (foundP[1] > 0 && foundP[1] < foundP[0])
                    {
                        p2 = foundP[1];
                        collab1 = foundCollab[1];
                    }

                    performer1 = selPerformer.Substring(0, p2);
                    performer2 = selPerformer.Substring(p2 + collab1.Length);
                    collab1 = CorrectCollabString(collab1.Trim());

                    for (int j = 0; j < dividerArray.Length; j++)
                    {
                        string selDivider = " " + dividerArray[j].Trim() + " ";
                        if (selDivider == " , ") selDivider = ",";
                        int p3 = performer2.ToLower().IndexOf(selDivider, StringComparison.Ordinal);

                        if (p3 >= 0)
                        {
                            performer3 = performer2.Substring(p3 + selDivider.Length);
                            performer2 = performer2.Substring(0, p3);
                            collab2 = CorrectCollabString(selDivider.Trim());
                            break;
                        }
                    }
                }

                objPerformer1 = performer1;
                objPerformer2 = performer2;
                objPerformer3 = performer3;
                objCollab1 = collab1;
                objCollab2 = collab2;

                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"DividePerformer_ByRef: {ex.Message}");
                return string.Empty;
            }
        }

        public static string CorrectCollabString(string selCollab)
        {
            try
            {
                switch (selCollab)
                {
                    case "ft":
                    case "ft.":
                    case "feat":
                    case "featuring":
                        return "feat.";
                    case "vs":
                    case "vers":
                    case "vers.":
                    case "versus":
                        return "vs.";
                    case ",":
                    case "":
                        return string.Empty;
                    default:
                        return selCollab;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"correctCollabString: {ex.Message}");
                return string.Empty;
            }
        }

        public static void FormatTitleFromFileName(Form callerForm, string extractedFileName)
        {
            try
            {
                string performer = string.Empty;
                string title = string.Empty;
                string version = string.Empty;
                string extID = string.Empty;

                DivideText(extractedFileName, defFormatFile_Title, defFormatFile_Version, defFormatFile_ExtID,
                          ref performer, ref title, ref version, ref extID);

                dynamic form = callerForm;
                form.lblSoundPerformer.Text = performer.Trim();
                form.lblSoundPerformer.Tag = performer.Trim();

                if (title.Length > 0)
                {
                    form.lblSoundTitle.Text = title.Trim();
                    form.lblSoundVersion.Text = version.Trim();
                    form.lblSoundExtID.Text = extID.Trim();
                }
                else
                {
                    form.lblSoundTitle.Text = version.Trim();
                    form.lblSoundVersion.Text = string.Empty;
                    form.lblSoundExtID.Text = string.Empty;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"formatTitleFromFileName: {ex.Message}");
            }
        }

        public static string ExtractF(string sFileName)
        {
            try
            {
                string fName = sFileName.ToUpper();
                fName = fName.Replace(".UMX", "");
                fName = fName.Replace(".S44.S44", ".S44");
                fName = fName.Replace(".S48.S44", ".S48");
                fName = fName.Replace(".WAV.S44", ".WAV");
                fName = f
