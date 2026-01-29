
using System;
using System.Text;

namespace Surfer.Core.LegacyLogic
{
    public static class modComStringManipulation
    {
        // subroutine to normalize 1 piece of data Capitalize
        //           Inputs:  char label                             10/29/91
        //          Outputs:  Normalized Label
        //
        // Rules Cap char after [ ][>][-][.][/][#][0-9][&][Mc][,][(],[\],[|]
        //       Cap char after [!][@][$][%][^][*][+][=]["]['(not s)]
        //       abbreviations [po][nw][ne][sw][se][ii] are capitalized
        //       abbreviations [st][th][nd][rd][c/o]    are not capitalized
        //               words [of][and]                are not capitalized
        public static string LwrToUpprCase(string edit)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(edit))
                {
                    return edit;
                }

                StringBuilder sb = new StringBuilder(edit + "   "); // end of word match ???
                
                // cap first char
                if (sb.Length > 0)
                {
                    sb[0] = char.ToUpper(sb[0]);
                }

                // PO Box cap
                if (sb.Length >= 3 && sb.ToString().Substring(0, 3) == "Po ")
                {
                    sb[0] = 'P';
                    sb[1] = 'O';
                }

                string b = "NwNeSwSeIi"; // NW NE SW SE II

                // Mc prefix
                if (sb.Length >= 3 && sb.ToString().Substring(0, 2) == "Mc")
                {
                    sb[2] = char.ToUpper(sb[2]);
                }

                // nos 0 - 9
                if (sb.Length >= 2 && sb[0] >= '0' && sb[0] <= '9')
                {
                    sb[1] = char.ToUpper(sb[1]);
                }

                string c = " >-./#&,(!@$%^*+=\\|" + (char)34;

                if (sb.Length >= 2 && c.IndexOf(sb[0]) >= 0)
                {
                    sb[1] = char.ToUpper(sb[1]);
                }

                int i = 1;
                while (i < sb.Length)
                {
                    string editStr = sb.ToString();
                    
                    // Check for directional abbreviations
                    if (i + 1 < sb.Length)
                    {
                        string twoChar = editStr.Substring(i, 2);
                        if (b.IndexOf(twoChar) >= 0)
                        {
                            if (i > 0 && i + 2 < sb.Length && editStr[i - 1] == ' ' && editStr[i + 2] == ' ')
                            {
                                sb[i] = char.ToUpper(sb[i]);
                                sb[i + 1] = char.ToUpper(sb[i + 1]);
                            }
                            i += 2;
                            continue;
                        }
                    }

                    // dont cap word "of"
                    if (i + 3 < sb.Length && editStr.Substring(i, 4) == " of ")
                    {
                        i += 2;
                        goto skipcapchar;
                    }
                    // dont cap word "and"
                    else if (i + 4 < sb.Length && editStr.Substring(i, 5) == " and ")
                    {
                        i += 3;
                        goto skipcapchar;
                    }
                    // dont cap abbrev c/o
                    else if (i + 4 < sb.Length && editStr.Substring(i, 5) == " c/o ")
                    {
                        i += 3;
                        goto skipcapchar;
                    }

                    if (c.IndexOf(editStr[i]) >= 0 && i + 1 < sb.Length)
                    {
                        sb[i + 1] = char.ToUpper(sb[i + 1]);
                    }

                    // O'Malley's
                    if (editStr[i] == '\'' && i + 1 < sb.Length && editStr[i + 1] != 's')
                    {
                        sb[i + 1] = char.ToUpper(sb[i + 1]);
                    }

                    // Mc prefix
                    if (i + 2 < sb.Length && editStr.Substring(i, 2) == "Mc")
                    {
                        sb[i + 2] = char.ToUpper(sb[i + 2]);
                    }

                    // nos 0-9
                    if ("0123456789".IndexOf(editStr[i]) >= 0 && i + 2 < sb.Length)
                    {
                        string a = editStr.Substring(i + 1, 2);
                        if (a != "st" && a != "th" && a != "nd" && a != "rd")
                        {
                            sb[i + 1] = char.ToUpper(sb[i + 1]);
                        }
                    }

                skipcapchar:
                    i++;
                }

                edit = sb.ToString().TrimEnd(); // trim space added earlier

                return edit;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "LwrToUpprCase: " + ex.Message);
                return edit;
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging functionality
            System.Diagnostics.Debug.WriteLine($"{level}: {message}");
        }
    }
}

