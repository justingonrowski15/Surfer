
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComUseful
    {
        // ## socket commands ##
        // WINSOCK
        //  0       sckClosed       connection closed
        //  1       sckOpen     open
        //  2       sckListening    listening for incoming connections
        //  3       sckConnectionPending    connection pending
        //  4       sckResolvingHost    resolving remote host name
        //  5       sckHostResolved     remote host name successfully resolved
        //  6       sckConnecting       connecting to remote host
        //  7       sckConnected    connected to remote host
        //  8       sckClosing connection Is closing
        //  9       sckError    error occured

        // ## array ##
        // ARRAY
        //   If (Not rdsCommandArray) = True Then
                      
        //   Else

        //   Then

        // ## uniq element in array ##
        private static void AddUniqID(long id, ref List<long> adsIDArray)
        {
            try
            {
                if (adsIDArray == null)
                {
                    adsIDArray = new List<long>();
                }

                if (adsIDArray.Contains(id))
                {
                    System.Diagnostics.Debug.WriteLine("found");
                    return;
                }

                adsIDArray.Add(id);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"AddUniqID: {ex.Message}");
            }
        }

        // ## find string ##
        // InStr(1, strString, "example")
        // C# equivalent: strString.IndexOf("example") + 1

        public static void ImportDataFromText(string fileName)
        {
            try
            {
                int valueInt = 0;
                string valueString = string.Empty;
                string strOut = string.Empty;

                using (StreamReader reader = new StreamReader(fileName))
                {
                    string selLine;
                    while ((selLine = reader.ReadLine()) != null)
                    {
                        selLine = selLine.Trim();

                        // case 1
                        // valueInt = int.Parse(selLine.Substring(0, 4));
                        // valueString = selLine.Substring(4, 40).Trim();
                        // strOut = $"defArray_HU_City({valueInt}) = \"{valueString}\"";

                        // case 2
                        // valueInt = int.Parse(selLine.Substring(0, 4));
                        // valueString = selLine.Substring(40).Trim();
                        // strOut = $"setDefArray_HU_Region({valueInt}) = \"{valueString}\"";

                        // case 3
                        // valueString = selLine.Substring(0, Math.Min(45, selLine.Length)).Trim();
                        // strOut = $"defArray_Country({valueInt}) = \"{valueString}\"";
                        // valueInt = valueInt + 1;

                        // case 4
                        if (selLine.Length >= 4)
                        {
                            valueInt = int.Parse(selLine.Substring(0, 4));
                            valueString = selLine.Substring(4).Trim();
                            strOut = $"defArray_HU_TEAOR({valueInt}) = \"{valueString}\"";
                        }

                        // AdminWrite rtfComponent, strOut
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"importDataFromText: {ex.Message}");
            }
        }

        private static void RoundIntervalEndTo100(ref int intervalEnd, ref int controlHeight, ref int containerHeight)
        {
            try
            {
                int rest = intervalEnd % 1000;

                intervalEnd = intervalEnd - rest;
                controlHeight = intervalEnd + 1140;
                containerHeight = intervalEnd + 695;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"intervals: roundIntervalEndTo100: {ex.Message}");
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging implementation
            System.Diagnostics.Debug.WriteLine($"{level}: {message}");
        }
    }
}

