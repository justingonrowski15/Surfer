
using System;
using System.IO;
using System.Xml;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modComOnAirListener
    {
        public static byte displayIndex;
        public static string[] onAirTime = new string[7];
        public static string[] onAirItem = new string[7];

        public static string checkFileModifiedDate(string xmlFile)
        {
            try
            {
                if (!sFileExist2(xmlFile))
                    return string.Empty;

                FileInfo filFile = new FileInfo(xmlFile);
                return filFile.LastWriteTime.ToString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"checkFileModifiedDate: {ex.HResult}  {ex.Message}");
                return string.Empty;
            }
        }

        public static void newMediaRead_Player(string xmlFile)
        {
            try
            {
                XmlDocument xml_doc = new XmlDocument();
                xml_doc.Load(xmlFile);
                XmlElement root_node = xml_doc.DocumentElement;

                string resultStringTime = string.Empty;
                string resultStringOnAirItem = string.Empty;
                string resultStringNextItem1 = string.Empty;
                string resultStringNextItem2 = string.Empty;
                string resultStringNextItem3 = string.Empty;
                string resultStringNextItem4 = string.Empty;
                string resultStringNextItem5 = string.Empty;

                foreach (XmlNode record_node in root_node.ChildNodes)
                {
                    string txt = GetAttributeAndNameValues(record_node);
                    string[] values = txt.Split('|');

                    DateTime parsedTime;
                    if (DateTime.TryParse(values[5], out parsedTime))
                    {
                        resultStringTime = resultStringTime + parsedTime.ToString("HH:mm");
                    }
                    else
                    {
                        resultStringTime = resultStringTime + values[5];
                    }

                    resultStringOnAirItem = resultStringOnAirItem + " " + values[3] + " - " + values[4];

                    resultStringNextItem1 = resultStringNextItem1 + " " + values[12];
                    resultStringNextItem2 = resultStringNextItem2 + " " + values[13];
                    resultStringNextItem3 = resultStringNextItem3 + " " + values[14];
                    resultStringNextItem4 = resultStringNextItem4 + " " + values[15];
                    resultStringNextItem5 = resultStringNextItem5 + " " + values[16];
                }

                onAirTime[0] = resultStringTime;
                onAirItem[0] = resultStringOnAirItem;

                string[] values2 = resultStringNextItem1.Split('~');
                DateTime parsedTime1;
                if (DateTime.TryParse(values2[0].Trim(), out parsedTime1))
                {
                    onAirTime[1] = parsedTime1.ToString("HH:mm");
                }
                else
                {
                    onAirTime[1] = values2[0].Trim();
                }
                onAirItem[1] = " " + values2[2];

                values2 = resultStringNextItem2.Split('~');
                DateTime parsedTime2;
                if (DateTime.TryParse(values2[0].Trim(), out parsedTime2))
                {
                    onAirTime[2] = parsedTime2.ToString("HH:mm");
                }
                else
                {
                    onAirTime[2] = values2[0].Trim();
                }
                onAirItem[2] = " " + values2[2];

                values2 = resultStringNextItem3.Split('~');
                DateTime parsedTime3;
                if (DateTime.TryParse(values2[0].Trim(), out parsedTime3))
                {
                    onAirTime[3] = parsedTime3.ToString("HH:mm");
                }
                else
                {
                    onAirTime[3] = values2[0].Trim();
                }
                onAirItem[3] = " " + values2[2];

                values2 = resultStringNextItem4.Split('~');
                DateTime parsedTime4;
                if (DateTime.TryParse(values2[0].Trim(), out parsedTime4))
                {
                    onAirTime[4] = parsedTime4.ToString("HH:mm");
                }
                else
                {
                    onAirTime[4] = values2[0].Trim();
                }
                onAirItem[4] = " " + values2[2];

                values2 = resultStringNextItem5.Split('~');
                DateTime parsedTime5;
                if (DateTime.TryParse(values2[0].Trim(), out parsedTime5))
                {
                    onAirTime[5] = parsedTime5.ToString("HH:mm");
                }
                else
                {
                    onAirTime[5] = values2[0].Trim();
                }
                onAirItem[5] = " " + values2[2];
            }
            catch (Exception ex)
            {
                onAirTime[0] = "xx";
                onAirItem[0] = "Hibás műsor XML kód: " + ex.HResult;
                ErrorLogWrite("ERR", "Hibás műsor XML kód: " + ex.HResult);
            }
        }

        private static string GetAttributeAndNameValues(XmlNode node)
        {
            return string.Empty;
        }

        private static bool sFileExist2(string filePath)
        {
            return File.Exists(filePath);
        }

        private static void ErrorLogWrite(string level, string message)
        {
        }
    }
}

