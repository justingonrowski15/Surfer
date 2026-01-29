
using System;
using System.Collections.Generic;
using System.Xml;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_XML
    {
        public static List<string> xmlLanguageArray_ID = new List<string>();
        public static List<string> xmlLanguageArray_Text = new List<string>();

        private static string convertThisXmlText(string inputString)
        {
            try
            {
                string str = inputString;
                str = str.Replace("\\n", Environment.NewLine);
                str = str.Replace("&apos,", "'");
                str = str.Replace("&amp", "&");
                
                return str;
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "convertThisXmlText: " + ex.Message);
                return string.Empty;
            }
        }

        public static bool openXML(string selLanguageID)
        {
            try
            {
                string sourceXML = modGlobal.defCommonPath + "\\resources\\languages\\lang_" + selLanguageID + ".xml";
                
                XmlDocument xmlDoc = new XmlDocument();
                
                try
                {
                    xmlDoc.Load(sourceXML);
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.Print("can't load " + sourceXML + " " + ex.Message);
                    return false;
                }
                
                XmlNodeList nodes = xmlDoc.SelectNodes("//label");
                
                xmlLanguageArray_ID.Clear();
                xmlLanguageArray_Text.Clear();
                
                foreach (XmlNode node in nodes)
                {
                    string thisID = node.InnerText.Length >= 11 ? node.InnerText.Substring(0, 11) : node.InnerText;
                    string thisText = node.InnerText.Length > 12 ? node.InnerText.Substring(12) : string.Empty;
                    
                    xmlLanguageArray_ID.Add(thisID);
                    xmlLanguageArray_Text.Add(convertThisXmlText(thisText));
                }
                
                return true;
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "openXML: " + ex.Message);
                return false;
            }
        }

        public static string getLanguageTextSimple(string intext)
        {
            try
            {
                return intext.Replace("\\n", Environment.NewLine);
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "getLanguageTextSimple: " + ex.Message);
                return string.Empty;
            }
        }

        public static string GetThisLangText(string languageString, string variables)
        {
            try
            {
                string[] varsArray = variables.Split('|');
                string str = languageString;
                str = str.Replace("%(Var", "%(var");
                
                for (int i = 0; i < varsArray.Length; i++)
                {
                    str = str.Replace("%(var" + (i + 1) + ")", varsArray[i]);
                }
                
                return str.Replace("\\n", Environment.NewLine);
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "GetThisLangText: " + ex.Message);
                return string.Empty;
            }
        }

        public static string getLangTextWithNewline(string inputString)
        {
            try
            {
                return inputString.Replace("\\n", Environment.NewLine);
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "getLangTextWithNewline: " + ex.Message);
                return string.Empty;
            }
        }

        public static string getTitleWithFirstLetterUcaption(string selText)
        {
            try
            {
                string strResult = selText.ToLower();
                if (strResult.Length > 0)
                {
                    strResult = strResult.Substring(0, 1) + (strResult.Length > 1 ? strResult.Substring(1) : string.Empty);
                }
                return strResult;
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "getTitleWithFirstLetterUcaption: " + ex.Message);
                return string.Empty;
            }
        }

        public static void loadLanguageXML(int languageID)
        {
            try
            {
                string xmlFile = modGlobal.defCommonPath + "\\RESOURCES\\LANGUAGES\\lang_" + languageID.ToString("00") + ".xml";
                
                XmlDocument xmlDoc = new XmlDocument();
                try
                {
                    xmlDoc.Load(xmlFile);
                }
                catch
                {
                    System.Diagnostics.Debug.Print("can't load " + xmlFile);
                    return;
                }
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "loadLanguageXML: " + ex.Message);
            }
        }

        public static string getLanguageCodeFromXmlFile(string xmlFile)
        {
            try
            {
                string codeStr = xmlFile.ToLower();
                codeStr = codeStr.Replace("lang_", "");
                codeStr = codeStr.Replace(".xml", "");
                codeStr = codeStr.Replace("_1", "");
                codeStr = codeStr.Replace("_2", "");
                
                return codeStr;
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "getLanguageCodeFromXmlFile: " + ex.Message);
                return string.Empty;
            }
        }
    }
}

