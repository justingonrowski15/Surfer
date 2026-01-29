
using System;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComSpellCheck
    {
        public static bool checkWordApp()
        {
            try
            {
                Type wordType = Type.GetTypeFromProgID("Word.Application");
                if (wordType == null)
                {
                    return false;
                }

                object objWord = Activator.CreateInstance(wordType);
                
                object[] quitParams = new object[] { true };
                wordType.InvokeMember("Quit",
                    System.Reflection.BindingFlags.InvokeMethod,
                    null,
                    objWord,
                    quitParams);
                
                if (objWord != null && Marshal.IsComObject(objWord))
                {
                    Marshal.ReleaseComObject(objWord);
                }
                
                return true;
            }
            catch (COMException ex) when (ex.ErrorCode == -2147221005) // 429
            {
                return false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "spellCheck: " + ex.HResult + "  " + ex.Message);
                return false;
            }
        }

        public static string spellCheck(string rtfText)
        {
            try
            {
                Type wordType = Type.GetTypeFromProgID("Word.Application");
                if (wordType == null)
                {
                    return rtfText;
                }

                object objWord = Activator.CreateInstance(wordType);
                object objDocs = wordType.InvokeMember("Documents",
                    System.Reflection.BindingFlags.GetProperty,
                    null,
                    objWord,
                    null);

                string version = (string)wordType.InvokeMember("Version",
                    System.Reflection.BindingFlags.GetProperty,
                    null,
                    objWord,
                    null);

                object objDoc = null;
                Type docsType = objDocs.GetType();

                switch (version)
                {
                    case "9.0":  // Office 2000
                    case "10.0": // Office XP
                        objDoc = docsType.InvokeMember("Add",
                            System.Reflection.BindingFlags.InvokeMethod,
                            null,
                            objDocs,
                            new object[] { Type.Missing, Type.Missing, 1, true });
                        break;
                    default: // Office 97
                        objDoc = docsType.InvokeMember("Add",
                            System.Reflection.BindingFlags.InvokeMethod,
                            null,
                            objDocs,
                            null);
                        break;
                }

                Type docType = objDoc.GetType();
                object objContent = docType.InvokeMember("Content",
                    System.Reflection.BindingFlags.GetProperty,
                    null,
                    objDoc,
                    null);

                Type contentType = objContent.GetType();
                contentType.InvokeMember("Text",
                    System.Reflection.BindingFlags.SetProperty,
                    null,
                    objContent,
                    new object[] { rtfText });

                docType.InvokeMember("CheckSpelling",
                    System.Reflection.BindingFlags.InvokeMethod,
                    null,
                    objDoc,
                    null);

                string contentText = (string)contentType.InvokeMember("Text",
                    System.Reflection.BindingFlags.GetProperty,
                    null,
                    objContent,
                    null);

                string strResult = contentText.Substring(0, contentText.Length - 1);
                strResult = strResult.Replace("\r", "\r\n");

                docType.InvokeMember("Close",
                    System.Reflection.BindingFlags.InvokeMethod,
                    null,
                    objDoc,
                    new object[] { false });

                if (objContent != null && Marshal.IsComObject(objContent))
                {
                    Marshal.ReleaseComObject(objContent);
                }

                if (objDoc != null && Marshal.IsComObject(objDoc))
                {
                    Marshal.ReleaseComObject(objDoc);
                }

                if (objDocs != null && Marshal.IsComObject(objDocs))
                {
                    Marshal.ReleaseComObject(objDocs);
                }

                wordType.InvokeMember("Quit",
                    System.Reflection.BindingFlags.InvokeMethod,
                    null,
                    objWord,
                    new object[] { true });

                if (objWord != null && Marshal.IsComObject(objWord))
                {
                    Marshal.ReleaseComObject(objWord);
                }

                return strResult;
            }
            catch (COMException ex) when (ex.ErrorCode == -2147221005) // 429
            {
                // Nincs telepített szövegszerkesztő!
                return rtfText;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "spellCheck: " + ex.HResult + "  " + ex.Message);
                return rtfText;
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging functionality
            System.Diagnostics.Debug.WriteLine($"[{level}] {message}");
        }
    }
}

