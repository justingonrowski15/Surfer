
using System;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalization_Reporter
    {
        public static string[] sysCaption_reporter_custom_list_item = new string[21];

        public static void setLanguage(int Index)
        {
            try
            {
                switch (Index)
                {
                    case 0:
                        setLanguageCommon_Hungarian();
                        setLanguageReporter_Hungarian();
                        break;
                    default:
                        setLanguageCommon_English();
                        setLanguageReporter_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguage: " + ex.HResult);
            }
        }

        public static void setLanguageReporter_English()
        {
            try
            {
                sysCaption_reporter_custom_list_item[0] = "";
                sysCaption_reporter_custom_list_item[1] = "ID";
                sysCaption_reporter_custom_list_item[2] = "Performer";
                sysCaption_reporter_custom_list_item[3] = "Title";
                sysCaption_reporter_custom_list_item[4] = "Version";
                sysCaption_reporter_custom_list_item[5] = "Publisher";
                sysCaption_reporter_custom_list_item[6] = "Author";
                sysCaption_reporter_custom_list_item[7] = "Year";
                sysCaption_reporter_custom_list_item[8] = "Language";
                sysCaption_reporter_custom_list_item[9] = "Length";
                sysCaption_reporter_custom_list_item[10] = "PlayLength";
                sysCaption_reporter_custom_list_item[11] = "PlayDay";
                sysCaption_reporter_custom_list_item[12] = "PlayTime";
                sysCaption_reporter_custom_list_item[13] = "AirCode";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguageReporter_English: " + ex.HResult);
            }
        }

        public static void setLanguageReporter_Hungarian()
        {
            try
            {
                sysCaption_reporter_custom_list_item[0] = "";
                sysCaption_reporter_custom_list_item[1] = "ID";
                sysCaption_reporter_custom_list_item[2] = "Performer";
                sysCaption_reporter_custom_list_item[3] = "Title";
                sysCaption_reporter_custom_list_item[4] = "Version";
                sysCaption_reporter_custom_list_item[5] = "Publisher";
                sysCaption_reporter_custom_list_item[6] = "Author";
                sysCaption_reporter_custom_list_item[7] = "Year";
                sysCaption_reporter_custom_list_item[8] = "Language";
                sysCaption_reporter_custom_list_item[9] = "Length";
                sysCaption_reporter_custom_list_item[10] = "PlayLength";
                sysCaption_reporter_custom_list_item[11] = "PlayDay";
                sysCaption_reporter_custom_list_item[12] = "PlayTime";
                sysCaption_reporter_custom_list_item[13] = "AirCode";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguageReporter_Hungarian: " + ex.HResult);
            }
        }

        private static void setLanguageCommon_Hungarian()
        {
        }

        private static void setLanguageCommon_English()
        {
        }

        private static void ErrorLogWrite(string level, string message)
        {
        }
    }
}

