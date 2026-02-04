
using System;
using System.Data;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommonCalendar
    {
        public static void setupCalendar(object cboYear, object cboMonth, stCalendar calendarComponent)
        {
            try
            {
                // ******************
                // * Calendar stuffs
                // ******************
                
                int i;
                int Yr;
                
                Yr = int.Parse(DateTime.Now.ToString("yyyy"));
                for (i = Yr - 6; i <= Yr + 6; i++)
                {
                    // cboYear.AddItem Str(i)
                }
                // cboYear.ListIndex = 6
                
                for (i = 1; i <= 12; i++)
                {
                    DateTime dt = new DateTime(1999, i, 1);
                    // cboMonth.AddItem Format(CDate(i & "/1/1999"), "mmmm")
                }
                
                // cboMonth.ListIndex = Month(Now) - 1
                int monthIndex = DateTime.Now.Month - 1;
                
                calendarComponent.SelectionType = SelectionType.Multi_Cell;
                
                switch (GlobalVariables.defLanguage)
                {
                    case 0:
                        calendarComponent.ViewHeaderLang = ViewHeaderLanguage.Hungarian;
                        break;
                    default:
                        calendarComponent.ViewHeaderLang = ViewHeaderLanguage.English;
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setupCalendar: " + ex.Message);
            }
        }
        
        private static void ErrorLogWrite(string level, string message)
        {
            // ErrorLogWrite implementation
        }
    }
    
    public class stCalendar
    {
        public SelectionType SelectionType { get; set; }
        public ViewHeaderLanguage ViewHeaderLang { get; set; }
    }
    
    public enum SelectionType
    {
        Multi_Cell
    }
    
    public enum ViewHeaderLanguage
    {
        Hungarian,
        English
    }
    
    public static class GlobalVariables
    {
        public static int defLanguage { get; set; }
    }
}

