
using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComOnAirChange
    {
        public static string[] playOutArray;
        public static int[] playOutPortArray;

        public static List<PlayOutItem> FillPlayOutCBO(int selectedPlayOut)
        {
            try
            {
                var items = new List<PlayOutItem>();
                
                // Nincs váltás
                items.Add(new PlayOutItem { Index = 0, Text = "Nincs váltás", Value = 0 });
                
                if (playOutArray == null || playOutArray.Length == 0)
                {
                    return items;
                }
                
                for (int i = 1; i < playOutArray.Length; i++)
                {
                    string selComputer = GetAvailableElementString(playOutArray, i);
                    if (!string.IsNullOrEmpty(selComputer))
                    {
                        items.Add(new PlayOutItem 
                        { 
                            Index = items.Count, 
                            Text = $"{i}. {selComputer}", 
                            Value = i 
                        });
                    }
                }
                
                return items;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"fillPlayOutCBO: {ex.Message}");
                return new List<PlayOutItem> { new PlayOutItem { Index = 0, Text = "Nincs váltás", Value = 0 } };
            }
        }

        private static string GetAvailableElementString(string[] array, int index)
        {
            if (array != null && index >= 0 && index < array.Length)
            {
                return array[index] ?? string.Empty;
            }
            return string.Empty;
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // TODO: Implement error logging
            System.Diagnostics.Debug.WriteLine($"[{level}] {message}");
        }
    }

    public class PlayOutItem
    {
        public int Index { get; set; }
        public string Text { get; set; }
        public int Value { get; set; }
    }
}

