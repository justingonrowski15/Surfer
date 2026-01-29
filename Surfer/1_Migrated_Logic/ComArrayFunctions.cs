
using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComArrayFunctions
    {
        public static void bArrRemoveDuplicate(ref long[] longArray)
        {
            // check for empty array
            if (longArray == null || longArray.Length == 0) return;

            // we need these often
            int lowBound = 0;
            int upBound = longArray.Length - 1;

            // reserve check buffer
            long[] tempArray = new long[longArray.Length];

            // set first item
            int cur = lowBound;
            tempArray[cur] = longArray[lowBound];

            // loop through all items
            for (int a = lowBound + 1; a <= upBound; a++)
            {
                long tempString = longArray[a];
                int b;
                // make a comparison against all items
                for (b = lowBound; b <= cur; b++)
                {
                    // if is a duplicate, exit array
                    if ((tempArray[b] ^ tempString) == 0) break;
                }
                // check if the loop was exited: add new item to check buffer if not
                if (b > cur)
                {
                    cur = b;
                    tempArray[cur] = longArray[a];
                }
            }

            // fix size
            longArray = new long[cur - lowBound + 1];
            Array.Copy(tempArray, lowBound, longArray, 0, cur - lowBound + 1);
        }

        public static void sArrRemoveDuplicate(ref string[] strArray)
        {
            try
            {
                // check for empty array
                if (strArray == null || strArray.Length == 0) return;

                // we need these often
                int lowBound = 0;
                int upBound = strArray.Length - 1;

                // reserve check buffer
                string[] tempArray = new string[strArray.Length];

                // set first item
                int cur = lowBound;
                tempArray[cur] = strArray[lowBound];

                // loop through all items
                for (int a = lowBound + 1; a <= upBound; a++)
                {
                    string tempString = (strArray[a] ?? string.Empty).Trim();
                    int b;
                    // make a comparison against all items
                    for (b = lowBound; b <= cur; b++)
                    {
                        // if is a duplicate, exit array
                        if ((tempArray[b] ?? string.Empty).Trim() == tempString) break;
                    }
                    // check if the loop was exited: add new item to check buffer if not
                    if (b > cur)
                    {
                        cur = b;
                        tempArray[cur] = strArray[a];
                    }
                }

                // fix size
                strArray = new string[cur - lowBound + 1];
                Array.Copy(tempArray, lowBound, strArray, 0, cur - lowBound + 1);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"sArrRemoveDuplicate: {ex.GetHashCode()}  {ex.Message}");
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging implementation
            System.Diagnostics.Debug.WriteLine($"[{level}] {message}");
        }
    }
}

