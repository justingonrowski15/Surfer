
using System;
using System.Text;

namespace Surfer.Core.LegacyLogic
{
    public static class modComXor
    {
        public static string XORDecryption(string CodeKey, string DataIn)
        {
            try
            {
                long lonDataPtr;
                StringBuilder strDataOut = new StringBuilder();
                int intXOrValue1;
                int intXOrValue2;

                for (lonDataPtr = 1; lonDataPtr <= (DataIn.Length / 2); lonDataPtr++)
                {
                    // The first value to be XOr-ed comes from the data to be encrypted
                    intXOrValue1 = Convert.ToInt32(DataIn.Substring((int)(2 * lonDataPtr) - 2, 2), 16);
                    // The second value comes from the code key
                    intXOrValue2 = (int)CodeKey[(int)((lonDataPtr - 1) % CodeKey.Length)];

                    strDataOut.Append((char)(intXOrValue1 ^ intXOrValue2));
                }
                return strDataOut.ToString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"XORDecryption: {ex.GetType().Name}  {ex.Message}  {ex.StackTrace}");
                return string.Empty;
            }
        }

        public static string XOREncryption(string CodeKey, string DataIn)
        {
            try
            {
                long lonDataPtr;
                StringBuilder strDataOut = new StringBuilder();
                int temp;
                string tempstring;
                int intXOrValue1;
                int intXOrValue2;

                for (lonDataPtr = 1; lonDataPtr <= DataIn.Length; lonDataPtr++)
                {
                    // The first value to be XOr-ed comes from the data to be encrypted
                    intXOrValue1 = (int)DataIn[(int)lonDataPtr - 1];
                    // The second value comes from the code key
                    intXOrValue2 = (int)CodeKey[(int)((lonDataPtr - 1) % CodeKey.Length)];

                    temp = (intXOrValue1 ^ intXOrValue2);
                    tempstring = temp.ToString("X");
                    if (tempstring.Length == 1) tempstring = "0" + tempstring;

                    strDataOut.Append(tempstring);
                }
                return strDataOut.ToString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"XOREncryption: {ex.GetType().Name}  {ex.Message}  {ex.StackTrace}");
                return string.Empty;
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging implementation
            Console.WriteLine($"[{level}] {message}");
        }
    }
}

