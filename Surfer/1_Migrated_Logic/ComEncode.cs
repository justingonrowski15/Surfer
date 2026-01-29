
using System;
using System.Text;

namespace Surfer.Core.LegacyLogic
{
    public static class modComEncode
    {
        public static string encodeTo(string dataIn)
        {
            try
            {
                return XOREncryption("CCCCCCCCCCCCCCCCCCCCC", dataIn);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"encodeTo: {ex.HResult}  {ex.Message}");
                return string.Empty;
            }
        }

        public static string decodeBack(string dataIn)
        {
            try
            {
                return XORDecryption("CCCCCCCCCCCCCCCCCCCCC", dataIn);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"decodeBack: {ex.HResult}  {ex.Message}");
                return string.Empty;
            }
        }

        private static string XOREncryption(string CodeKey, string dataIn)
        {
            try
            {
                StringBuilder strDataOut = new StringBuilder();
                int temp;
                string tempstring;
                int intXOrValue1;
                int intXOrValue2;

                for (int lonDataPtr = 1; lonDataPtr <= dataIn.Length; lonDataPtr++)
                {
                    intXOrValue1 = (int)dataIn[lonDataPtr - 1];
                    intXOrValue2 = (int)CodeKey[((lonDataPtr - 1) % CodeKey.Length)];
                    
                    temp = intXOrValue1 ^ intXOrValue2;
                    tempstring = temp.ToString("X");
                    if (tempstring.Length == 1)
                    {
                        tempstring = "0" + tempstring;
                    }
                    
                    strDataOut.Append(tempstring);
                }
                
                return strDataOut.ToString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"XOREncryption: {ex.HResult}  {ex.Message}");
                return string.Empty;
            }
        }

        private static string XORDecryption(string CodeKey, string dataIn)
        {
            try
            {
                StringBuilder strDataOut = new StringBuilder();
                int intXOrValue1;
                int intXOrValue2;

                for (int lonDataPtr = 1; lonDataPtr <= (dataIn.Length / 2); lonDataPtr++)
                {
                    intXOrValue1 = Convert.ToInt32(dataIn.Substring((2 * lonDataPtr) - 2, 2), 16);
                    intXOrValue2 = (int)CodeKey[((lonDataPtr - 1) % CodeKey.Length)];
                    
                    strDataOut.Append((char)(intXOrValue1 ^ intXOrValue2));
                }
                
                return strDataOut.ToString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"XORDecryption: {ex.HResult}  {ex.Message}");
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

