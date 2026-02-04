
using System;

namespace Surfer.Core.LegacyLogic
{
    public static class modComNumbersToWords
    {
        private static bool bNumToWordInit = false;

        private static string[] strNumberWords = new string[20];
        private static string[] strNumberGroups = new string[11];
        private static string[] strNumberTenWords = new string[10];
        private static string strNumberHundred = string.Empty;

        private static bool InitNumToWords()
        {
            // array for values 0 to 19
            strNumberWords[0] = "zero";
            strNumberWords[1] = "one";
            strNumberWords[2] = "two";
            strNumberWords[3] = "three";
            strNumberWords[4] = "four";
            strNumberWords[5] = "five";
            strNumberWords[6] = "six";
            strNumberWords[7] = "seven";
            strNumberWords[8] = "eight";
            strNumberWords[9] = "nine";
            strNumberWords[10] = "ten";
            strNumberWords[11] = "eleven";
            strNumberWords[12] = "twelve";
            strNumberWords[13] = "thirteen";
            strNumberWords[14] = "fourteen";
            strNumberWords[15] = "fifteen";
            strNumberWords[16] = "sixteen";
            strNumberWords[17] = "seventeen";
            strNumberWords[18] = "eightteen";
            strNumberWords[19] = "nineteen";

            // array for 10's digit
            strNumberTenWords[2] = "twenty";
            strNumberTenWords[3] = "thirty";
            strNumberTenWords[4] = "forty";
            strNumberTenWords[5] = "fifty";
            strNumberTenWords[6] = "sixty";
            strNumberTenWords[7] = "seventy";
            strNumberTenWords[8] = "eighty";
            strNumberTenWords[9] = "ninety";

            strNumberHundred = "hundred";

            // array for number groups
            strNumberGroups[1] = "thousand";
            strNumberGroups[2] = "million";
            strNumberGroups[3] = "billion";
            strNumberGroups[4] = "trillion";

            // set flag
            bNumToWordInit = true;

            return true;
        }

        private static bool InitNumToWords_HUN()
        {
            // array for values 0 to 19
            strNumberWords[0] = "nulla";
            strNumberWords[1] = "egy";
            strNumberWords[2] = "kettő";
            strNumberWords[3] = "három";
            strNumberWords[4] = "négy";
            strNumberWords[5] = "öt";
            strNumberWords[6] = "hat";
            strNumberWords[7] = "hét";
            strNumberWords[8] = "nyolc";
            strNumberWords[9] = "kilenc";
            strNumberWords[10] = "tíz";
            strNumberWords[11] = "tizenegy";
            strNumberWords[12] = "tizenkettő";
            strNumberWords[13] = "tizenhárom";
            strNumberWords[14] = "tizennégy";
            strNumberWords[15] = "tizenöt";
            strNumberWords[16] = "tizenhat";
            strNumberWords[17] = "tizenhét";
            strNumberWords[18] = "tizennyolc";
            strNumberWords[19] = "tizenkilenc";

            // array for 10's digit
            strNumberTenWords[2] = "huszon";   // húsz
            strNumberTenWords[3] = "harminc";
            strNumberTenWords[4] = "negyven";
            strNumberTenWords[5] = "ötven";
            strNumberTenWords[6] = "hatvan";
            strNumberTenWords[7] = "hetven";
            strNumberTenWords[8] = "nyolcvan";
            strNumberTenWords[9] = "kilencven";

            strNumberHundred = "száz";

            // array for number groups
            strNumberGroups[1] = "ezer";
            strNumberGroups[2] = "millió";
            strNumberGroups[3] = "milliárd";
            strNumberGroups[4] = "trilliárd";

            // set flag
            return true;
        }

        public static string NumberToWords(object vNumber, bool bMoney = false)
        {
            string strTemp = string.Empty;
            string strChar = string.Empty;
            string strWhole = string.Empty;
            string strDecimal = string.Empty;

            long lNumberGroupCount = 0;
            int lDecimalPos = 0;
            int loop1 = 0;
            double dTemp = 0;

            // intiqalize the arrays (if not yet done)
            if (!bNumToWordInit)
            {
                InitNumToWords_HUN();
                bNumToWordInit = true;
            }

            // make sure it's a valid number
            if (!IsNumeric(vNumber))
            {
                return "Invalid Number";
            }

            double numericValue = Convert.ToDouble(vNumber);
            if (Math.Abs(numericValue) >= 999999999999999.0)
            {
                return "Number too big";
            }

            strTemp = Convert.ToString(vNumber);

            // clean up non-numerics
            strTemp = strTemp.Replace("$", "");
            strTemp = strTemp.Replace(",", "");
            strTemp = strTemp.Replace(" ", "");

            // convert '(number)' to '-number'
            if (strTemp.Length > 0 && strTemp.Substring(0, 1) == "(" && strTemp.Substring(strTemp.Length - 1, 1) == ")")
            {
                strTemp = "-" + strTemp.Substring(1, strTemp.Length - 2);
            }

            // find the decimal
            lDecimalPos = strTemp.IndexOf(".");

            // if there is a decimal
            if (lDecimalPos > -1)
            {
                // get integer part
                strWhole = strTemp.Substring(0, lDecimalPos);
                // get the fractional part
                strDecimal = strTemp.Substring(lDecimalPos + 1);
                if (strDecimal == "") strDecimal = "0";
                // if optional money param is true
                if (bMoney)
                {
                    // handle >2 digit decimal
                    if (strDecimal.Length > 2)
                    {
                        strDecimal = Convert.ToString((int)(Convert.ToDouble("0." + strDecimal) * 100));
                    }
                    // handle <2 digit decimal
                    else if (strDecimal.Length < 2)
                    {
                        strDecimal = (strDecimal + "00").Substring(0, 2);
                    }
                }
            }
            else // otherwise
            {
                if (bMoney)
                {
                    strDecimal = "0";
                }
                strWhole = strTemp;
            }

            numericValue = Convert.ToDouble(strWhole);

            string result = string.Empty;

            // handle negatives
            if (numericValue < 0)
            {
                result = "negative";
                numericValue = Math.Abs(numericValue);
            }

            // if the number is as least 1
            if (numericValue > 0)
            {
                // get count of three digit number groups (log base 1000)
                lNumberGroupCount = (long)(Math.Log(numericValue) / Math.Log(1000));

                // if the number has more that the "hundreds" group
                if (lNumberGroupCount > 0)
                {
                    // get the hundres value of the current group
                    dTemp = numericValue / Math.Pow(1000, lNumberGroupCount);
                    dTemp = Math.Floor(dTemp);

                    // build the output by recursively calling this function and
                    // getting the Group word from the array
                    result = NumberToWords(dTemp).Trim() + strNumberGroups[lNumberGroupCount];

                    // if the remainder is more than 0
                    if (numericValue - (dTemp * Math.Pow(1000, lNumberGroupCount)) > 0)
                    {
                        result = result + " " + NumberToWords(numericValue - (dTemp * Math.Pow(1000, lNumberGroupCount)));
                    }
                }
                else
                {
                    // if the number is at least 100
                    if (numericValue > 99)
                    {
                        // get the number word for the hundreds digit
                        result = (result + " " + strNumberWords[(int)(numericValue / 100)] + strNumberHundred).Trim();

                        // subtract from the number
                        numericValue = numericValue % 100;
                    }

                    // if the remaining value is at least 20
                    if (numericValue > 19)
                    {
                        // append the the number word for the 10's digit
                        result = (result + strNumberTenWords[(int)(numericValue / 10)]).Trim();

                        // subtract from the number
                        numericValue = numericValue % 10;

                        // if the remainder is at least 1
                        if (numericValue > 0)
                        {
                            // append the the number word for the 1's digit
                            result = (result + strNumberWords[(int)numericValue]).Trim();
                        }
                    }
                    else // otherwise (less than 20)
                    {
                        // if the remainder is at least 1
                        if (numericValue > 0)
                        {
                            // append the number word for less than 20
                            result = (result + strNumberWords[(int)numericValue]).Trim();
                        }
                    }
                }
            }
            else // otherwise (less than 1 i.e. 0)
            {
                result = strNumberWords[0]; // "zero"
            }

            // if optional Money parameter is true
            if (bMoney)
            {
                // format as money
                result = (result + " dollars and").Trim();
                result = result + " " + NumberToWords(strDecimal);
                result = (result + " cents").Trim();
            }
            else
            {
                // if there is a decimal portion
                if (strDecimal != "")
                {
                    // append the word point
                    result = (result + " point").Trim();
                    // build the decimal portion
                    for (loop1 = 0; loop1 < strDecimal.Length; loop1++)
                    {
                        strChar = strDecimal.Substring(loop1, 1);
                        result = result + " " + strNumberWords[Convert.ToInt32(strChar)];
                    }
                }
            }

            return result;
        }

        private static bool IsNumeric(object value)
        {
            if (value == null) return false;
            double result;
            return double.TryParse(Convert.ToString(value), out result);
        }
    }
}

