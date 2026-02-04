
using System;
using System.Drawing;
using System.Windows.Forms;

namespace Surfer.Core.LegacyLogic
{
    public static class ModComDB_MetaData_Controls
    {
        public const int HighlightBackColor = 0x80FFFF;
        public static readonly Color HighlightColor = Color.FromArgb(0xFF, 0xFF, 0x80);
        public static readonly Color NormalBackColor = Color.White;
        public static readonly Color RedBackColor = Color.Red;

        public static void GotFocusText(TextBox txt)
        {
            try
            {
                if (txt.ReadOnly) return;
                if (txt.BackColor != HighlightColor)
                {
                    txt.BackColor = HighlightColor;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"GotFocusText:{ex.Message}");
            }
        }

        public static void GotFocusTextPrompt(MaskedTextBox txt)
        {
            try
            {
                txt.SelectionStart = 0;
                txt.SelectionLength = 1;
                if (txt.BackColor == NormalBackColor)
                {
                    txt.BackColor = HighlightColor;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"GotFocusTextPrompt:{ex.Message}");
            }
        }

        public static void GotFocusRtf(RichTextBox txt, Control sha)
        {
            try
            {
                if (txt.ReadOnly) return;
                if (txt.BackColor != HighlightColor)
                {
                    txt.BackColor = HighlightColor;
                }
                
                if (sha.BackColor != HighlightColor)
                {
                    sha.BackColor = HighlightColor;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"gotFocusRtf:{ex.Message}");
            }
        }

        public static void LostFocusText(TextBox txt)
        {
            try
            {
                if (txt.BackColor == HighlightColor)
                {
                    txt.BackColor = NormalBackColor;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"lostFocusText:{ex.Message}");
            }
        }

        public static void LostFocusTextWithPrompt(MaskedTextBox txt)
        {
            try
            {
                if (txt.BackColor == HighlightColor)
                {
                    txt.BackColor = Color.White;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"lostFocusText:{ex.Message}");
            }
        }

        public static void LostFocusRtf(RichTextBox txt, Control sha)
        {
            try
            {
                if (txt.BackColor == HighlightColor)
                {
                    txt.BackColor = Color.White;
                }
                
                if (sha.BackColor == HighlightColor)
                {
                    sha.BackColor = Color.White;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"lostFocusRtf:{ex.Message}");
            }
        }

        public static void GotFocusDataCBO(ComboBox cbo)
        {
            try
            {
                if (cbo.Enabled == false) return;
                if (cbo.BackColor != HighlightColor)
                {
                    cbo.BackColor = HighlightColor;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"GotFocusDataCBO:{ex.Message}");
            }
        }

        public static void LostFocusDataCBO(ComboBox cbo)
        {
            try
            {
                if (cbo.Enabled == false) return;
                if (cbo.BackColor == HighlightColor)
                {
                    cbo.BackColor = Color.White;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"lostFocusDataCBO:{ex.Message}");
            }
        }

        public static void GotFocusCBO(ComboBox cbo)
        {
            try
            {
                if (cbo.BackColor != HighlightColor)
                {
                    cbo.BackColor = HighlightColor;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"GotFocusCBO:{ex.Message}");
            }
        }

        public static void LostFocusCBO(ComboBox cbo)
        {
            try
            {
                if (cbo.BackColor == HighlightColor)
                {
                    cbo.BackColor = Color.White;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"lostFocusCBO:{ex.Message}");
            }
        }

        public static void ChangeToYellowIfRedText(TextBox txt)
        {
            try
            {
                if (txt.BackColor == RedBackColor)
                {
                    if (txt.Text.Trim().Length > 1)
                    {
                        txt.BackColor = HighlightColor;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"changeToYellowIfRedText:{ex.Message}");
            }
        }

        public static void ChangeToYellowIfRedTextPrompt(MaskedTextBox txt)
        {
            try
            {
                if (txt.BackColor == RedBackColor)
                {
                    string cleanedText = txt.Text.Replace("_", "").Trim();
                    if (cleanedText.Length > 1)
                    {
                        txt.BackColor = HighlightColor;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"changeToYellowIfRedTextPrompt:{ex.Message}");
            }
        }

        public static void ChangeToYellowIfRedNumericText(TextBox txt)
        {
            try
            {
                if (txt.BackColor == RedBackColor)
                {
                    if (CheckLongNumeric(txt.Text) > 0)
                    {
                        txt.BackColor = HighlightColor;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"changeToYellowIfRedNumericText:{ex.Message}");
            }
        }

        public static void ChangeToYellowIfRedRTF(RichTextBox txt)
        {
            try
            {
                if (txt.BackColor == RedBackColor)
                {
                    if (txt.Text.Trim().Length > 1)
                    {
                        txt.BackColor = HighlightColor;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"changeToYellowIfRedRTF:{ex.Message}");
            }
        }

        public static void ChangeToYellowIfRedDataCBO(ComboBox cbo)
        {
            try
            {
                if (cbo.BackColor == RedBackColor)
                {
                    string str = cbo.Text;
                    if (str.Trim().Length > 1)
                    {
                        cbo.BackColor = HighlightColor;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"changeToYellowIfRedDataCBO:{ex.Message}");
            }
        }

        public static void ChangeToYellowIfRedCBO(ComboBox cbo)
        {
            try
            {
                if (cbo.BackColor == RedBackColor)
                {
                    string str = cbo.Text;
                    if (str.Trim().Length > 1)
                    {
                        cbo.BackColor = HighlightColor;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"changeToYellowIfRedCBO:{ex.Message}");
            }
        }

        private static long CheckLongNumeric(string text)
        {
            if (long.TryParse(text, out long result))
            {
                return result;
            }
            return 0;
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging implementation
            Console.WriteLine($"{level}: {message}");
        }
    }
}

