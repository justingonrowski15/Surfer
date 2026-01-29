```csharp
using System;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace Surfer.Core.LegacyLogic
{
    public static class modComFunctions
    {
        public static string checkAndShowFileExistence(string fileName)
        {
            try
            {
                if (sFileExist(fileName))
                {
                    return fileName;
                }
                else
                {
                    return sysCaptions_common_expression(151) + "!!! " + fileName;
                }
            }
            catch
            {
                return sysCaptions_common_expression(151) + "!!! " + fileName;
            }
        }

        public static string checkAndShowDirExistence(string dirName)
        {
            try
            {
                if (DirExists(dirName))
                {
                    return dirName;
                }
                else
                {
                    return sysCaptions_common_expression(151) + "!!! " + dirName;
                }
            }
            catch
            {
                return sysCaptions_common_expression(151) + "!!! " + dirName;
            }
        }

        public static string clearHunText(string setText)
        {
            try
            {
                string newText = setText;
                newText = newText.ToLower();
                newText = newText.Replace("á", "a");
                newText = newText.Replace("é", "e");
                newText = newText.Replace("í", "i");
                newText = newText.Replace("ó", "o");
                newText = newText.Replace("ö", "o");
                newText = newText.Replace("ő", "o");
                newText = newText.Replace("ú", "u");
                newText = newText.Replace("ü", "u");
                newText = newText.Replace("ű", "u");
                return newText;
            }
            catch
            {
                return setText;
            }
        }

        public static object clearNumber(object checkedNumber)
        {
            try
            {
                if (checkedNumber == null || checkedNumber is DBNull)
                {
                    return 0;
                }
                else
                {
                    return checkedNumber;
                }
            }
            catch
            {
                return 0;
            }
        }

        public static string LimitTextLength(string text, int length)
        {
            try
            {
                text = text.Trim();
                return text.Length <= length ? text : text.Substring(0, length);
            }
            catch
            {
                return string.Empty;
            }
        }

        public static long FormCount(string frmName)
        {
            try
            {
                long count = 0;
                foreach (Form frm in Application.OpenForms)
                {
                    if (string.Compare(frm.Name, frmName, StringComparison.OrdinalIgnoreCase) == 0)
                    {
                        count++;
                    }
                }
                return count;
            }
            catch
            {
                return 0;
            }
        }

        public static void se(string text)
        {
            MessageBox.Show(text);
        }

        public static string clearText(object text, int limit)
        {
            try
            {
                if (text == null || text is DBNull)
                {
                    return " ";
                }
                else
                {
                    string textStr = text.ToString();
                    textStr = textStr.Replace("'", "chr(39)");
                    return textStr.Length <= limit ? textStr : textStr.Substring(0, limit);
                }
            }
            catch
            {
                return " ";
            }
        }

        public static DialogResult messageBox42(string theMessage, MessageBoxButtons MessageType)
        {
            try
            {
                return MessageBox.Show(theMessage, defApplicationName, MessageType);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "messageBox42" + ex.Message);
                return DialogResult.None;
            }
        }

        public static void removeFileAttr(string fileName)
        {
            try
            {
                if (File.Exists(fileName))
                {
                    FileAttributes attributes = File.GetAttributes(fileName);
                    attributes &= ~(FileAttributes.ReadOnly | FileAttributes.Archive);
                    File.SetAttributes(fileName, attributes);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "removeFileAttr" + ex.Message);
            }
        }

        public static void forceDeleteFile(string fileName)
        {
            try
            {
                if (File.Exists(fileName))
                {
                    File.SetAttributes(fileName, FileAttributes.Normal);
                    File.Delete(fileName);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "forceDeleteFile" + ex.Message);
            }
        }

        public static void DataGetCBO(System.Data.IDataReader rsMyRS, ComboBox cboBox, string ID, string title)
        {
            try
            {
                while (rsMyRS.Read())
                {
                    if (!rsMyRS.IsDBNull(rsMyRS.GetOrdinal(title)))
                    {
                        string titleValue = rsMyRS[title].ToString();
                        int idValue = Convert.ToInt32(rsMyRS[ID]);
                        cboBox.Items.Add(new ComboBoxItem { Text = titleValue, Value = idValue });
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "DataGetCBO: flag" + ex.Message);
            }
        }

        public static void SelectItemData(ComboBox ctl, int ID)
        {
            try
            {
                for (int nCnt = 0; nCnt < ctl.Items.Count; nCnt++)
                {
                    if (ctl.Items[nCnt] is ComboBoxItem item && item.Value == ID)
                    {
                        ctl.SelectedIndex = nCnt;
                        return;
                    }
                }
                ctl.SelectedIndex = -1;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "SelectItemData: " + ex.Message);
            }
        }

        public static string GetItemData(ComboBox ctl, int ID)
        {
            try
            {
                for (int nCnt = 0; nCnt < ctl.Items.Count; nCnt++)
                {
                    if (ctl.Items[nCnt] is ComboBoxItem item && item.Value == ID)
                    {
                        ctl.SelectedIndex = nCnt;
                        return ctl.Text;
                    }
                }
                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "GetItemData: " + ex.Message);
                return string.Empty;
            }
        }

        public static string check_CBO(ComboBox cbo, string text)
        {
            try
            {
                text = text.ToUpper();
                for (int i = 0; i < cbo.Items.Count; i++)
                {
                    if (text == cbo.Items[i].ToString().ToUpper())
                    {
                        return "yes";
                    }
                }
                return "no";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "check_CBO: " + ex.Message);
                return "no";
            }
        }

        public static bool check_CBO_2(ComboBox cbo, string text)
        {
            try
            {
                string str = text.ToUpper().Trim();
                for (int i = 0; i < cbo.Items.Count; i++)
                {
                    if (str == cbo.Items[i].ToString().ToUpper())
                    {
                        return true;
                    }
                }
                return false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "check_CBO_2: " + ex.Message);
                return false;
            }
        }

        public static void set_CBO(ComboBox cbo, string text)
        {
            try
            {
                text = text.Trim().ToUpper();
                for (int i = 0; i < cbo.Items.Count; i++)
                {
                    if (text == cbo.Items[i].ToString().Trim().ToUpper())
                    {
                        cbo.SelectedIndex = i;
                        return;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "set_CBO: " + ex.Message);
            }
        }

        public static long setCBOListIndex(ComboBox cbo)
        {
            try
            {
                if (cbo.SelectedIndex == -1)
                {
                    return 0;
                }
                else
                {
                    if (cbo.SelectedItem is ComboBoxItem item)
                    {
                        return item.Value;
                    }
                    return 0;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setCBOListIndex: " + ex.Message);
                return 0;
            }
        }

        public static long getCBOListIndex(ComboBox cbo)
        {
            try
            {
                if (cbo.SelectedIndex != -1)
                {
                    string checkText = cbo.Text.ToUpper().Trim();
                    for (int i = 0; i < cbo.Items.Count; i++)
                    {
                        if (cbo.Items[i] is ComboBoxItem item && item.Text.ToUpper().Trim() == checkText)
                        {
                            return item.Value;
                        }
                    }
                }
                return 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "getCBOListIndex: " + ex.Message);
                return 0;
            }
        }

        public static void listbox_Sort(ListBox lst, bool bAscending)
        {
            try
            {
                lst.Sorted = true;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "listbox_Sort: " + ex.Message);
            }
        }

        public static int setCheckBox(CheckBox chb)
        {
            try
            {
                return chb.Checked ? 1 : 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setCheckBox: " + ex.Message);
                return 0;
            }
        }

        public static int setCheckBoxInverse(CheckBox chb)
        {
            try
            {
                return chb.Checked ? 0 : 1;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setCheckBoxInverse: " + ex.Message);
                return 0;
            }
        }

        public static void setCheckBoxValue(CheckBox chb, int chbValue)
        {
            try
            {
                chb.Checked = chbValue == 1;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setCheckBoxValue: " + ex.Message);
            }
        }

        public static void setCheckBoxValueInverse(CheckBox chb, int chbValue)
        {
            try
            {
                chb.Checked = chbValue != 1;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setCheckBoxValueInverse: " + ex.Message);
            }
        }

        public static long setTextNullValue(TextBox textbox)
        {
            try
            {
                if (long.TryParse(textbox.Text, out long result))
                {
                    return result;
                }
                else
                {
                    return 0;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setTextNullValue: " + ex.Message);
                return 0;
            }
        }

        public static long checkNumeric(object checkValue)
        {
            try
            {
                if (checkValue != null && long.TryParse(checkValue.ToString(), out long result))
                {
                    return result;
                }
                else
                {
                    return 0;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "checkNumeric: " + ex.Message);
                return 0;
            }
        }

        public static long checkNumericDivision(object checkValue)
        {
            if (checkValue != null && long.TryParse(checkValue.ToString(), out long result))
            {
                return result;
            }
            else
            {
                return 1;
            }
        }

        public static long checkLongNumeric(object checkValue)
        {
            try
            {
                if (checkValue != null && long.TryParse(checkValue.ToString(), out long result))
                {
                    return result;
                }
                else
                {
                    return 0;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "checkLongNumeric: " + ex.Message);
                return 0;
            }
        }

        public static long setNullValue(object checkValue)
        {
            try
            {
                if (checkValue == null || checkValue is DBNull)
                {
                    return 0;
                }
                else
                {
                    return Convert.ToInt64(checkValue);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setNullValue: " + ex.Message);
                return 0;
            }
        }

        public static string checkTextNullSetNoData(string text)
        {
            try
            {
                if (string.IsNullOrEmpty(text))
                {
                    return sysCaptions_common_expression(6);
                }
                else
                {
                    return text;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "checkTextNullSetNoData: " + ex.Message);
                return string.Empty;
            }
        }

        public static string checkTextNull(string text)
        {
            try
            {
                if (string.IsNullOrEmpty(text))
                {
                    return "-";
                }
                else
                {
                    return text;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "checkTextNull: " + ex.Message);
                return "-";
            }
        }

        public static bool isValidYear(string selYear)
        {
            try
            {
                int intYear = (int)checkNumeric(selYear);
                return intYear > 1900 && intYear < 2600;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "isValidYear: " + ex.Message);
                return false;
            }
        }

        public static string getAvailableElementString(string[] ctlArr, long intIndex)
        {
            try
            {
                if (intIndex >= 0 && intIndex < ctlArr.Length)
                {
                    return ctlArr[intIndex];
                }
                return string.Empty;
            }
            catch
            {
                return string.Empty;
            }
        }

        public static long getAvailableElementLong(long[] ctlArr, long intIndex)
        {
            try
            {
                if (intIndex >= 0 && intIndex < ctlArr.Length)
                {
                    return ctlArr[intIndex];
                }
                return 0;
            }
            catch
