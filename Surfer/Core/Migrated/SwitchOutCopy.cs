```csharp
using System;
using System.Data;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;
using System.Collections.Generic;

namespace Surfer.Core.LegacyLogic
{
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi, Pack = 1)]
    private struct AdItem
    {
        public int adBlockType;              // added 090602 in the place of ID ' adType changed to adBlockType
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 8)]
        public string playTime;
        public int adID;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 100)]
        public string adSoundTitle;
        public int adSoundLength;
        public int adSoundID;
        public int adBlockID;
        public int adClx;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 1)]
        public string adFlag;
        public int adCategory;
        public int adStrict;
        public int adHigh;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 5)]
        public string adFree1;
        public int adClxUniqID;
    }

    public static class ModSwitchOutCopy
    {
        public static string[] radioArray;
        public static string[] radioTitleArray;

        // radio
        public const string defTblRadios = "strRadios";
        public const string defRadioPrmID = "ID";
        public const string defRadioID = "radioID";
        public const string defRadioTitle = "title";
        public const string defRadioShTitle = "shTitle";

        public static int editGridRow;
        public static int editGridCol;
        public static bool disableCBOChangeEvent;

        public static void SetRadioArray()
        {
            try
            {
                radioArray = GetAngleArray_Structures("rádiók t.", defTblRadios, defRadioID, defRadioShTitle);
                radioTitleArray = GetAngleArray_Structures("rádiók t.", defTblRadios, defRadioID, defRadioTitle);
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"setRadioArray: {ex.Message}");
            }
        }

        public static void InitRadioPathsFlex()
        {
            try
            {
                var flx = FormReferences.frm42SwitchOutCopy.flxRadioPaths;
                flx.Clear();
                flx.Rows = 2;
                flx.Cols = 6;
                flx.FixedRows = 1;
                flx.FixedCols = 0;

                flx.Row = 0;
                flx.ColWidth[0] = 0;        // Radio ID
                flx.ColWidth[1] = 2600;     // Radio
                flx.ColWidth[2] = 0;        // is remote or not ID
                flx.ColWidth[3] = 1000;     // is remote or Yes/No
                flx.ColWidth[4] = (flx.Width * ScreenHelper.TwipsPerPixelX) - (flx.ColWidth[1] + flx.ColWidth[3] + 260);      //path
                flx.ColWidth[5] = 0;

                flx.TextMatrix[0, 0] = "";
                flx.TextMatrix[0, 1] = CaptionHelper.sysCaptions_common_metadata[69];
                flx.TextMatrix[0, 2] = "";
                flx.TextMatrix[0, 3] = CaptionHelper.sysCaptions_switchoutcopy_expression[1];
                flx.TextMatrix[0, 4] = CaptionHelper.sysCaptions_switchoutcopy_expression[2];
                flx.TextMatrix[0, 5] = "";
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"initRadioPathsFlex: {ex.Message}");
            }
        }

        public static void FillRadioPathsGrid()
        {
            try
            {
                var flx = FormReferences.frm42SwitchOutCopy.flxRadioPaths;

                for (int r = 0; r < radioArray.Length; r++)
                {
                    string thisRadio = CommonHelper.GetAvailableElementString(radioTitleArray, r);
                    if (thisRadio.Length > 0)
                    {
                        int where = flx.Rows;
                        flx.AddItem("", where);
                        flx.TextMatrix[where, 0] = r.ToString();
                        flx.TextMatrix[where, 1] = thisRadio;
                        flx.TextMatrix[where, 2] = ConfigHelper.defRemoteSwitchOutEnabled[r].ToString();
                        flx.TextMatrix[where, 3] = CommonHelper.GetYesNoValue(ConfigHelper.defRemoteSwitchOutEnabled[r]);
                        flx.TextMatrix[where, 4] = ConfigHelper.defRemoteSwitchOutServerPath[r];
                    }
                }

                if (flx.TextMatrix[1, 1].Trim().Length == 0)
                    flx.RemoveItem(1);
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"fillRadioPathsGrid: {ex.Message}");
            }
        }

        public static void GridEditText(int callerIndexIs, object grid, object txtBox, int selRow, int selCol)
        {
            try
            {
                editGridRow = selRow;
                editGridCol = selCol;

                dynamic flx = grid;
                dynamic txt = txtBox;

                if (selRow == 0) return;

                flx.Col = selCol;
                txt.FontName = flx.FontName;
                txt.FontSize = flx.FontSize;

                txt.Left = (flx.CellLeft / ScreenHelper.TwipsPerPixelX) + flx.Left;
                txt.Top = (flx.CellTop / ScreenHelper.TwipsPerPixelY) + flx.Top;
                txt.Height = flx.CellHeight / ScreenHelper.TwipsPerPixelY;
                txt.Width = flx.CellWidth / ScreenHelper.TwipsPerPixelX;
                txt.Visible = true;
                txt.Locked = false;
                txt.ZOrder(0);
                txt.SetFocus();
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"GridEditText: {ex.Message}");
            }
        }

        public static void GridEditCBO(int callerIndexIs, object grid, object cbo, int selRow, int selCol)
        {
            try
            {
                editGridRow = selRow;
                editGridCol = selCol;

                dynamic flx = grid;
                dynamic combo = cbo;

                if (selRow == 0) return;

                flx.Col = selCol;
                combo.Font.Name = flx.FontName;
                combo.Font.Size = flx.FontSize;

                combo.Left = (flx.CellLeft / ScreenHelper.TwipsPerPixelX) + flx.Left;
                combo.Top = (flx.CellTop / ScreenHelper.TwipsPerPixelY) + flx.Top;
                combo.Width = flx.CellWidth / ScreenHelper.TwipsPerPixelX;
                combo.Visible = true;
                combo.ZOrder(0);

                disableCBOChangeEvent = false;

                combo.SetFocus();
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"GridEditCBO: {ex.Message}");
            }
        }

        public static string[] GetAngleArray_Structures(string callerIs, string angleTable, string idField, string titleField)
        {
            List<string> angleList = new List<string>();
            SqlDataReader rs = null;

            try
            {
                if (!DatabaseHelper.CheckSQLDatabase("structure"))
                {
                    return angleList.ToArray();
                }

                using (SqlConnection conn = FormReferences.frm42NETDatabase.conSQLStructures)
                {
                    string query = $"SELECT * FROM {angleTable} ORDER BY {idField}";
                    using (SqlCommand cmd = new SqlCommand(query, conn))
                    {
                        rs = cmd.ExecuteReader();

                        while (rs.Read())
                        {
                            int i = rs.GetInt32(rs.GetOrdinal(idField));
                            if (i > 0)
                            {
                                while (angleList.Count <= i)
                                    angleList.Add("");

                                angleList[i] = rs[titleField]?.ToString() ?? "";
                            }
                        }
                        rs.Close();
                    }
                }

                DatabaseHelper.CloseConnection("structure", false);
            }
            catch (SqlException ex) when (ex.Number == -2147467259)
            {
                DatabaseHelper.OpenSQLConnectionSelected("structure", FormReferences.frm42NETDatabase.conSQLStructures, false);
            }
            catch (Exception ex) when (ex.HResult == -2147418113)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"getAngleArray_Structures: {callerIs} {ex.Message}");
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"getAngleArray_Structures: {callerIs} {ex.Message}");
            }
            finally
            {
                rs?.Close();
            }

            return angleList.ToArray();
        }

        public static void ProcessCopyAdDispoAndFiles(int selRadioID)
        {
            try
            {
                DateTime todayDate = DateTime.Today;
                string thisRadio = CommonHelper.GetAvailableElementString(radioArray, selRadioID);
                string thisRadioMaster = "novisad";

                string thisTargetPath_NormalDispo = ConfigHelper.defRemoteSwitchOutServerPath[selRadioID];
                if (!thisTargetPath_NormalDispo.EndsWith("\\"))
                    thisTargetPath_NormalDispo += "\\";
                thisTargetPath_NormalDispo += $"42NET\\commertials\\{thisRadio}\\";
                FileSystemHelper.MakeSureDirectoryPathExists(thisTargetPath_NormalDispo);

                string thisTargetPath_XMLDispo = ConfigHelper.defRemoteSwitchOutServerPath[selRadioID];
                if (!thisTargetPath_XMLDispo.EndsWith("\\"))
                    thisTargetPath_XMLDispo += "\\";
                thisTargetPath_XMLDispo += $"42NET\\commertials\\{thisRadio}_ORM_WEB\\";
                FileSystemHelper.MakeSureDirectoryPathExists(thisTargetPath_XMLDispo);

                string thisTargetPath_Files = ConfigHelper.defRemoteSwitchOutServerPath[selRadioID];
                if (!thisTargetPath_Files.EndsWith("\\"))
                    thisTargetPath_Files += "\\";
                thisTargetPath_Files += "DATA-COMMERCIALS\\";
                FileSystemHelper.MakeSureDirectoryPathExists(thisTargetPath_Files);

                LogHelper.WriteLog($"COPY {CommonHelper.GetAvailableElementString(radioArray, selRadioID)}");

                FormReferences.frm42SwitchOutCopy.fraMainProgressbar.Visible = true;

                for (int d = 0; d <= 9; d++)
                {
                    DateTime thisDate = todayDate.AddDays(d);
                    string thisDispoFile = ConfigHelper.defCommonPath + $"commertials\\{thisRadio}\\{thisRadio}{thisDate:yyMMdd}.ad";

                    if (File.Exists(thisDispoFile))
                    {
                        LogHelper.WriteLog($"COPY dispo for {thisDate}");
                        DispoFlexInit();
                        AdRead(thisDispoFile);

                        string thisTargetDispoFileName_Normal = $"{thisRadio}{thisDate:yyMMdd}.ad";
                        string thisTargetDispoFile = thisTargetPath_NormalDispo + thisTargetDispoFileName_Normal;

                        if (thisDispoFile.ToLower() != thisTargetDispoFile.ToLower())
                        {
                            FileSystemHelper.CopyFast(thisDispoFile, thisTargetDispoFile, FormReferences.frm42SwitchOutCopy.pgbMainProgressBar);
                        }

                        ProcessCopyNewFiles(thisTargetPath_Files);

                        thisDispoFile = ConfigHelper.defCommonPath + $"commertials\\{thisRadioMaster}\\{thisRadioMaster}{thisDate:yyMMdd}.ad";
                        DispoFlexInit();
                        AdRead(thisDispoFile);
                        CreateCompatingLengthCommand();

                        thisTargetDispoFileName_Normal = $"{thisRadio}{thisDate:yyMMdd}.len";
                        FileSystemHelper.CopyFast("C:\\tmp.len", thisTargetPath_NormalDispo + thisTargetDispoFileName_Normal, FormReferences.frm42SwitchOutCopy.pgbMainProgressBar);
                    }
                }

                FormReferences.frm42SwitchOutCopy.fraMainProgressbar.Visible = false;
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"processCopyAdDispoAndFiles: {ex.Message}");
            }
        }

        public static void DispoFlexInit()
        {
            var flx = FormReferences.frm42SwitchOutCopy.flxAdsDispo;
            flx.ScrollBars = FlexScrollBarType.Both;
            flx.Clear();
            flx.Rows = 1;
            flx.Cols = 18;

            flx.Row = 0;
            flx.Col = 0;
            flx.CellAlignment = AlignmentType.Center;

            flx.FixedRows = 0;
            flx.FixedCols = 0;
            flx.ColWidth[0] = 600;  // playTime
            flx.ColWidth[1] = 280;  // empty

            flx.Row = 0;
            flx.Col = 2;
            flx.CellAlignment = AlignmentType.LeftCenter;
            flx.ColWidth[2] = 4350; // title
            flx.ColWidth[3] = 300;  // picture

            flx.ColWidth[4] = 460;  // procent
            flx.ColWidth[5] = 0;    // soundID
            flx.ColWidth[6] = 0;    // blockID
            flx.ColWidth[7] = 0;    // clxID
            flx.ColWidth[8] = 0;    // flag
            flx.ColWidth[9] = 600;  // ** short length
            flx.ColWidth[10] = 0;
            flx.ColWidth[11] = 0;   // msLength
            flx.ColWidth[12] = 0;   // adID
            flx.ColWidth[13] = 0;   // adCategory
            flx.ColWidth[14] = 0;   // adStrict
            flx.ColWidth[15] = 0;   // adHigh
            flx.ColWidth[16] = 0;   // uniqID
            flx.ColWidth[17] = 0;   // adType added 090602

            flx.Col = 4;
            flx.Row = 0;
            flx.C
