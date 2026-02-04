```csharp
using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    /// <summary>
    /// frm42MetaDataSearchForm - Keresési űrlap (Search Form)
    /// </summary>
    public class MetaDataSearchForm
    {
        private long wheel = 0;
        private string lastHookedPlace = string.Empty;
        private Form searchCallerForm;
        private string metaDataSearchFlagIs = string.Empty;
        private int sSourceSelectedIndex = 0;

        // Komponens referenciák
        private CheckBox chkMetaData_03_DataCreationDate;
        private CheckBox chkMetaData_06_AdditionalInformation;
        private CheckBox chkMetaData_06_JobNumber;
        private CheckBox chkMetaData_03_DataModifyDate;
        private CheckBox chkMetaData_03_CopyrightExpirationDate;
        private CheckBox chkMetaData_03_ValidityDate;
        private CheckBox chkMetaData_03_Reviewer;
        private CheckBox chkMetaData_03_DataModifyUser;
        private CheckBox chkMetaData_03_DataModifyMode;
        private CheckBox chkMetaData_03_DataModifyComputer;
        private CheckBox chkMetaData_03_DataCreationUser;
        private CheckBox chkMetaData_03_DataCreationMode;
        private CheckBox chkMetaData_03_DataCreationComputer;
        private CheckBox chkMetaData_03_ArchiveRecorder;
        private CheckBox chkMetaData_03_MFNID;
        private CheckBox chkMetaData_03_Quality;
        private CheckBox chkMetaData_03_SourceHolder;
        private CheckBox chkMetaData_03_Source;
        private CheckBox chkMetaData_03_RecordModifyUser;
        private CheckBox chkMetaData_03_RecordModifyMode;
        private CheckBox chkMetaData_03_RecordModifyComputer;
        private CheckBox chkMetaData_03_RecordModifyDate;
        private CheckBox chkMetaData_03_RecorderUser;
        private CheckBox chkMetaData_03_RecordMode;
        private CheckBox chkMetaData_03_RecordComputer;
        private CheckBox chkMetaData_03_RecordDate;
        private CheckBox chkMetaData_07_JingleIsActing_CheckBox;
        private CheckBox chkMetaData_07_JingleIsActing;
        private CheckBox chkMetaData_07_SongIsActing_CheckBox;
        private CheckBox chkMetaData_07_SongIsVisible_CheckBox;
        private CheckBox chkMetaData_07_SongIsActing;
        private CheckBox chkMetaData_07_SongIsVisible;
        private CheckBox chkMetaData_07_Tempo;
        private CheckBox chkMetaData_07_Style;
        private CheckBox chkMetaData_07_HighCat;
        private CheckBox chkMetaData_00_Editor1;
        private CheckBox chkMetaData_02_Cast;
        private CheckBox chkMetaData_02_Contributor;
        private CheckBox chkMetaData_07_MainGroup_Song;
        private CheckBox chkMetaData_07_OwnerRadio;
        private CheckBox chkMetaData_00_Language;
        private CheckBox chkMetaData_01_Description;
        private CheckBox chkMetaData_01_ShortInfo;
        private CheckBox chkMetaData_01_KeyWords;
        private CheckBox chkMetaData_01_Genre;
        private CheckBox chkMetaData_01_Text;
        private CheckBox chkMetaData_00_Author3;
        private CheckBox chkMetaData_00_Author2;
        private CheckBox chkMetaData_00_Author1;
        private CheckBox chkMetaData_00_Publisher;
        private CheckBox chkMetaData_00_Year;
        private CheckBox chkMetaData_00_Album;
        private CheckBox chkMetaData_00_Role;
        private CheckBox chkMetaData_00_Performer3;
        private CheckBox chkMetaData_00_Performer2;
        private CheckBox chkMetaData_00_Performer1;
        private CheckBox chkMetaData_00_Length;
        private CheckBox chkMetaData_00_ExtID;
        private CheckBox chkMetaData_00_Version;
        private CheckBox chkMetaData_00_AlternativeTitle;
        private CheckBox chkMetaData_00_Title;
        private CheckBox chkMetaData_07_MainGroup_Voice;
        private CheckBox chkMetaData_07_MainGroup_CLX;
        private CheckBox chkMetaData_07_MainGroup_Jingle;

        private TextBox txtMetaData_06_AdditionalInformation;
        private TextBox txtMetaData_06_JobNumber;
        private TextBox txtMetaData_03_MFNID;
        private TextBox txtMetaData_03_DataModifyComputer;
        private TextBox txtMetaData_03_DataModifyMode;
        private TextBox txtMetaData_03_DataCreationComputer;
        private TextBox txtMetaData_03_DataCreationMode;
        private TextBox txtMetaData_03_RecordModifyComputer;
        private TextBox txtMetaData_03_RecordModifyMode;
        private TextBox txtMetaData_03_RecordComputer;
        private TextBox txtMetaData_03_RecordMode;
        private TextBox txtMetaData_02_Cast;
        private TextBox txtMetaData_01_Description;
        private TextBox txtMetaData_01_KeyWords;
        private TextBox txtMetaData_01_ShortInfo;
        private TextBox txtMetaData_01_Text;
        private TextBox txtMetaData_00_YearTo;
        private TextBox txtMetaData_00_YearFrom;
        private TextBox txtMetaData_00_Version;
        private TextBox txtMetaData_00_AlternativeTitle;
        private TextBox txtMetaData_00_ExtID;
        private TextBox txtMetaData_00_Title;

        private DateTimePicker dtpMetaData_03_RecordDateFrom;
        private DateTimePicker dtpMetaData_03_RecordDateTo;
        private DateTimePicker dtpMetaData_03_RecordModifyDateFrom;
        private DateTimePicker dtpMetaData_03_RecordModifyDateTo;
        private DateTimePicker dtpMetaData_03_DataCreationDateFrom;
        private DateTimePicker dtpMetaData_03_DataCreationDateTo;
        private DateTimePicker dtpMetaData_03_DataModifyDateFrom;
        private DateTimePicker dtpMetaData_03_DataModifyDateTo;
        private DateTimePicker dtpMetaData_03_ValidityDateFrom;
        private DateTimePicker dtpMetaData_03_ValidityDateTo;
        private DateTimePicker dtpMetaData_03_CopyrightExpirationDateFrom;
        private DateTimePicker dtpMetaData_03_CopyrightExpirationDateTo;

        private ComboBox cboMetaData_07_MainGroup_Voice;
        private ComboBox cboMetaData_07_MainGroup_CLX;
        private ComboBox cboMetaData_07_MainGroup_Jingle;
        private ComboBox cboMetaData_07_MainGroup_Song;
        private ComboBox cboMetaData_03_Quality;
        private ComboBox cboMetaData_03_SourceHolder;
        private ComboBox cboMetaData_03_Source;
        private ComboBox cboMetaData_03_ArchiveRecorder;
        private ComboBox cboMetaData_03_RecorderUser;
        private ComboBox cboMetaData_03_RecordModifyUser;
        private ComboBox cboMetaData_03_Reviewer;
        private ComboBox cboMetaData_03_DataCreationUser;
        private ComboBox cboMetaData_03_DataModifyUser;
        private ComboBox cboMetaData_00_Editor1;
        private ComboBox cboMetaData_00_Performer1;
        private ComboBox cboMetaData_00_Performer2;
        private ComboBox cboMetaData_00_Performer3;
        private ComboBox cboMetaData_00_Role;
        private ComboBox cboMetaData_00_Album;
        private ComboBox cboMetaData_00_Author1;
        private ComboBox cboMetaData_00_Author2;
        private ComboBox cboMetaData_00_Author3;
        private ComboBox cboMetaData_00_Publisher;
        private ComboBox cboMetaData_01_Genre;
        private ComboBox cboMetaData_02_Contributor;
        private ComboBox cboMetaData_07_OwnerRadio;
        private ComboBox cboMetaData_07_Tempo;
        private ComboBox cboMetaData_07_Style;
        private ComboBox cboMetaData_07_HighCat;
        private ComboBox cboMetaData_00_Language;

        private VScrollBar VScroll1;
        private Panel pctTop;
        private Panel[] pctSearchForm = new Panel[2];

        // btnSearchFlagButton keresési típus gombok (D, S, C, V)
        private Button[] btnSearchFlagButton = new Button[4];
        private Button btnSearchNow;

        // Keresési lekérdezések
        private string[] metaDatSearchQuery = new string[5];

        public void BtnSearchFlagButton_Click(int index)
        {
            try
            {
                metaDataSearchFlagIs = btnSearchFlagButton[index].Text;

                switch (metaDataSearchFlagIs)
                {
                    case "D":
                        if (sSourceSelectedIndex != 0)
                            searchCallerForm.GetType().GetMethod("performSoundSourceSelect")?.Invoke(searchCallerForm, new object[] { 0, false });
                        break;
                    case "S":
                        if (sSourceSelectedIndex != 2)
                            searchCallerForm.GetType().GetMethod("performSoundSourceSelect")?.Invoke(searchCallerForm, new object[] { 2, false });
                        break;
                    case "C":
                        if (sSourceSelectedIndex != 3)
                            searchCallerForm.GetType().GetMethod("performSoundSourceSelect")?.Invoke(searchCallerForm, new object[] { 3, false });
                        break;
                    case "V":
                        if (sSourceSelectedIndex != 4)
                            searchCallerForm.GetType().GetMethod("performSoundSourceSelect")?.Invoke(searchCallerForm, new object[] { 4, false });
                        break;
                }

                MarkSearchFormFlag(metaDataSearchFlagIs);
                SetMetaDataSearchLayoutByFlag(metaDataSearchFlagIs);
                ClearSearchComponents();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"btnSearchFlagButton_Click: {ex.Message}");
            }
        }

        public void BtnSearchNow_Click()
        {
            try
            {
                string query;

                switch (metaDataSearchFlagIs)
                {
                    case "D":
                        metaDatSearchQuery[0] = QueryMetaDataSearch();
                        DataGetSong("SEARCHFORM");
                        break;
                    case "S":
                        metaDatSearchQuery[2] = QueryMetaDataSearch();
                        DataGetSignal("SEARCHFORM");
                        break;
                    case "C":
                        metaDatSearchQuery[3] = QueryMetaDataSearch();
                        break;
                    case "V":
                        metaDatSearchQuery[4] = QueryMetaDataSearch();
                        DataGetVoice("SEARCHFORM");
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"btnSearchNow_Click: {ex.Message}");
            }
        }

        // Checkbox eseménykezelők (csak üzleti logika, UI nincs)
        private void ChkMetaData_07_OwnerRadio_CheckedChanged()
        {
            try
            {
                SetSearchComponentColor("07_OwnerRadio", chkMetaData_07_OwnerRadio.Checked);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"chkMetaData_07_OwnerRadio_Click: {ex.Message}");
            }
        }

        // További CheckBox események hasonló implementációval...
        // Az összes chkMetaData_* eseménykezelő követi ugyanazt a mintát

        // DateTimePicker események
        private void DtpMetaData_03_RecordDateFrom_CloseUp()
        {
            try
            {
                // asxMetaData_03_RecordDateFrom.Caption = date formázás
                // (UI komponens nincs implementálva)
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"dtpMetaData_03_RecordDateFrom_CloseUp: {ex.Message}");
            }
        }

        // Form események
        public void Form_Resize()
        {
            try
            {
                ResizeSearchElements();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"search form resize: {ex.Message}");
            }
        }

        private void ResizeSearchElements()
        {
            try
            {
                // Méretezési logika (UI nincs implementálva)
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"resizeSearchElements: {ex.Message}");
            }
        }

        public void MouseWheel(long mouseKeys, long rotation, long xPos, long yPos)
        {
            try
            {
                if (rotation < 0)
                    wheel += 100;
                else
                    wheel -= 100;

                if (wheel < 0) wheel = 0;
                if (wheel > VScroll1.Maximum) wheel = VScroll1.Maximum;

                VScroll1.Value = (int)wheel;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"MetaData search form MouseWheel: {ex.Message}");
            }
        }

        public void Form_Load()
        {
            try
            {
                VScroll1.Maximum = 2000;
                VScroll1.SmallChange = 50;
                VScroll1.LargeChange = 100;
                VScroll1.Value = VScroll1.Minimum / 2;
                wheel = VScroll1.Value;

                // InitMetaDataSearch_AtStart();
                // SetMetaDataSearchComponentsCaption();
                // OpenMainGroups_Search();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"search form load: {ex.Message}");
            }
        }

        // Segéd metódusok (helyőrzők)
        private void MarkSearchFormFlag(string flag) { }
        private void SetMetaDataSearchLayoutByFlag(string flag) { }
        private void ClearSearchComponents() { }
        private void SetSearchComponentColor(string component, bool enabled) { }
        private string QueryMetaDataSearch() { return string.Empty; }
        private void DataGetSong(string source) { }
        private void DataGetSignal(string source) { }
        private voi
