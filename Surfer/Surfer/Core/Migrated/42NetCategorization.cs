```csharp
using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public class Frm42NetCategorization
    {
        // Engedély változók
        private bool PERM_APP_06_mus_songs;
        private bool PERM_APP_06_mus_jingles;

        // Változók
        private string selScroll;
        private bool recordSortSearch;
        private long editGridRow_Categorization;
        private int editGridCol_Categorization;
        private long editGridRow_Jingles;
        private int editGridCol_Jingles;
        private bool disableCBOChangeEvent_Jingles;
        private bool sSourceDrag_Songs;
        private bool sSourceDrag_Jingles;
        private string receiverIsRised;
        private int recordSortCol;
        private string recordSortWay;
        private int catSortCol;
        private string catSortWay;
        private long topRecRow;
        private long selRecRow;
        private long prevRecRow;
        private long prevJingleRow;
        private bool controlPressed_Categorization;
        private string metaDataFlagIs;
        private long SPflHandle;

        // Dalok - Emelő gombok
        private void BtnRaiseCategoryReceiver_Click()
        {
            try
            {
                if (receiverIsRised != "category")
                {
                    receiverIsRised = "category";
                }
                else
                {
                    receiverIsRised = "";
                }

                ResizeCategorizationElements();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector RaiseCategoryReceiver: " + ex.Message);
            }
        }

        private void BtnRaiseStyleReceiver_Click()
        {
            try
            {
                if (receiverIsRised != "style")
                {
                    receiverIsRised = "style";
                }
                else
                {
                    receiverIsRised = "";
                }

                ResizeCategorizationElements();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector RaiseStyleReceiver: " + ex.Message);
            }
        }

        private void BtnRaiseTempoReceiver_Click()
        {
            try
            {
                if (receiverIsRised != "tempo")
                {
                    receiverIsRised = "tempo";
                }
                else
                {
                    receiverIsRised = "";
                }

                ResizeCategorizationElements();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector RaiseTempoReceiver: " + ex.Message);
            }
        }

        private void BtnRaiseLanguageReceiver_Click()
        {
            try
            {
                if (receiverIsRised != "language")
                {
                    receiverIsRised = "language";
                }
                else
                {
                    receiverIsRised = "";
                }

                ResizeCategorizationElements();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector RaiseLanguageReceiver: " + ex.Message);
            }
        }

        // FlexGrid események - Dalok küldő
        private void FlxRecordsSender_Click(DataGridView grid)
        {
            try
            {
                if (grid.Rows.Count == 1) return;

                selScroll = "records";

                // Oszlop szerinti rendezés logika
                // Grid fejléc kattintás kezelése
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector flxRecordsSender_Click: " + ex.Message);
            }
        }

        private void FlxRecordsSender_MouseDown(DataGridView grid, MouseEventArgs e)
        {
            try
            {
                HideRecordsSenderComponents();

                if (!PERM_APP_06_mus_songs) return;

                recordSortSearch = false;

                // Sor kijelölés és színezés logika
                // Előző sor színének visszaállítása
                // CTRL lenyomás kezelése többszörös kijelöléshez
                // PFL lejátszás kezelése
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector records mousedown: " + ex.Message);
            }
        }

        private void FlxRecordsSender_DblClick(DataGridView grid)
        {
            try
            {
                // Szerkesztés megkezdése a dupla kattintott cellán
                // Oszlop szerint különböző szerkesztési módok
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "flxRecordsSender_DblClick: " + ex.Message);
            }
        }

        private void FlxRecordsSender_KeyDown(KeyEventArgs e)
        {
            try
            {
                switch (e.KeyCode)
                {
                    case Keys.ControlKey:
                        controlPressed_Categorization = true;
                        break;
                    case Keys.ShiftKey:
                        break;
                    case Keys.Delete:
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "flxRecordsSender_KeyDown: " + ex.Message);
            }
        }

        private void FlxRecordsSender_KeyUp(KeyEventArgs e)
        {
            try
            {
                switch (e.KeyCode)
                {
                    case Keys.ControlKey:
                        controlPressed_Categorization = false;
                        break;
                    case Keys.ShiftKey:
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "flxRecordsSender_KeyUp: " + ex.Message);
            }
        }

        private void HideRecordsSenderComponents()
        {
            try
            {
                // txtSetSongText.Visible = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "hideRecordsSenderComponents: " + ex.Message);
            }
        }

        private void TxtSetSongText_KeyPress(TextBox txt, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == (char)Keys.Enter)
                {
                    string newText = txt.Text.Trim();
                    string targetField = "";
                    string targetQuery = "";

                    switch (editGridCol_Categorization)
                    {
                        case 1: // cím
                            newText = SetDatabaseTextFieldNews(newText, 54);
                            newText = LwrToUpprCase(newText);
                            newText = newText.Replace("'", "chr(39)");
                            targetField = "def_00_Title";
                            break;
                        case 19: // év
                            int newNumber = int.Parse(txt.Text);
                            targetField = "def_00_Year";
                            break;
                        case 39: // verzió
                            newText = SetDatabaseTextFieldNews(newText, 36);
                            newText = newText.Trim().Replace("(", "").Replace(")", "");
                            newText = LwrToUpprCase(newText);
                            newText = newText.Replace("'", "chr(39)");
                            targetField = "def_00_Version";
                            break;
                        case 40: // shortinfo
                            newText = SetDatabaseTextFieldNews(newText, 36);
                            newText = newText.Trim().Replace("(", "").Replace(")", "");
                            newText = LwrToUpprCase(newText);
                            newText = newText.Replace("'", "chr(39)");
                            targetField = "def_01_ShortInfo";
                            break;
                    }

                    // Grid frissítése és adatbázis UPDATE
                    txt.Visible = false;
                }
                else if (e.KeyChar == (char)Keys.Escape)
                {
                    txt.Visible = false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "txtSetSongText_KeyPress: " + ex.Message);
            }
        }

        // Kijelölés kezelése
        private void BtnSelectAllInList_Songs_Click(DataGridView grid)
        {
            try
            {
                for (int lRow = 1; lRow < grid.Rows.Count; lRow++)
                {
                    // Összes sor kijelölése zöld háttérrel
                }
                CountSelectedSongs(grid);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector btnSelectAllInList_Songs_Click: " + ex.Message);
            }
        }

        private void BtnDeselect_Songs_Click(DataGridView grid)
        {
            try
            {
                for (int lRow = 1; lRow < grid.Rows.Count; lRow++)
                {
                    // Összes kijelölés törlése
                }
                CountSelectedSongs(grid);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector btnDeselect_Songs_Click: " + ex.Message);
            }
        }

        private long CountSelectedSongs(DataGridView grid)
        {
            try
            {
                int selectedItems = 0;

                for (int lRow = 1; lRow < grid.Rows.Count; lRow++)
                {
                    // Kijelölt elemek számlálása
                }

                return selectedItems;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector countSelectedSongs: " + ex.Message);
                return 0;
            }
        }

        // Vevő események - Kategória
        private void HighlightThisRow(DataGridView grid, int selRow, int startRow, int startCol, int endCol)
        {
            try
            {
                // Kiemelt sor színezése
                for (int lRow = 1; lRow < grid.Rows.Count; lRow++)
                {
                    for (int lCol = startCol; lCol <= endCol; lCol++)
                    {
                        // Alapszín visszaállítása
                    }
                }

                if (selRow != -1)
                {
                    // Kiválasztott sor kiemelése zölddel
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "highlightThisRowNonID: " + ex.Message);
            }
        }

        private void BtnSourceIsCategory_Click()
        {
            try
            {
                // Kategória forrás kiválasztása/törlése
                ShowRecordsMatchAllCriteria();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector btnSourceIsCategory_Click: " + ex.Message);
            }
        }

        private void BtnSourceIsStyle_Click()
        {
            try
            {
                // Stílus forrás kiválasztása/törlése
                ShowRecordsMatchAllCriteria();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector btnSourceIsStyle_Click: " + ex.Message);
            }
        }

        private void BtnSourceIsTempo_Click()
        {
            try
            {
                // Tempó forrás kiválasztása/törlése
                ShowRecordsMatchAllCriteria();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector btnSourceIsTempo_Click: " + ex.Message);
            }
        }

        private void BtnSourceIsLanguage_Click()
        {
            try
            {
                // Nyelv forrás kiválasztása/törlése
                ShowRecordsMatchAllCriteria();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector btnSourceIsLanguage_Click: " + ex.Message);
            }
        }

        private void BtnSourceIsFit_Click()
        {
            try
            {
                // Tetsző forrás kiválasztása/törlése
                ShowRecordsMatchAllCriteria();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector btnSourceIsFit_Click: " + ex.Message);
            }
        }

        private void BtnSourceIsAct_Click()
        {
            try
            {
                // Szerkeszthető forrás kiválasztása/törlése
                ShowRecordsMatchAllCriteria();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector btnSourceIsAct_Click: " + ex.Message);
            }
        }

        private void BtnSourceIsInList_Click()
        {
            try
            {
                // PlayerBen forrás kiválasztása/törlése
                ShowRecordsMatchAllCriteria();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector btnSourceIsInList_Click: " + ex.Message);
            }
        }

        private void ShowRecordsMatchAllCriteria()
        {
            try
            {
                string searchQuery = "";

                // Kategória szűrés
                // Stílus szűrés
                // Tempó szűrés
                // Nyelv szűrés
                // Tetsző szűrés
                // Aktuális szűrés
                // Lista szűrés

                // Adatok lekérdezése
                // DataGetSong_Categorization("THIS", searchQuery);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector showRecordsMatchAllCriteria: " + ex.Message);
            }
        }

        // Dzsinglerek kezelése
        private void BtnSourceIsJingleGroup_Click()
        {
            try
            {
                ShowJinglesMatchAllCriteria();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector btnSourceIsJingleGroup_Click: " + ex.Message);
            }
        }

        private void BtnJingleInAutomaticSelection_Click(int index)
        {
            try
            {
                ShowJinglesMatchAllCriteria();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector btnJingleInAutomaticSelection_Click: " + ex.Message);
            }
        }

        private void BtnSourceIsAutomaticSelection_Click()
        {
            try
            {
                ShowJinglesMatchAllCriteria();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector btnSourceIsAct_Click: " + ex.Message);
            }
        }

        private void ShowJinglesMatchAllCriteria()
        {
            try
            {
                string searchQuery = "";

                // Dzsingle csoport szűrés
                // Automatikus választás szűrés

                // Adatok lekérdezése
                // DataGetJingles_Categorization(searchQuery);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Selector showJinglesMatchAllCriteria: " + ex.Message);
            }
        }

        private long CountSelectedJingles(DataGridView grid)
        {
            try
            {
                int selectedItems = 
