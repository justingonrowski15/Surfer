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
    /// 42NET Surfer Jingle Palette form - converted from VB6
    /// Handles jingle/sound management for media asset system
    /// </summary>
    public class Frm42JinglePalette
    {
        // Konstansok és változók - Constants and variables
        private const int MAX_JINGLES = 20;
        private const int MAX_GROUPS = 10;
        
        // Timer objektumok
        private System.Threading.Timer tmrJingles;
        private System.Threading.Timer tmrAutoLoad;
        private System.Threading.Timer tmrPause;
        private System.Threading.Timer tmrAdmin;
        
        // Peek meter változók
        private long peekLevelJingles;
        private long peekLevLeftJingles;
        private long peekLevRightJingles;
        
        // Pause mode változók
        private long pauseTime;
        private string timeBeforePause;
        private bool pausedMode;
        
        // Form állapot változók
        private bool formLoaded;
        private bool doNotUpdateCBO;
        private bool jingleIsCopiing;
        private bool jingleMove;
        
        // Jingle adatok tömbök - Arrays for jingle data
        private string[] jingleFlag = new string[MAX_JINGLES + 1];
        private string[] jingleTitle = new string[MAX_JINGLES + 1];
        private string[] jinglePath = new string[MAX_JINGLES + 1];
        private long[] jingleMSlength = new long[MAX_JINGLES + 1];
        private int[] jingleVolume = new int[MAX_JINGLES + 1];
        private int[] jingleInitialVolume = new int[MAX_JINGLES + 1];
        private long[] jingleID = new long[MAX_JINGLES + 1];
        
        // Jingle control state
        private int jingleOpenedGroup;
        private int jingleStarted;
        private int jingleSelectedMoveIndex;
        private int jingleView;
        private int jinglePlayMode;
        private string jingleSetAsFlag;
        private bool jinglesAutoLoad;
        private int dialogJingleIndex;
        private int deletedJingleIndex;
        
        // Audio handle
        private long jingleHandle;
        private long dialogSoundhandle;
        
        // Database/config változók
        private int thisRadioID;
        private long metaDataRadioOwnerIsMain;
        private string defPlaylistFileName;
        private string defSoundBrowserPath;
        private string defCommonDataPath;
        private string INIFileName;
        private string INIFileNameThisApp;
        
        // Import settings
        private string defSurferJinglesImportInto;
        private int defSurferJinglesImportCategory_Jingles;
        private int defSurferJinglesImportCategory_Voices;
        private int defSurferJinglesPausedMode;
        
        // Dialog state
        private bool dialogVisible;
        private string dialogCalledFrom;
        private int dialogCalledFromIndex;
        
        // Admin mode
        private string adminModeSoundBrowser;
        private bool jinglesAppLoaded;
        
        // Database table/column names
        private string defTblJinglePalette;
        private string defJinglePaletteOwnRadio;
        private string defJinglePalette;
        private string defJinglePaletteBankTitle;
        private string defJinglePaletteOrder;
        private string defJinglePaletteFlag;
        private string defJinglePaletteTitle;
        private string defJinglePalettePath;
        private string defJinglePaletteMSLength;
        private string defJinglePaletteVolume;
        private string defJinglePaletteSoundID;
        private string defTblJingle;
        private string def_00_JingleGroup;
        private string def_00_ID;
        
        /// <summary>
        /// Jingle beállítás mint... (Set jingle as...)
        /// </summary>
        private void BtnJingleSetAs_Click(int index)
        {
            try
            {
                doNotUpdateCBO = true;
                
                if (index == 0)
                {
                    // Beállítás jingle-ként (Set as jingle)
                    jingleSetAsFlag = "S";
                    defSurferJinglesImportInto = "S";
                    
                    // Jingle csoportok betöltése (Load jingle groups)
                    GetJingleGroupsToCBO();
                    SelectItemData(defSurferJinglesImportCategory_Jingles);
                }
                else
                {
                    // Beállítás voice-ként (Set as voice)
                    jingleSetAsFlag = "V";
                    defSurferJinglesImportInto = "V";
                    
                    // Voice csoportok betöltése (Load voice groups)
                    GetVoiceGroupsToCBO();
                    SelectItemData(defSurferJinglesImportCategory_Voices);
                }
                
                // Mentés INI fájlba (Save to INI file)
                WriteINI("Cart", "ImportTo", defSurferJinglesImportInto, INIFileNameThisApp);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"btnJingleSetAs_Click: {ex.Message}");
            }
            finally
            {
                doNotUpdateCBO = false;
            }
        }
        
        /// <summary>
        /// Jingle csoport változás esemény (Jingle group change event)
        /// </summary>
        private void CboJingleSetAsGroup_Click()
        {
            try
            {
                if (!formLoaded || doNotUpdateCBO) return;
                
                if (defSurferJinglesImportInto == "S")
                {
                    defSurferJinglesImportCategory_Jingles = GetSelectedItemData();
                }
                else
                {
                    defSurferJinglesImportCategory_Voices = GetSelectedItemData();
                }
                
                WriteINI("Cart", "JingleCat", defSurferJinglesImportCategory_Jingles.ToString(), INIFileNameThisApp);
                WriteINI("Cart", "VoiceCat", defSurferJinglesImportCategory_Voices.ToString(), INIFileNameThisApp);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"cboJingleSetAsGroup_Click: {ex.Message}");
            }
        }
        
        /// <summary>
        /// Jingle nézet váltás (Switch jingle view)
        /// </summary>
        private void BtnJingleView_Click(int index)
        {
            try
            {
                jingleView = index;
                SetJingleView(jingleView);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"btnJingleView_Click: {ex.Message}");
            }
        }
        
        /// <summary>
        /// Automatikus betöltés be/ki (Auto-load toggle)
        /// </summary>
        private void BtnJingleAutoLoad_Click()
        {
            try
            {
                jinglesAutoLoad = !jinglesAutoLoad;
                
                if (jinglesAutoLoad)
                {
                    tmrAutoLoad?.Change(0, 10000);
                }
                else
                {
                    tmrAutoLoad?.Change(System.Threading.Timeout.Infinite, System.Threading.Timeout.Infinite);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"btnJingleAutoLoad_Click: {ex.Message}");
            }
        }
        
        /// <summary>
        /// Jingle csoport gomb kattintás (Jingle group button click)
        /// </summary>
        public void BtnJingleGroup_Click(int index)
        {
            try
            {
                if (jingleStarted > 0) return;
                
                jingleOpenedGroup = index;
                
                ClearJingles();
                
                if (index < 10)
                {
                    OpenJingles(thisRadioID, index);
                }
                else if (index == 10)
                {
                    OpenDynamicJingles();
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"btnJingleGroup_Click: {ex.Message}");
            }
        }
        
        /// <summary>
        /// Jingle gomb kattintás - lejátszás/stop (Jingle button click - play/stop)
        /// </summary>
        private void BtnJingleButton_Click(int index)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(jingleFlag[index])) return;
                if (jingleIsCopiing) return;
                if (jinglePlayMode == 1) return; // Drag mode
                
                string jingleFile = GetTotalPathBySoundPath(jingleFlag[index], jinglePath[index]);
                
                if (!FileExists(jingleFile))
                {
                    ErrorLogWrite("CATCH-ERR", $"Hiányzó fájl: {jingleFile}");
                    return;
                }
                
                // Lejátszás vagy megállítás (Play or stop)
                if (!IsJinglePlaying(index))
                {
                    PlayJingle(index, jingleFile);
                }
                else
                {
                    if (defSurferJinglesPausedMode == 1)
                    {
                        TogglePauseJingle(index);
                    }
                    else
                    {
                        OffJingle(index);
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"btnJingleButton_Click: {ex.Message}");
            }
        }
        
        /// <summary>
        /// Jingle lejátszása (Play jingle)
        /// </summary>
        private void PlayJingle(int index, string jingleFile)
        {
            try
            {
                if (jingleStarted > 0)
                {
                    OffJingle(jingleStarted);
                }
                
                SetJingleDevice();
                
                if (BASS_ChannelIsActive(jingleHandle))
                {
                    BASS_StreamFree(jingleHandle);
                }
                
                jingleHandle = BASS_StreamCreateFile(false, jingleFile, 0, 0, BASS_STREAM_AUTOFREE);
                
                if (BASS_ChannelPlay(jingleHandle, false) == 0)
                {
                    ErrorLogWrite("CATCH-ERR", $"Nem játszható le: {jingleFile} {GetErrorCode(BASS_ErrorGetCode())}");
                }
                else
                {
                    SetProperJingleBackGround(index, true);
                    jingleStarted = index;
                    tmrJingles?.Change(0, 100);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"PlayJingle: {ex.Message}");
            }
        }
        
        /// <summary>
        /// Jingle megállítása (Stop jingle)
        /// </summary>
        private void OffJingle(int index)
        {
            try
            {
                tmrJingles?.Change(System.Threading.Timeout.Infinite, System.Threading.Timeout.Infinite);
                tmrPause?.Change(System.Threading.Timeout.Infinite, System.Threading.Timeout.Infinite);
                
                if (BASS_ChannelIsActive(jingleHandle))
                {
                    BASS_ChannelStop(jingleHandle);
                    BASS_StreamFree(jingleHandle);
                }
                
                PeakShowJingleClear();
                SetProperJingleBackGround(index, false);
                SetThisJingleTimeColor(jingleFlag[index], index);
                
                jingleStarted = 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"OffJingle: {ex.Message}");
            }
        }
        
        /// <summary>
        /// Pause mód váltása (Toggle pause mode)
        /// </summary>
        private void TogglePauseJingle(int index)
        {
            try
            {
                int channelState = BASS_ChannelIsActive(jingleHandle);
                
                if (channelState == BASS_ACTIVE_PLAYING)
                {
                    tmrJingles?.Change(System.Threading.Timeout.Infinite, System.Threading.Timeout.Infinite);
                    BASS_ChannelPause(jingleHandle);
                    ShowPause(true);
                }
                else if (channelState == BASS_ACTIVE_PAUSED)
                {
                    ShowPause(false);
                    BASS_ChannelPlay(jingleHandle, false);
                    tmrJingles?.Change(0, 100);
                }
                else
                {
                    OffJingle(index);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"TogglePauseJingle: {ex.Message}");
            }
        }
        
        /// <summary>
        /// Jingle hozzáadása (Add jingle)
        /// </summary>
        private void BtnAddJingle_Click(int index)
        {
            try
            {
                dialogCalledFrom = "jinglepalette";
                dialogCalledFromIndex = -1;
                dialogJingleIndex = index;
                
                if (dialogVisible)
                {
                    // Dialog már megnyitva (Dialog already open)
                    BringDialogToFront();
                }
                else
                {
                    ShowDialog();
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"btnAddJingle_Click: {ex.Message}");
            }
        }
        
        /// <summary>
        /// Jingle törlése (Delete jingle)
        /// </summary>
        private void BtnDeleteJingle_Click(int index)
        {
            try
            {
                if (string.IsNullOrEmpty(jingleTitle[index])) return;
                
                deletedJingleIndex = index;
                AskQuestion($"Biztos törölni akarja?\n{jingleTitle[index]}", "deletejingle");
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"btnDeleteJingle_Click: {ex.Message}");
            }
        }
        
        /// <summary>
        /// Jinglek törlése paletteről (Delete jingle from palette)
        /// </summary>
        public void DeleteThisJingleFromPalette(int index)
        {
            try
            {
                jingleFlag[index] = "";
                jingleTitle[index] = "";
                jinglePath[index] = "";
                jingleMSlength[index] = 0;
                jingleVolume[index] = 0;
                jingleInitialVolume[index] = 0;
                jingleID[index] = 0;
                
                if (jingleOpenedGroup < 10)
                {
                    SaveJingle(metaDataRadioOwnerIsMain, jingleOpenedGroup, index);
                }
                else
                {
                    SaveDynamicJingle(index);
                }
                
