Here is the converted C# code for the 42NET Surfer Media Asset Management legacy VB6 form:

```csharp
using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    /// <summary>
    /// RecEditor - Audio Recording and Editing Form
    /// Legacy VB6 form converted to C# for 42NET Surfer Media Asset Management
    /// </summary>
    public partial class frmReceditor : Form
    {
        // Form state variables
        private int unloadTime;
        private int remotePort;
        private string remoteCommandIS;
        private bool toLogEvents;
        
        // Form movement
        private bool blnMoving;
        private int mouseDownX;
        private int mouseDownY;
        
        // Editor state
        private string selScroll;
        private string editorActionIs;
        private bool editedIs;
        private string afterEditedAction;
        
        // Audio positions (milliseconds)
        private long startPos;
        private long endPos;
        private long displayRangeStart;
        private long displayRangeEnd;
        private long displayRangeDuration;
        private long displayRangeStartPreserve;
        private long displayRangeToPreserve;
        
        // Effect processing
        private bool boolEffectProcessed;
        private long displayEffectRangeStartPreserve;
        private long displayEffectRangeEndToPreserve;
        
        // Recording
        private bool recordAppendMode;
        private bool recordCalledFromFadeEditor;
        private string temporaryFile;
        
        // Database
        private bool updatedVoice;
        private long selVoiceGroupID;
        private long selVoiceID;
        private string selVoiceFile;
        private string selVoiceTitle;
        
        // FlexGrid database state
        private long selFlxVoiceGroupID;
        private long selFlxVoiceID;
        private string selFlxVoiceFile;
        private string selFlxVoiceTitle;
        
        // Form state flags
        private bool formLoaded;
        private bool waveformLoaded;
        private int posIs;
        private bool recendRecordsDeleted;
        
        // Keyboard state
        private bool controlPressed;
        private bool shiftAndKeyPressedI;
        
        // Marker positions
        private long markerInPosition;
        private long markerOutPosition;
        private bool scrollCanStart;
        
        // Mouse selection
        private long mousePressPosMs;
        private float mousePressDiff;
        
        // Teaser creation
        private bool teaserFileExist;
        private string[] teaserArray;
        private bool creatingTeasers;
        private bool creatingUnderlay;
        private int teaserIndex;
        private int teaserMaxIndex;
        private long teaserLengthPrevious;
        private long teaserLengthBeforeMix;
        
        // Zoom state
        private bool isZoomed;
        private string zoomDirection;
        
        // FlexGrid row tracking
        private long sourceRowVoices;
        private int sourceRowCLXComp;
        private int sourceRowTeasers;
        
        // Win32 API constants
        private const int GWL_STYLE = -16;
        private const int WS_SYSMENU = 0x80000;

        public frmReceditor()
        {
            InitializeComponent();
            InitializeFormState();
        }

        private void InitializeFormState()
        {
            unloadTime = 0;
            remotePort = 0;
            remoteCommandIS = string.Empty;
            toLogEvents = false;
            
            blnMoving = false;
            mouseDownX = 0;
            mouseDownY = 0;
            
            selScroll = string.Empty;
            editorActionIs = string.Empty;
            editedIs = false;
            afterEditedAction = string.Empty;
            
            startPos = 0;
            endPos = 0;
            displayRangeStart = 0;
            displayRangeEnd = 0;
            displayRangeDuration = 0;
            displayRangeStartPreserve = 0;
            displayRangeToPreserve = 0;
            
            boolEffectProcessed = false;
            displayEffectRangeStartPreserve = 0;
            displayEffectRangeEndToPreserve = 0;
            
            recordAppendMode = false;
            recordCalledFromFadeEditor = false;
            temporaryFile = string.Empty;
            
            updatedVoice = false;
            selVoiceGroupID = 0;
            selVoiceID = 0;
            selVoiceFile = string.Empty;
            selVoiceTitle = string.Empty;
            
            formLoaded = false;
            waveformLoaded = false;
            posIs = 0;
            recendRecordsDeleted = false;
            
            controlPressed = false;
            shiftAndKeyPressedI = false;
            
            markerInPosition = 0;
            markerOutPosition = 0;
            scrollCanStart = false;
            
            mousePressPosMs = 0;
            mousePressDiff = 0.0f;
            
            teaserFileExist = false;
            teaserArray = new string[0];
            creatingTeasers = false;
            creatingUnderlay = false;
            teaserIndex = 0;
            teaserMaxIndex = 0;
            teaserLengthPrevious = 0;
            teaserLengthBeforeMix = 0;
            
            isZoomed = false;
            zoomDirection = string.Empty;
            
            sourceRowVoices = 0;
            sourceRowCLXComp = 0;
            sourceRowTeasers = 0;
        }

        #region Form Events

        private void frmReceditor_Load(object sender, EventArgs e)
        {
            try
            {
                // Set form caption
                this.Text = "RecEditor";
                
                // Set captions from resources
                SetCaptionsRecEditor();
                
                // Read configuration
                ReadIniCommon();
                
                // Position form
                if (LoadedFromPlayer)
                {
                    SetFormPositionFromPlayer();
                }
                else
                {
                    SetFormPositionStandalone();
                }
                
                // Initialize UI colors and layout
                SetReceditorColor();
                SetLayoutReceditor();
                
                // Initialize audio editor
                InitializeAudioEditor();
                
                // Set user info
                lblStatusInfo.Text = $"       {CurrentUser}";
                
                // Read recorder settings
                ReadINIRecorder();
                ReadINIModeCommon();
                
                // Initialize network listener
                InitializeNetworkListener();
                
                // Load radio buttons
                GetRadiosTo2Buttons();
                
                // Initialize voice groups
                GetVoiceGroups();
                
                // Set current voice group
                if (CurrentVoiceGroupID > 0)
                {
                    SelectItemData(cboVoiceGroups, CurrentVoiceGroupID);
                    selVoiceGroupID = CurrentVoiceGroupID;
                }
                else
                {
                    SelectItemData(cboVoiceGroups, 0);
                    selVoiceGroupID = 0;
                }
                
                // Initialize list size combo
                InitializeListSizeCombo();
                
                // Load voice list
                VoiceFlexInit();
                DataGetVoice(selVoiceGroupID);
                
                // Set initial display
                SetTopDisplay(0);
                
                // Initialize audio recorder
                InitializeAudioRecorder();
                
                // Set encode mode
                SetEncodeMode();
                
                // Set checkbox values
                SetCheckBoxValues();
                
                // Initialize CLX and Teaser grids
                ClxCompFlexInit();
                TeaserFlexInit();
                
                // Set recording mode
                optRecMode[0].Checked = true;
                
                // Initialize VU Meter
                // ActiveSoundRecorder1.VUMeter.Create(0);
                
                // Enable undo
                // ActiveSoundEditor1.UndoEnable(true);
                
                mousePressPosMs = 0;
                
                // Hide effects panel
                pctEffects.Visible = false;
                
                // Set idle time (20 minutes)
                // mvarIdleTime = 600000;
                
                // Start main timer
                tmrMain.Interval = 1000;
                tmrMain.Enabled = true;
                
                formLoaded = true;
                
                // Initialize recording sound card
                InitializeRecordingSoundCard();
                
                // Lock voice title textbox
                txtVoiceTitle.ReadOnly = true;
                
                // Log program start
                LogWrite("Program started", DefAppBuild, string.Empty);
                
                // Set exception handler
                SetUnhandledExceptionFilter();
                
                receditorAppLoaded = true;
                
                btnConnMode[0].Text = DefAdoMode;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"frmReceditor_Load: {ex.Message} Line: {ex.StackTrace}");
            }
        }

        #endregion

        #region Button Events

        private void btnPlayerMover_MouseDown(object sender, MouseEventArgs e)
        {
            try
            {
                if (e.Button == MouseButtons.Left)
                {
                    blnMoving = true;
                    mouseDownX = e.X;
                    mouseDownY = e.Y;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"btnPlayerMover_MouseDown: {ex.Message}");
            }
        }

        private void btnPlayerMover_MouseMove(object sender, MouseEventArgs e)
        {
            try
            {
                if (blnMoving)
                {
                    int newLeft = this.Left + (e.X - mouseDownX);
                    int newTop = this.Top + (e.Y - mouseDownY);
                    
                    this.Left = newLeft;
                    this.Top = newTop;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"btnPlayerMover_MouseMove: {ex.Message}");
            }
        }

        private void btnPlayerMover_MouseUp(object sender, MouseEventArgs e)
        {
            try
            {
                if (e.Button == MouseButtons.Left)
                {
                    blnMoving = false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"btnPlayerMover_MouseUp: {ex.Message}");
            }
        }

        private void btnClose_Click(object sender, EventArgs e)
        {
            try
            {
                if (!LoadedFromPlayer)
                {
                    var result = MessageBox.Show(
                        SysMessagesCommonQuestion[1],
                        DefApplicationName,
                        MessageBoxButtons.OKCancel,
                        MessageBoxIcon.Question);
                    
                    if (result == DialogResult.OK)
                    {
                        DisableTimers();
                        CloseConnection("songs", true);
                        Application.Exit();
                    }
                }
                else
                {
                    remoteCommandIS = "|WSKPL|vocl|";
                    SendCommandToPlayer();
                    tmrUnload.Enabled = true;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"btnClose_Click: {ex.Message}");
            }
        }

        private void btnMinimise_Click(object sender, EventArgs e)
        {
            try
            {
                if (!LoadedFromPlayer)
                {
                    this.WindowState = FormWindowState.Minimized;
                }
                else
                {
                    cmdOK_Click(sender, e);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"btnMinimise_Click: {ex.Message}");
            }
        }

        private void cmdOK_Click(object sender, EventArgs e)
        {
            try
            {
                if (CheckIsEditorActionOn("OK") || CheckIsTeaserActionOn("OK"))
                {
                    pctLeft.Focus();
                    return;
                }
                
                if (editedIs)
                {
                    afterEditedAction = "close";
                    pctQuestion.Visible = true;
                    pctQuestion.BringToFront();
                    lblQuestion.Text = SysMessagesReceditorQuestion[0];
                    pctLeft.Focus();
                    return;
                }
                
                if (LoadedFromPlayer)
                {
                    remoteCommandIS = "|WSKPL|vohi|";
                    SendCommandToPlayer();
                    SetPosition(1);
                }
                
                // Free editing session
                // ActiveSoundEditor1.CloseSound();
                txtVoiceTitle.Text = string.Empty;
                
                // Reset display strings
                asxSelection[0].Text = "00:00.00";
                asxSelection[1].Text = "00:00.00";
                asxSelection[2].Text = "00:00.00";
                
                editorActionIs = string.Empty;
                editedIs = false;
                
                asxEditor[1].Text = "00:00.00";
                
                // Reset display range
                displayRangeStartPreserve = 0;
                
                // Reset voice update flag
                updatedVoice = false;
                optRecMode[0].Checked = true;
                
                // Reset teaser
                pgbTeasers.Visible = false;
                creatingTeasers = false;
                
                // ActiveSoundEditor1.WaveformAnalyzer.FreeMemory();
                
                LogWrite("OK", string.Empty, string.Empty);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"cmdOK_Click: {ex.Message}");
            }
        }

        #endregion

        #region Playback Controls

        private void CommandPlay_Click(object sender, EventArgs e)
        {
            try
            {
                if (!commandPlay.Visible) return;
                
                if (creatingPeek)
                {
                    AddLogEvent("can't record during peek creation");
                    pctLeft.Focus();
                    return;
                }
                
                if (CheckEditorBusyState("play")) return;
                
                if (creatingTeasers || creatingUnderlay)
                {
                    AddLogEvent("can't play during creating Teasers");
                    pctLeft.Focus();
                    return;
                }
                
                FaderCommandPFL(true);
                
                // ActiveSoundEditor1.PlaySound();
                LogWrite("Play from start", txtVoiceTitle.Text, string.Empty);
                
                pctLeft.Focus();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CommandPlay_Click: {ex.Message}");
            }
        }

        private void CommandPlaySelection_Click(object sender, EventArgs e)
        {
            try
            {
                if (creatingPeek)
                {
                    AddLogEvent("can't play during peek creation");
                    pctLeft.Focus();
                    return;
                }
                
                if (CheckEditorBusyState("play")) return;
                
                if (creatingTeasers || creatingUnderlay)
                {
                    AddLogEvent("can't play during creating Teasers");
                    pctLeft.Focus();
                    return;
                }
                
