```csharp
using System;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public partial class frmCueEditor2 : Form
    {
        // Public mezők az eredeti VB6 kódból
        public Form callerForm;
        public long cueEditorID;

        // Privát mezők
        private long nViewWidthInPixels;
        private long nViewWidthInMs;
        private long m_nTotalWavePeaks;
        private long m_nPosInMs;
        private long m_nSelectedPosInMs;
        private long m_nLoopStartPosInMs;
        private long m_nLoopEndPosInMs;
        private IntPtr m_hBitmap;
        private long m_ZoomRange;

        private string selectedLoop;
        private bool soundLoaded;

        private float cursorDown_X;
        private bool cursorDown;
        private int cursorDiff;

        private float BottomKnobDown_X;
        private bool BottomKnobDown;

        private float powerIntroDown_X;
        private bool powerIntroDown;

        public bool powerIntroOn;
        public bool COND_PowerIntroCanPlayFromStart;
        public bool COND_PowerIntroCanPlayFromMiddle;
        public bool COND_PowerIntroCanFadeBack;

        private bool blnPowerIntroIsVisible;

        public frmCueEditor2()
        {
            InitializeComponent();
            InitializeForm();
        }

        private void InitializeForm()
        {
            this.KeyPreview = true;
            this.ScaleMode = AutoScaleMode.None;
            cursorDiff = 7;
        }

        private void pctCursor_MouseDown(object sender, MouseEventArgs e)
        {
            try
            {
                cursorDown_X = e.X;
                cursorDown = true;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"pctCursor_MouseDown: {ex.Message}");
            }
        }

        private void pctCursor_MouseMove(object sender, MouseEventArgs e)
        {
            try
            {
                SetMouseCursor(IDC_HAND);

                if (e.Button != MouseButtons.Left) return;
                if (!cursorDown) return;

                float newleft = pctCursor.Left - cursorDown_X + e.X;
                pctCursor.Left = (int)newleft;

                adjustLoopPosition(newleft + cursorDiff);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"pctCursor_MouseMove: {ex.Message}");
            }
        }

        private void pctCursor_MouseUp(object sender, MouseEventArgs e)
        {
            try
            {
                cursorDown = false;
                SetMouseCursor(IDC_ARROW);

                if (Amp3Cue.GetPlayerStatus(0) == SOUND_PLAYING)
                {
                    playSoundInRange();
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"pctCursor_MouseUp: {ex.Message}");
            }
        }

        private void lblLoop_MouseDown(int index, MouseEventArgs e)
        {
            try
            {
                cmdLoopSet_Click(index);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"lblLoop_MouseDown: {ex.Message}");
            }
        }

        private void pctSpaceLoop_Click(object sender, EventArgs e)
        {
            try
            {
                pctSpaceLoop.Focus();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"pctSpaceLoop_Click: {ex.Message}");
            }
        }

        private void pctBottomKnob_MouseDown(object sender, MouseEventArgs e)
        {
            try
            {
                BottomKnobDown_X = e.X;
                BottomKnobDown = true;
                asxViewInformation.Visible = true;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"pctBottomKnob_MouseDown: {ex.Message}");
            }
        }

        private void pctBottomKnob_MouseMove(object sender, MouseEventArgs e)
        {
            try
            {
                SetMouseCursor(IDC_HAND);

                if (e.Button != MouseButtons.Left) return;
                if (!BottomKnobDown) return;

                float newleft = pctBottomKnob.Left - BottomKnobDown_X + e.X;
                if (newleft <= 0) newleft = 0;
                if (newleft >= (pctHorizontalScroll.Width * Screen.PrimaryScreen.BitsPerPixel) - pctBottomKnob.Width)
                    newleft = pctHorizontalScroll.Width * Screen.PrimaryScreen.BitsPerPixel - pctBottomKnob.Width;

                pctBottomKnob.Left = (int)newleft;
                asxViewInformation.Caption = getThisPositionByBottomKnob();
                asxViewInformation.Left = pctBottomKnob.Left + pctBottomKnob.Width + 10;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"pctBottomKnob_MouseMove: {ex.Message}");
            }
        }

        private void pctBottomKnob_MouseUp(object sender, MouseEventArgs e)
        {
            try
            {
                BottomKnobDown = false;
                SetMouseCursor(IDC_ARROW);
                asxViewInformation.Visible = false;
                findThisPositionByBottomKnob();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"pctBottomKnob_MouseUp: {ex.Message}");
            }
        }

        public void cueEditor_loadSound(string fileName)
        {
            try
            {
                this.Cursor = Cursors.WaitCursor;

                soundLoaded = false;
                selectedLoop = "main";
                unHighlightSelectedLoop();
                hideLoopComponents();

                if (Amp3Cue.LoadSound(0, fileName) == ERR_NOERROR)
                {
                    this.Cursor = Cursors.Default;
                    PictureLoop.Invalidate();

                    long nDurationInMs = Amp3Cue.GetSoundDuration(0);
                    Amp3Cue.Waveform.AnalyzeFullSound(0, WAVEFORM_RES_MAXIMUM);
                    Timer1.Enabled = true;
                }
                else
                {
                    this.Cursor = Cursors.Default;
                    MessageBox.Show($"Cannot load file {fileName} {Amp3Cue.LastError}");
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"cueEditor_loadSound: {ex.Message}");
            }
        }

        private void Amp3Cue_WaveAnalysisStop(int nPlayer, long nTotalPeaksDetected, float fPeakDurationInMs)
        {
            try
            {
                pgbLoadingLoop.Visible = false;
                m_nTotalWavePeaks = nTotalPeaksDetected;

                if (m_hBitmap != IntPtr.Zero)
                {
                    DeleteObject(m_hBitmap);
                }

                m_hBitmap = Amp3Cue.Waveform.CreateMemoryBitmapView(0, 0, -1, 
                    PictureLoop.Width, PictureLoop.Height, WAVEFORM_TYPE_MIXED);

                PictureLoop.Refresh();

                m_nLoopStartPosInMs = 0;
                m_nLoopEndPosInMs = Amp3Cue.GetSoundDuration(0);
                m_ZoomRange = m_nLoopEndPosInMs;

                if (!metaDataAddNew)
                {
                    soundLoaded = openLoop(cueEditorID, m_nLoopEndPosInMs);
                }
                else
                {
                    InitializeNewLoop();
                    soundLoaded = true;
                }

                SetupLoopDisplay();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Amp3Cue_WaveAnalysisStop: {ex.Message}");
            }
        }

        private void InitializeNewLoop()
        {
            LOOP_PowerIntroID = 0;
            LOOP_PowerIntroPos = 0;
            LOOP_PowerIntroDuck = 0;
            LOOP_PowerIntroTitle = "";
            LOOP_PowerIntroMSLength = 0;
            setPowerIntroVisible(false);

            LOOP_StartCue = 0;
            LOOP_Intro = 0;
            LOOP_LoopStart = 0;
            LOOP_LoopEnd = 0;
            LOOP_SelStart = 0;
            LOOP_SelEnd = 0;

            LOOP_Length = m_nLoopEndPosInMs;
            LOOP_Title = "";
            LOOP_IntVolume = 0;
            LOOP_Volume = SetVolume(LOOP_IntVolume);

            LOOP_Total = m_nLoopEndPosInMs;
            LOOP_TrackEnd = LOOP_Total;
            LOOP_Outro = LOOP_TrackEnd;
            LOOP_FadeOutCue = LOOP_TrackEnd;
            LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue;
        }

        private void SetupLoopDisplay()
        {
            asxCursorPosition[0].Caption = GetShortMSTime(LOOP_Total / 1000);
            asxViewStart.Caption = GetShortMSTime(0);
            asxViewEnd.Caption = asxCursorPosition[0].Caption;
            asxSelectedView.Caption = asxCursorPosition[0].Caption;

            setLoopLayout();

            pdpTrackVolume.Value = LOOP_IntVolume;
            asxTrackvolume[9].Caption = $"{LOOP_IntVolume} dB";

            if (LOOP_Volume == 0) LOOP_Volume = 50;

            Amp3Cue.SetPlayerVolume(0, LOOP_Volume);
            showZoomPositionInSoundSource();
        }

        private void CommandPlay_Click(object sender, EventArgs e)
        {
            try
            {
                selectedLoop = "main";
                offPowerIntro();
                Amp3Cue.PlaySoundRange(0, m_nPosInMs, -1);

                HandlePowerIntroPlayback();
                pctSpaceLoop.Focus();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CommandPlay_Click: {ex.Message}");
            }
        }

        private void HandlePowerIntroPlayback()
        {
            if (m_nPosInMs <= LOOP_PowerIntroPos)
            {
                COND_PowerIntroCanPlayFromStart = true;
                COND_PowerIntroCanPlayFromMiddle = false;
                COND_PowerIntroCanFadeBack = false;
                Amp3Cue.SetPlayerVolume(0, SetVolume(LOOP_IntVolume));
            }
            else if (m_nPosInMs > LOOP_PowerIntroPos && 
                     m_nPosInMs < LOOP_PowerIntroPos + LOOP_PowerIntroMSLength)
            {
                COND_PowerIntroCanPlayFromStart = false;
                COND_PowerIntroCanPlayFromMiddle = true;
                powerIntroOn = true;
                Amp3Cue.SetPlayerVolume(0, SetVolume(LOOP_IntVolume + LOOP_PowerIntroDuck));
                playPowerIntro(LOOP_PowerIntroID, (m_nPosInMs - LOOP_PowerIntroPos) / 1000);
                COND_PowerIntroCanFadeBack = true;
            }
            else
            {
                COND_PowerIntroCanPlayFromStart = false;
                COND_PowerIntroCanPlayFromMiddle = false;
                Amp3Cue.SetPlayerVolume(0, SetVolume(LOOP_IntVolume));
                COND_PowerIntroCanFadeBack = false;
            }
        }

        private void CommandStop_Click(object sender, EventArgs e)
        {
            try
            {
                offPowerIntro();
                Amp3Cue.StopSound(0);
                pctSpaceLoop.Focus();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CommandStop_Click: {ex.Message}");
            }
        }

        private void CommandOK_Click(object sender, EventArgs e)
        {
            try
            {
                if (whichCue == "song")
                {
                    setLoopValuesBackToMetaData_Songs();
                }
                else if (whichCue == "signal")
                {
                    setLoopValuesBackToMetaData_Jingles();
                }

                Amp3Cue.closeSound(0);
                Timer1.Enabled = false;
                setCueEditorVisibleLayout(false);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CommandOK_Click: {ex.Message}");
            }
        }

        private void Timer1_Tick(object sender, EventArgs e)
        {
            try
            {
                if (!soundLoaded) return;

                if (!cursorDown)
                {
                    showLoopValues();
                    setCursorPointPosition();
                }

                if (m_nPosInMs < 0) m_nPosInMs = 0;
                if (m_nSelectedPosInMs < 0) m_nSelectedPosInMs = 0;

                if (Amp3Cue.GetPlayerStatus(0) != SOUND_PLAYING)
                {
                    asxPosition.Visible = false;
                    return;
                }

                HandlePlaybackPosition();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Timer1_Tick: {ex.Message}");
            }
        }

        private void HandlePlaybackPosition()
        {
            long nCurrPositionInMs = Amp3Cue.GetPlaybackTime(0);

            if (LOOP_PowerIntroMSLength > 0)
            {
                if (COND_PowerIntroCanPlayFromStart && !powerIntroOn)
                {
                    if (nCurrPositionInMs >= LOOP_PowerIntroPos)
                    {
                        COND_PowerIntroCanPlayFromStart = false;
                        Amp3Cue.SetPlayerVolume(0, SetVolume(LOOP_IntVolume + LOOP_PowerIntroDuck));
                        powerIntroOn = true;
                        COND_PowerIntroCanFadeBack = true;
                        playPowerIntro(LOOP_PowerIntroID, 0);
                    }
                }

                if (COND_PowerIntroCanFadeBack)
                {
                    if (nCurrPositionInMs >= (LOOP_PowerIntroPos + LOOP_PowerIntroMSLength))
                    {
                        COND_PowerIntroCanF
