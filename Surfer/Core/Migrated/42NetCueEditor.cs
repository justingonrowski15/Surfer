
using System;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public class CueEditor
    {
        private bool disablePeakNow;
        private long peakLastCalled;
        private float[] elementDownX = new float[2];
        private bool[] elementDown = new bool[2];
        private Form callerForm;
        private long cueEditorID;
        private string cueEditorCalledFrom;
        private Form browserForm;
        private float cueEditorNonClientHeight;
        private bool canShowStartCue;
        private bool canShowNextCue;
        private bool canShowFadeCue;
        private bool canShowEndCue;
        private long nViewWidthInPixels;
        private long nViewWidthInMs;
        private long mNTotalWavePeaks;
        private long mNPosInMs;
        private long mNSelectedPosInMs;
        private long mNLoopStartPosInMs;
        private long mNLoopEndPosInMs;
        private IntPtr mHBitmap;
        private long mZoomRange;
        private string selectedLoop;
        private bool soundLoaded;
        private float cursorDownX;
        private bool cursorDown;
        private int cursorDiff;
        private float bottomKnobDownX;
        private bool bottomKnobDown;
        private float powerIntroDownX;
        private bool powerIntroDown;
        private bool powerIntroOn;
        private bool condPowerIntroCanPlayFromStart;
        private bool condPowerIntroCanPlayFromMiddle;
        private bool condPowerIntroCanFadeBack;
        private bool blnPowerIntroIsVisible;

        // Loop pozíciók
        private long loopStartCue;
        private long loopIntro;
        private long loopLoopStart;
        private long loopLoopEnd;
        private long loopSelStart;
        private long loopSelEnd;
        private long loopLength;
        private string loopFile;
        private string loopTitle;
        private int loopIntVolume;
        private int loopVolume;
        private long loopTotal;
        private long loopTrackEnd;
        private long loopOutro;
        private long loopFadeOutCue;
        private long loopFadeOut;
        private long loopPowerIntroID;
        private long loopPowerIntroPos;
        private int loopPowerIntroDuck;
        private string loopPowerIntroTitle;
        private long loopPowerIntroMSLength;

        private string whichCue;
        private bool metaDataAddNew;
        private bool metaDataChangeSound;
        private int defDisableCueEditorPeak;
        private int defScrollable;
        private string defApplicationName;

        public void LoadSound(string fileName)
        {
            soundLoaded = false;
            selectedLoop = "main";
            UnhighlightSelectedLoop();
            HideLoopComponents();

            // Amp3 player betöltés logika itt jönne
            // Amp3Cue.LoadSound(0, fileName);
        }

        public void ShowLoopValues()
        {
            if (canShowStartCue)
            {
                if (loopStartCue > 0)
                {
                    // asxLoop(0).Visible = True
                    // lblLoop(0).Visible = True
                    // asxLoopPosition(0).Caption = GetShortMSTime(loopStartCue / 1000)
                    PlaceComponentOnPosition(0, loopStartCue);
                }
                else
                {
                    // asxLoop(0).Visible = False
                    // asxLoopPosition(0).Caption = "00:00.000"
                }
            }

            if (loopIntro > 0)
            {
                // asxLoop(1).Visible = True
                PlaceComponentOnPosition(1, loopIntro);
            }

            if (loopLoopStart > 0)
            {
                PlaceComponentOnPosition(2, loopLoopStart);
            }

            if (loopLoopEnd > 0)
            {
                PlaceComponentOnPosition(3, loopLoopEnd);
            }

            if (loopSelStart > 0)
            {
                PlaceComponentOnPosition(4, loopSelStart);
            }

            if (loopSelEnd > 0)
            {
                PlaceComponentOnPosition(5, loopSelEnd);
                CheckTeaserAndEnableButton();
            }

            if (canShowNextCue && loopOutro > 0)
            {
                PlaceComponentOnPosition(6, loopOutro);
            }

            if (canShowFadeCue && loopFadeOutCue > 0)
            {
                PlaceComponentOnPosition(7, loopFadeOutCue);
            }

            if (loopPowerIntroMSLength > 0)
            {
                // fraPowerIntro.Visible = True
                PlacePowerIntroOnPosition(loopPowerIntroPos);
            }

            if (canShowEndCue && loopTrackEnd > 0)
            {
                PlaceComponentOnPosition(8, loopTrackEnd);
            }

            PlaceComponentOnPosition(-1, mNPosInMs);
        }

        public void PlaceComponentOnPosition(int componentIndex, long nSelPos)
        {
            nViewWidthInPixels = 625; // PictureLoop.Width
            nViewWidthInMs = mNLoopEndPosInMs - mNLoopStartPosInMs;
            float fPixelDurationInMs = (float)nViewWidthInMs / nViewWidthInPixels;

            long nPositionOffsetInMs = nSelPos - mNLoopStartPosInMs;
            long nPositionOffsetInPixels = (long)(nPositionOffsetInMs / fPixelDurationInMs);

            // selComponent.Left = nPositionOffsetInPixels - 1
            // selComponent.ZOrder 0
        }

        public void PlacePowerIntroOnPosition(long nSelPos)
        {
            if (powerIntroDown) return;

            nViewWidthInPixels = 625;
            nViewWidthInMs = mNLoopEndPosInMs - mNLoopStartPosInMs;
            float fPixelDurationInMs = (float)nViewWidthInMs / nViewWidthInPixels;

            long nPositionOffsetInMs = nSelPos - mNLoopStartPosInMs;
            long nPositionOffsetInPixels = (long)(nPositionOffsetInMs / fPixelDurationInMs);

            // selComponent.Left = nPositionOffsetInPixels - 1
            // width számítás
        }

        private void AdjustLoopPosition(float x)
        {
            nViewWidthInPixels = 625;
            nViewWidthInMs = mNLoopEndPosInMs - mNLoopStartPosInMs;
            float fPixelDurationInMs = (float)nViewWidthInMs / nViewWidthInPixels;

            long positionInMS = (long)(mNLoopStartPosInMs + (x * fPixelDurationInMs));

            switch (selectedLoop)
            {
                case "startcue":
                    loopStartCue = positionInMS;
                    break;
                case "intro":
                    loopIntro = positionInMS;
                    break;
                case "loopstart":
                    loopLoopStart = positionInMS;
                    break;
                case "loopend":
                    loopLoopEnd = positionInMS;
                    break;
                case "selstart":
                    loopSelStart = positionInMS;
                    break;
                case "selend":
                    loopSelEnd = positionInMS;
                    break;
                case "nextstart":
                    loopOutro = positionInMS;
                    if (loopOutro > loopTrackEnd) loopOutro = loopTrackEnd;
                    break;
                case "fadeout":
                    loopFadeOutCue = positionInMS;
                    if (loopFadeOutCue > loopTrackEnd) loopFadeOutCue = loopTrackEnd;
                    break;
                case "trackend":
                    loopTrackEnd = positionInMS;
                    if (loopTrackEnd < loopOutro) loopOutro = loopTrackEnd;
                    if (loopTrackEnd < loopFadeOutCue) loopFadeOutCue = loopTrackEnd;
                    break;
                case "main":
                    mNPosInMs = positionInMS;
                    break;
            }

            mNSelectedPosInMs = positionInMS;
        }

        private void SetCursorPointPosition()
        {
            long posInPixels;
            string cursorCaption;
            int cursorInfoPositionOffset;

            switch (selectedLoop)
            {
                case "startcue":
                    posInPixels = 0; // asxLoop(0).Left
                    cursorCaption = "START: 00:00.000";
                    cursorInfoPositionOffset = 1;
                    break;
                case "intro":
                    posInPixels = 0;
                    cursorCaption = "INTRO: 00:00.000";
                    cursorInfoPositionOffset = 1;
                    break;
                case "loopstart":
                    posInPixels = 0;
                    cursorCaption = "LOOP START: 00:00.000";
                    cursorInfoPositionOffset = 1;
                    break;
                case "loopend":
                    posInPixels = 0;
                    cursorCaption = "LOOP END: 00:00.000";
                    cursorInfoPositionOffset = 1;
                    break;
                case "selstart":
                    posInPixels = 0;
                    cursorCaption = "TEASER START: 00:00.000";
                    cursorInfoPositionOffset = 1;
                    break;
                case "selend":
                    posInPixels = 0;
                    cursorCaption = "TEASER END: 00:00.000";
                    cursorInfoPositionOffset = 1;
                    break;
                case "nextstart":
                    posInPixels = 0;
                    cursorCaption = "NEXT START: 00:00.000";
                    cursorInfoPositionOffset = -1;
                    break;
                case "fadeout":
                    posInPixels = 0;
                    cursorCaption = "FADEOUT: 00:00.000";
                    cursorInfoPositionOffset = -1;
                    break;
                case "trackend":
                    posInPixels = 0;
                    cursorCaption = "TRACK END: 00:00.000";
                    cursorInfoPositionOffset = -1;
                    break;
                default:
                    posInPixels = 0;
                    cursorCaption = "CURSOR: 00:00.000";
                    cursorInfoPositionOffset = 1;
                    break;
            }
        }

        private void CheckTeaserAndEnableButton()
        {
            if (cueEditorCalledFrom != "soundbrowser") return;

            if (loopSelEnd > loopSelStart)
            {
                // SetButton CommandOK_Teaser, True, vbBlue
            }
            else
            {
                // SetButton CommandOK_Teaser, False, vbBlue
            }
        }

        public void SetWaveformRange(long nStartPos, long nEndPos)
        {
            mNLoopStartPosInMs = nStartPos;
            mNLoopEndPosInMs = nEndPos;
            // MMS_DrawWaveform()
            ShowLoopValues();
        }

        private void UnhighlightSelectedLoop()
        {
            // Minden loop komponens kijelölés törlése
        }

        private void HideLoopComponents()
        {
            // Minden loop komponens elrejtése
        }

        public bool CheckCuePoints()
        {
            string errString = "";

            if (loopIntro > 0 && loopIntro < loopStartCue)
                errString += "Az INTRO pont csak a START pont után következhet.\n";

            if (loopLoopStart > 0 && loopLoopStart < loopStartCue)
                errString += "Az LOOP1 pont csak a START pont után következhet.\n";

            if (loopLoopEnd > 0 && loopLoopEnd < loopStartCue)
                errString += "Az LOOP2 pont csak a START pont után következhet.\n";

            if (loopLoopEnd < loopLoopStart)
                errString += "Az LOOP2 pont csak a LOOP1 pont után következhet.\n";

            if (loopLoopStart > loopIntro || loopLoopEnd > loopIntro)
                errString += "A LOOP pontok a START és INTRO pontok között lehetnek.\n";

            if (loopSelStart > 0 && loopSelStart < loopStartCue)
                errString += "Az TEASER1 pont csak a START pont után következhet.\n";

            if (loopSelEnd > 0 && loopSelEnd < loopStartCue)
                errString += "Az TEASER2 pont csak a START pont után következhet.\n";

            if (loopSelEnd < loopSelStart)
                errString += "Az TEASER2 pont csak a TEASER1 pont után következhet.\n";

            if (loopTrackEnd < loopFadeOutCue || loopTrackEnd < loopOutro)
                errString += "Az END pont csak a NEXT és FADEOUT pontok után következhet.\n";

            if (errString.Length == 0)
            {
                return true;
            }
            else
            {
                MessageBox.Show("Nem megfelelő CUE pont beállítás: \n" + errString,
                    defApplicationName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }

        private int SetVolume(int volumeDb)
        {
            // dB -> linear konverzió
            return (int)Math.Pow(10, volumeDb / 20.0) * 50;
        }

        private string GetShortMSTime(long seconds)
        {
            TimeSpan ts = TimeSpan.FromSeconds(seconds);
            return string.Format("{0:D2}:{1:D2}.{2:D3}",
                (int)ts.TotalMinutes, ts.Seconds, ts.Milliseconds);
        }
    }
}

