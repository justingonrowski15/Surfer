
using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic.Controls;
using Surfer.Core.LegacyLogic.Multimedia;

namespace Surfer.Core.LegacyLogic
{
    public partial class Frm42RecEditor : Form
    {
        // Feltételek (conditions)
        private bool waveformLoaded;
        private string editorActionIs;
        private string afterEditedAction;
        private bool scrollCanStart;
        private bool isZoomed;
        private string zoomDirection;
        private bool editedIs;
        private bool creatingPeek;
        private bool creatingTeasers;
        private bool creatingUnderlay;
        private bool recordCalledFromFadeEditor;
        private bool updatedVoice;
        private string temporaryFile;

        // Mentés (save)
        public string SelVoiceFile { get; set; }
        public long SelVoiceID { get; set; }
        public string SelVoiceTitle { get; set; }
        public long SelVoiceGroupID { get; set; }

        // Átmeneti tárolás drag-drop műveletekhez
        private string tempOpenAnyTitle;
        private string tempOpenAnyFile;
        private string tempDragCommand;

        // Szerkesztő feltételek
        private bool m_bRecAppendMode;

        // Globális szerkesztő pozíció értékek
        private long m_nMousePressPos;
        private float m_nMousePressDiff;
        private long startPos;
        private long endPos;
        private long displayRangeStart;
        private long displayRangeEnd;
        private long displayRangeDuration;
        private long displayRangeStartPreserve;
        private long displayRangeToPreserve;
        private bool boolEffectProcessed;
        private long displayEffectRangeStartPreserve;
        private long displayEffectRangeEndToPreserve;

        private long markerInPosition;
        private long markerOutPosition;
        private bool controlPressed;
        private bool shiftAndKeyPressed_I;

        private long[] cuePointPositionArray;
        private long[] cuePointPositionArray_temp;

        private long editedRangeStart;
        private long editedRangeEnd;
        private long editedDuration;
        private string editedWas;

        // Teaser
        private int teaserIndex;
        private int teaserMaxIndex;
        private bool teaserFileExist;

        private bool volumeIsLocked;
        private string volumeIs;
        private bool dontExit;
        private bool selectionChangedOnPause;
        private bool disableScrollActions;

        public Frm42RecEditor()
        {
            InitializeComponent();
            InitializeEditor();
        }

        private void InitializeEditor()
        {
            waveformLoaded = false;
            editorActionIs = string.Empty;
            scrollCanStart = false;
            isZoomed = false;
            editedIs = false;
            creatingPeek = false;
            creatingTeasers = false;
            creatingUnderlay = false;
            volumeIsLocked = true;
            dontExit = false;
            selectionChangedOnPause = false;
            disableScrollActions = false;
        }

        private void Amp3dj1_SoundStopped(int nPlayer)
        {
            try
            {
                // LevelMeter beállítás (VU mérő)
                // LevelMeter3.Level = 10;
                // LevelMeter4.Level = 10;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Amp3dj1_SoundStopped: {ex.Message}");
            }
        }

        private void Amp3dj1_VUMeterValueChange(int nPlayer, int nPeakLeft, int nPeakRight)
        {
            try
            {
                // VU mérő frissítés
                // LevelMeter3.Level = nPeakLeft / 327;
                // LevelMeter4.Level = nPeakRight / 327;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Amp3dj1_VUMeterValueChange: {ex.Message}");
            }
        }

        private void CmdImport_Click(object sender, EventArgs e)
        {
            try
            {
                if (CheckIsEditorActionOn("Import click") || CheckIsTeaserActionOn("Import click"))
                {
                    // pctLeft.SetFocus();
                    return;
                }

                if (editedIs)
                {
                    afterEditedAction = "import";
                    // lblQuestion.Caption megjelenítés
                    // pctQuestion.Visible = true;
                    return;
                }

                using (OpenFileDialog dlg = new OpenFileDialog())
                {
                    dlg.Title = "Hanganyag importálása";
                    dlg.Filter = "Hanganyagok (*.mp3;*.mp2;*.wav)|*.mp3;*.mp2;*.wav|mp3 hanganyagok (*.mp3)|*.mp3|mp2 hanganyagok (*.mp2)|*.mp2|Windows PCM (*.wav)|*.wav";
                    
                    if (dlg.ShowDialog() != DialogResult.OK || string.IsNullOrEmpty(dlg.FileName))
                    {
                        return;
                    }

                    string sFile = dlg.FileName;
                    string sFileTitle = System.IO.Path.GetFileNameWithoutExtension(dlg.FileName);
                    
                    // txtVoiceTitle.Text = sFileTitle;
                    updatedVoice = false;

                    if (System.IO.File.Exists(sFile))
                    {
                        editedIs = true;
                        EditorLoadFile(sFile);
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"cmdImport_Click: {ex.Message}");
            }
        }

        private void EditorLoadFile(string fileName)
        {
            try
            {
                if (string.IsNullOrEmpty(fileName))
                {
                    return;
                }

                // pctEditorActivity.Visible = true;
                
                // Betöltési logika implementálása szükséges
                // ActiveSoundEditor hangfájl betöltés
                
                string markersFile = System.IO.Path.ChangeExtension(fileName, ".mrk");
                if (System.IO.File.Exists(markersFile))
                {
                    // Markerek betöltése
                    AddStoredCuePointsToArray(markersFile);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"EditorLoadFile: {ex.Message}");
            }
        }

        private void AddStoredCuePointsToArray(string selMarkerFile)
        {
            try
            {
                cuePointPositionArray = null;
                
                if (!System.IO.File.Exists(selMarkerFile))
                {
                    return;
                }

                var cuePoints = new System.Collections.Generic.List<long>();
                
                using (var reader = new System.IO.StreamReader(selMarkerFile))
                {
                    string line;
                    while ((line = reader.ReadLine()) != null)
                    {
                        line = line.Trim().ToLower();
                        if (line.Contains("uniqueid"))
                        {
                            // Marker pozíció hozzáadása
                            // long position = ActiveSoundEditor1.WaveformAnalyzer.VerticalLineGetPosition(cuePoints.Count + 1);
                            // cuePoints.Add(position);
                        }
                    }
                }

                cuePointPositionArray = cuePoints.ToArray();
                ListCuePoints();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"AddStoredCuePointsToArray: {ex.Message}");
            }
        }

        private void ListCuePoints()
        {
            try
            {
                // FlexGrid lista frissítés logika
                // flxCuePoints műveletek
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"ListCuePoints: {ex.Message}");
            }
        }

        private bool CheckIsEditorActionOn(string callerCommand)
        {
            try
            {
                bool isOn = false;
                string thisEditorActionIs = editorActionIs;

                switch (editorActionIs)
                {
                    case "build waveform":
                    case "display waveform":
                    case "play":
                    case "record":
                    case "loading":
                    case "saving":
                    case "edit":
                        isOn = true;
                        break;
                    default:
                        isOn = false;
                        break;
                }

                if (creatingPeek)
                {
                    isOn = true;
                    thisEditorActionIs += " creating Peek";
                }

                if (isOn)
                {
                    ErrorLogWrite("", $"can't {callerCommand} during {thisEditorActionIs}");
                }

                return isOn;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CheckIsEditorActionOn: {ex.Message}");
                return false;
            }
        }

        private bool CheckIsTeaserActionOn(string callerCommand)
        {
            try
            {
                if (creatingTeasers)
                {
                    ErrorLogWrite("", $"can't {callerCommand} during creating Teasers");
                    return true;
                }

                if (creatingUnderlay)
                {
                    ErrorLogWrite("", $"can't {callerCommand} during creating Underlay");
                    return true;
                }

                return false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CheckIsTeaserActionOn: {ex.Message}");
                return false;
            }
        }

        private void ErrorLogWrite(string type, string message)
        {
            // Naplózási logika implementálása
            System.Diagnostics.Debug.WriteLine($"[{type}] {message}");
        }
    }
}

