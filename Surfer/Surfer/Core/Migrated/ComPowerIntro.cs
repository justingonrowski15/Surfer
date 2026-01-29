
using System;
using System.IO;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComPowerIntro
    {
        private static long[] PFLPowerIntro_ReadBuf;

        public static void readPeekFilePowerIntro()
        {
            try
            {
                string peakFile = GetTotalPath("S", LOOP_PowerIntroID);
                peakFile = peakFile.Substring(0, peakFile.Length - 4) + ".42p";

                PFLPowerIntro_ReadBuf = new long[WF_WIDTH_];

                using (FileStream fs = new FileStream(peakFile, FileMode.Open, FileAccess.Read))
                using (BinaryReader reader = new BinaryReader(fs))
                {
                    for (int i = 0; i < WF_WIDTH_; i++)
                    {
                        if (fs.Position < fs.Length)
                        {
                            PFLPowerIntro_ReadBuf[i] = reader.ReadInt32();
                        }
                        else
                        {
                            PFLPowerIntro_ReadBuf[i] = 0;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"readPeekFilePowerIntro: {ex.Message}");
            }
        }

        public static void WaveFormDrawPowerIntro()
        {
            try
            {
                int lLine;
                int HEIGHT_SIGNAL;
                double multipleCoeffs;
                int lLine_SignalWidth;
                double wDividerSignal;

                long[] tmpBuf = new long[WF_WIDTH_];

                for (int t = 0; t < WF_WIDTH_; t++)
                {
                    tmpBuf[t] = PFLPowerIntro_ReadBuf[t];
                }

                var fraPowerIntro = frmCueEditor2.fraPowerIntro;
                
                HEIGHT_SIGNAL = (int)(fraPowerIntro.Height * 0.5);
                fraPowerIntro.AutoRedraw = true;
                fraPowerIntro.Cls();

                fraPowerIntro.BackColor = 0x000000;

                wDividerSignal = fraPowerIntro.Width / (WF_WIDTH_ * Screen.TwipsPerPixelX);

                fraPowerIntro.ForeColor = 0xFFFF00;

                fraPowerIntro.DrawWidth = 1;
                multipleCoeffs = HEIGHT_SIGNAL / 40000.0;

                if (tmpBuf == null || tmpBuf.Length == 0)
                {
                    return;
                }

                for (lLine = 0; lLine < tmpBuf.Length; lLine++)
                {
                    lLine_SignalWidth = (int)(lLine * wDividerSignal * Screen.TwipsPerPixelX);
                    fraPowerIntro.Line(
                        lLine_SignalWidth, 
                        (int)(HEIGHT_SIGNAL + (tmpBuf[lLine] * multipleCoeffs)),
                        lLine_SignalWidth, 
                        (int)(HEIGHT_SIGNAL - (tmpBuf[lLine] * multipleCoeffs))
                    );
                }
                
                fraPowerIntro.AutoRedraw = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"WaveFormDrawPowerIntro: {ex.Message}");
            }
        }

        private static string GetTotalPath(string pathType, int loopId)
        {
            throw new NotImplementedException("GetTotalPath method needs to be implemented");
        }

        private static void ErrorLogWrite(string level, string message)
        {
            throw new NotImplementedException("ErrorLogWrite method needs to be implemented");
        }

        private static int WF_WIDTH_ = 0;
        private static int LOOP_PowerIntroID = 0;
        
        private static class Screen
        {
            public static double TwipsPerPixelX = 15.0;
        }

        private static class frmCueEditor2
        {
            public static FrameControl fraPowerIntro = new FrameControl();
        }

        private class FrameControl
        {
            public int Height { get; set; }
            public int Width { get; set; }
            public bool AutoRedraw { get; set; }
            public int BackColor { get; set; }
            public int ForeColor { get; set; }
            public int DrawWidth { get; set; }

            public void Cls() { }
            public void Line(int x1, int y1, int x2, int y2) { }
        }
    }
}

