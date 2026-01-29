
using System;

namespace Surfer.Core.LegacyLogic
{
    public static class modComMMS
    {
        public static int getWaveformResolutionByLength(long selDurationInMs)
        {
            try
            {
                if (selDurationInMs <= 1000)
                {
                    // less than 1 second
                    return Constants.WAVEFORM_RES_MAXIMUM;
                }
                else if (selDurationInMs > 1000 && selDurationInMs <= 10000)
                {
                    // between 1 and 10 seconds
                    return Constants.WAVEFORM_RES_VERY_HIGH;
                }
                else if (selDurationInMs > 10000 && selDurationInMs <= 300000)
                {
                    // between 10 seconds and 5 minutes
                    return Constants.WAVEFORM_RES_HIGH;
                }
                else if (selDurationInMs > 300000 && selDurationInMs <= 900000)
                {
                    // between 5 minutes and 30 minutes
                    return Constants.WAVEFORM_RES_MIDDLE;
                }
                else
                {
                    // above 30 minutes
                    return Constants.WAVEFORM_RES_LOW;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"getWaveformResolutionByLength: {ex.GetHashCode()}  {ex.Message}");
                return 0;
            }
        }

        public static string GetInfos_Short_MMS()
        {
            try
            {
                string infoString = string.Empty;

                infoString = Globals.defEncoderSampleRate + "Hz ";
                infoString = infoString + "16 bit ";

                if (Globals.defEncoderMode == 0)
                {
                    infoString = infoString + "Stereo ";
                }
                else
                {
                    infoString = infoString + "Mono ";
                }

                if (Globals.defRecordEncodeMode == 1)
                {
                    infoString = infoString + "Windows PCM ";
                }
                else
                {
                    infoString = infoString + "MPEG layer 3, ";
                    infoString = infoString + Globals.defEncoderBitrate + " Kbps";
                }

                return infoString;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"GetInfos_Short_MMS: {ex.GetHashCode()}  {ex.Message}");
                return string.Empty;
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            ErrorLogger.Write(level, message);
        }
    }
}

