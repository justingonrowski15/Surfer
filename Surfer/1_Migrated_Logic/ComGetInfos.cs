
using System;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;
using Un4seen.Bass;

namespace Surfer.Core.LegacyLogic
{
    public static class modComGetInfos
    {
        public static string GetInfosWithAttention_Universal(int pflDevice, string playFile)
        {
            try
            {
                int infoHandle;
                int thisSampleRate;
                string sampleRateAttention = "";

                Bass.BASS_SetDevice(pflDevice);

                if (GlobalVariables.BASSVERSION == 0x203)
                {
                    infoHandle = Bass.BASS_StreamCreateFile(playFile, 0, 0, BASSFlag.BASS_STREAM_AUTOFREE);
                }
                else if (GlobalVariables.BASSVERSION == 0x204)
                {
                    infoHandle = Bass.BASS_StreamCreateFile(playFile, 0, 0, BASSFlag.BASS_STREAM_AUTOFREE);
                }
                else
                {
                    infoHandle = Bass.BASS_StreamCreateFile(playFile, 0, 0, BASSFlag.BASS_STREAM_AUTOFREE);
                }

                thisSampleRate = AudioInfoHelper.GetFrequency(infoHandle);
                if (thisSampleRate != GlobalVariables.defEncoderSampleRate)
                {
                    sampleRateAttention = "!!!";
                }

                string result = sampleRateAttention + " " + thisSampleRate + "Hz " + 
                               AudioInfoHelper.GetBits(infoHandle) + " bit " + 
                               AudioInfoHelper.GetMode(infoHandle) + " " + 
                               AudioInfoHelper.GetType(infoHandle) + " " + 
                               AudioInfoHelper.GetBitrate(infoHandle);

                Bass.BASS_StreamFree(infoHandle);

                return result;
            }
            catch (Exception ex)
            {
                ErrorLogger.ErrorLogWrite("ERR", "GetInfosWithAttention_Universal: " + ex.Message);
                return "";
            }
        }

        public static string GetInfosWithAttention_Short_Universal(int pflDevice, string playFile)
        {
            try
            {
                int infoHandle;
                int thisSampleRate;

                if (pflDevice > -1)
                {
                    Bass.BASS_SetDevice(pflDevice);
                }

                if (GlobalVariables.BASSVERSION == 0x203)
                {
                    infoHandle = Bass.BASS_StreamCreateFile(playFile, 0, 0, BASSFlag.BASS_STREAM_AUTOFREE);
                }
                else if (GlobalVariables.BASSVERSION == 0x204)
                {
                    infoHandle = Bass.BASS_StreamCreateFile(playFile, 0, 0, BASSFlag.BASS_STREAM_AUTOFREE);
                }
                else
                {
                    infoHandle = Bass.BASS_StreamCreateFile(playFile, 0, 0, BASSFlag.BASS_STREAM_AUTOFREE);
                }

                thisSampleRate = AudioInfoHelper.GetFrequency(infoHandle);

                string result = thisSampleRate + "Hz " + 
                               AudioInfoHelper.GetBits(infoHandle) + " bit " + 
                               AudioInfoHelper.GetMode(infoHandle) + " " + 
                               AudioInfoHelper.GetType(infoHandle) + " " + 
                               AudioInfoHelper.GetBitrate(infoHandle);

                Bass.BASS_StreamFree(infoHandle);

                return result;
            }
            catch (Exception ex)
            {
                ErrorLogger.ErrorLogWrite("ERR", "GetInfosWithAttention_Short_Universal: " + ex.Message);
                return "";
            }
        }
    }
}

