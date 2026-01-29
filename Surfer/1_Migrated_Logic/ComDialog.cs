
using System;
using System.IO;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public struct Channel
    {
        public string strFileName;       // Current Filename
        public int intStatus;            // Status of stream (0=Closed, 1=Opened, 2=Playing, 3=Paused)
        public bool bFloat;              // Whether stream is floating point decode
        public bool bDecode;             // Whether stream is a decode stream
        public long lngChan;             // Handle of the channel
        public long lngLength;           // Length of the channel
        public int intMedia;             // Type of stream (0=Closed, 1=Stream, 2=CD)
    }

    public struct ChannelInfo
    {
        public long lngType;             // Type of stream, MP3, OGG etc.
        public int intBitrate;           // Bitrate
        public long lngFrequency;        // Frequency
        public long lngChannels;         // Channels
    }

    public struct BASS_CHANNELINFO
    {
        public long freq;
        public long chans;
        public long ctype;
    }

    public static class ModDialog
    {
        public static ChannelInfo GetInfo(Channel Bass_Channel)
        {
            BASS_CHANNELINFO BASSInfo = new BASS_CHANNELINFO();
            ChannelInfo ChanInfo = new ChannelInfo();

            BASS_ChannelGetInfo(Bass_Channel.lngChan, ref BASSInfo);

            ChanInfo.lngChannels = BASSInfo.chans;
            ChanInfo.lngFrequency = BASSInfo.freq;
            ChanInfo.lngType = BASSInfo.ctype;

            ChanInfo.intBitrate = (int)((new FileInfo(Bass_Channel.strFileName).Length /
                                BASS_ChannelBytes2Seconds(Bass_Channel.lngChan, Bass_Channel.lngLength)) / 125);

            return ChanInfo;
        }

        public static void DivideText(string inputText,
                                string divTitle, string divVersion, string divExtID,
                                out string performer, out string title, out string version, out string extID)
        {
            performer = string.Empty;
            title = string.Empty;
            version = string.Empty;
            extID = string.Empty;

            try
            {
                int pos;

                string thisPerformer = string.Empty;
                string thisTitle = string.Empty;
                string thisVersion = string.Empty;
                string thisExtID = string.Empty;

                bool versionFound = false;

                divTitle = divTitle.Trim();
                divVersion = divVersion.Trim();
                divExtID = divExtID.Trim();

                // if none divider setted, fill only title
                if (divTitle.Length == 0 && divVersion.Length == 0 && divExtID.Length == 0)
                {
                    title = inputText;
                    return;
                }

                // Get the text before divTitle.
                pos = inputText.IndexOf(divTitle, StringComparison.Ordinal);
                if (pos == -1)
                {
                    // dividerTitle is missing. Set performer = "".
                    thisPerformer = "";
                }
                else
                {
                    // Set performer.
                    thisPerformer = inputText.Substring(0, pos).Trim();

                    // Remove up to target1 from the string.
                    inputText = inputText.Substring(pos + divTitle.Length);
                }

                // if filled only first divider
                if (divVersion == "" && divExtID == "")
                {
                    performer = thisPerformer;
                    title = inputText;
                    version = "";
                    extID = "";
                    return;
                }

                // Get the text before divVersion.
                pos = inputText.IndexOf(divVersion, StringComparison.Ordinal);
                if (pos == -1)
                {
                    if (divExtID.Length > 0)
                    {
                        // Get the text before divExtID.
                        pos = inputText.IndexOf(divExtID, StringComparison.Ordinal);
                        if (pos > -1)
                        {
                            thisTitle = inputText.Substring(0, pos).Trim();
                        }
                        else
                        {
                            // target2 is missing
                            thisTitle = inputText;
                        }
                    }
                    else
                    {
                        thisTitle = inputText;
                    }
                }
                else
                {
                    if (divVersion.Length > 0)
                    {
                        // Set title.
                        thisTitle = inputText.Substring(0, pos).Trim();
                        versionFound = true;
                    }
                    else
                    {
                        // Get the text before divExtID.
                        pos = inputText.IndexOf(divExtID, StringComparison.Ordinal);
                        if (pos > -1)
                        {
                            thisTitle = inputText.Substring(0, pos).Trim();
                        }
                        else
                        {
                            // target2 is missing
                            thisTitle = inputText;
                        }
                    }

                    // Remove up to target2 from the string.
                    inputText = inputText.Substring(pos + divVersion.Length);
                }

                // if filled divTitle and divVersion
                if (divExtID == "")
                {
                    performer = thisPerformer;
                    title = thisTitle;
                    if (pos > -1)
                    {
                        version = inputText;
                        version = inputText.Replace(")", "").Trim();
                    }
                    else
                    {
                        version = "";
                    }
                    extID = "";
                    return;
                }

                // Get the text before divExtID.
                pos = inputText.IndexOf(divExtID, StringComparison.Ordinal);
                if (pos == -1)
                {
                    // target3 is missing. Set version = "".
                    if (versionFound == true) thisVersion = inputText;
                }
                else
                {
                    // Set version.
                    if (versionFound == true) thisVersion = inputText.Substring(0, pos);

                    // Remove up to target3 from the string.
                    inputText = inputText.Substring(pos + divExtID.Length);
                }

                performer = thisPerformer;
                title = thisTitle;
                version = thisVersion.Replace(")", "").Trim();
                if (pos > -1) extID = inputText;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "SSource DivideText: " + ex.Message);
            }
        }

        private static void BASS_ChannelGetInfo(long channel, ref BASS_CHANNELINFO info)
        {
            // External BASS library call placeholder
        }

        private static double BASS_ChannelBytes2Seconds(long channel, long length)
        {
            // External BASS library call placeholder
            return 1.0;
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Error logging placeholder
        }
    }
}

