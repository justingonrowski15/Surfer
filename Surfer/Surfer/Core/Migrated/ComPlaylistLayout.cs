
using System;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComPlaylistLayout
    {
        public static float coeffHeight;
        
        public static int playlistHeightMin;
        public static int playlistHeightMax;
        
        public static int browserContainerWidthMin;
        public static int browserContainerHeightMin;
        
        public static int flexGridMaxHeight;
        
        public static int switchOutTop;
        public static int switchOutWidth;
        public static int switchOutHeight;
        public static int switchOutLeft;
        
        public static bool multiChannelMode;
        public static int multiChannelWidth;
        
        private const int SM_CYCAPTION = 4;
        private const int SM_CYBORDER = 6;
        private const int SM_CXFRAME = 32;
        private const int SM_CYFRAME = 33;
        
        public static float defNonClientHeight;
        public static float defNonClinetWidth;
        
        [DllImport("user32.dll")]
        private static extern int GetSystemMetrics(int nIndex);
        
        public static float NonClientHeight()
        {
            try
            {
                float frameH = GetSystemMetrics(SM_CYFRAME);
                float captionH = GetSystemMetrics(SM_CYCAPTION);
                float borderH = GetSystemMetrics(SM_CYBORDER);
                return frameH + captionH + (borderH * 2);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"NonClientHeight: {ex.Message}");
                return 0;
            }
        }
        
        public static float NonClientWidth()
        {
            try
            {
                float borderH = GetSystemMetrics(SM_CYBORDER);
                return borderH * 2;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"NonClientWidth: {ex.Message}");
                return 0;
            }
        }
        
        public static int setPlaylistCorrectTop(string callerIS, int fontValue)
        {
            try
            {
                switch (fontValue)
                {
                    case 8:
                    case 9:
                    case 10:
                        return 22;
                    case 11:
                        return 20;
                    case 12:
                        return 21;
                    case 13:
                        return 22;
                    case 14:
                    case 15:
                    case 16:
                        return 18;
                    case 17:
                        return 16;
                    case 18:
                        return 15;
                    case 19:
                    case 20:
                        return 14;
                    default:
                        return 22;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setPlaylistCorrectTop: {ex.Message}");
                return 22;
            }
        }
        
        public static void setPlaylistCorrectTopTwoLines(string callerIS, int fontValue)
        {
            try
            {
                switch (fontValue)
                {
                    case 8:
                        defPlaylistCorrectTopPerformer_Songs = 12;
                        defPlaylistCorrectTop_Songs = 30;
                        defPlaylistCorrectTop_Version = 28;
                        break;
                    case 9:
                        defPlaylistCorrectTopPerformer_Songs = 12;
                        defPlaylistCorrectTop_Songs = 30;
                        defPlaylistCorrectTop_Version = 28;
                        break;
                    case 10:
                        defPlaylistCorrectTopPerformer_Songs = 11;
                        defPlaylistCorrectTop_Songs = 30;
                        defPlaylistCorrectTop_Version = 29;
                        break;
                    case 11:
                        defPlaylistCorrectTopPerformer_Songs = 9;
                        defPlaylistCorrectTop_Songs = 31;
                        defPlaylistCorrectTop_Version = 31;
                        break;
                    case 12:
                        defPlaylistCorrectTopPerformer_Songs = 8;
                        defPlaylistCorrectTop_Songs = 31;
                        defPlaylistCorrectTop_Version = 31;
                        break;
                    case 13:
                        defPlaylistCorrectTopPerformer_Songs = 8;
                        defPlaylistCorrectTop_Songs = 30;
                        defPlaylistCorrectTop_Version = 30;
                        break;
                    case 14:
                        defPlaylistCorrectTopPerformer_Songs = 7;
                        defPlaylistCorrectTop_Songs = 30;
                        defPlaylistCorrectTop_Version = 33;
                        break;
                    case 15:
                        defPlaylistCorrectTopPerformer_Songs = 5;
                        defPlaylistCorrectTop_Songs = 30;
                        defPlaylistCorrectTop_Version = 33;
                        break;
                    case 16:
                        defPlaylistCorrectTopPerformer_Songs = 4;
                        defPlaylistCorrectTop_Songs = 30;
                        defPlaylistCorrectTop_Version = 34;
                        break;
                    case 17:
                        defPlaylistCorrectTopPerformer_Songs = 2;
                        defPlaylistCorrectTop_Songs = 29;
                        defPlaylistCorrectTop_Version = 34;
                        break;
                    case 18:
                        defPlaylistCorrectTopPerformer_Songs = 1;
                        defPlaylistCorrectTop_Songs = 29;
                        defPlaylistCorrectTop_Version = 34;
                        break;
                    case 19:
                        defPlaylistCorrectTopPerformer_Songs = 0;
                        defPlaylistCorrectTop_Songs = 28;
                        defPlaylistCorrectTop_Version = 35;
                        break;
                    case 20:
                        defPlaylistCorrectTopPerformer_Songs = -1;
                        defPlaylistCorrectTop_Songs = 26;
                        defPlaylistCorrectTop_Version = 34;
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setPlaylistCorrectTopTwoLines: {ex.Message}");
            }
        }
        
        public static void clearComponentsAtStart()
        {
            try
            {
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"clearComponentsAtStart: {ex.Message}");
            }
        }
        
        public static void setPlaylistLayoutMainFrames(int selScreenWidth, int selScreenHeight)
        {
            try
            {
                double coeffLeft = 71.953125;
                double coeffRight = 27.578125;
                double coeffTopHeight = 16.50390625;
                double coeffPlaylistHeight;
                
                int leftWidth = (int)((selScreenWidth * coeffLeft) / 100);
                int rightWidth = (int)((selScreenWidth * coeffRight) / 100);
                
                int topHeight = 162;
                
                if (selScreenHeight >= 1024)
                {
                    coeffPlaylistHeight = 45.8984375;
                }
                else
                {
                    coeffPlaylistHeight = 41.11328125;
                }
                
                int playlistHeightTEMP = (int)((selScreenHeight * coeffPlaylistHeight) / 100);
                
                int startPositionTop = 1;
                float elementRowSize = 40 * coeffHeight;
                int positionTop = (int)(elementRowSize + 2);
                
                int playlistHeight = 0;
                for (int i = 0; i <= PLAYLIST_ITEMS_MAX; i++)
                {
                    playlistHeight += positionTop;
                }
                
                playlistHeightMax = playlistHeight;
                playlistHeightMin = playlistHeightMax;
                
                setTimelineLayout();
                showOrHideSomeMultiElements(true);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setPlaylistLayoutMainFrames: {ex.Message}");
            }
        }
        
        public static void setComponentsLayoutAtStart()
        {
            try
            {
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setComponentsLayoutAtStart: {ex.Message}");
            }
        }
        
        public static void setRightComponentsLayoutPositions_AtStart()
        {
            try
            {
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setRightComponentsLayoutPositions_AtStart: {ex.Message}");
            }
        }
        
        public static void setLayoutOnResize_Normal()
        {
            try
            {
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setLayoutOnResize_Normal: {ex.Message}");
            }
        }
        
        private static void setTopContainerElementsWidth(int playerWidth)
        {
            try
            {
                double coeffLeft = 71.953125;
                double coeffRight = 27.578125;
                
                float leftWidth = (playerWidth * (float)coeffLeft) / 100;
                float rightWidth = (playerWidth * (float)coeffRight) / 100;
                
                if (rightWidth < 246) rightWidth = 246;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setTopContainerElementsWidth: {ex.Message}");
            }
        }
        
        public static void setTopControlElements(int playerWidth)
        {
            try
            {
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setTopControlElements: {ex.Message}");
            }
        }
        
        public static void setOnAirContainerElements_Normal()
        {
            try
            {
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setOnAirContainerElements_Normal: {ex.Message}");
            }
        }
        
        private static int setLabelHeightBySize(float labelSize)
        {
            try
            {
                return 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setLabelHeightBySize: {ex.Message}");
                return 0;
            }
        }
        
        public static void setOnAirContainerElements_Both()
        {
            try
            {
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setOnAirContainerElements_Both: {ex.Message}");
            }
        }
        
        public static void setTimelineLayout()
        {
            try
            {
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setTimelineLayout: {ex.Message}");
            }
        }
        
        public static void setPlaylistTimeColor(string setMode)
        {
            try
            {
                int foreColor = setMode == "real" ? 0xFFFF00 : 0xFFFFFF;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setPlaylistTimeColor: {ex.Message}");
            }
        }
        
        private static int setPlayStartTimeNowFontSize(int selHeight)
        {
            try
            {
                if (selHeight <= 10) return 7;
                if (selHeight <= 12) return 8;
                if (selHeight <= 14) return 9;
                if (selHeight <= 20) return 10;
                if (selHeight <= 24) return 11;
                if (selHeight <= 30) return 12;
                return 12;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setPlayStartTimeNowFontSize: {ex.Message}");
                return 12;
            }
        }
        
        public static void highlightThisPlayButton(int index)
        {
            try
            {
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"highlightThisPlayButton: {ex.Message}");
            }
        }
        
        public static void setThisPlayButtonActual(string actionIs, int device, string calledFrom)
        {
            try
            {
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setThisPlayButtonActual: {ex.Message}");
            }
        }
        
        public static void setOptionsComponentsLayoutPositions()
        {
            try
            {
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setOptionsComponentsLayoutPositions: {ex.Message}");
            }
        }
        
        public static void setMixerComponentsLayout_AtStart()
        {
            try
            {
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setMixerComponentsLayout_AtStart: {ex.Message}");
            }
        }
        
        public static void setMixerComponentsLayout()
        {
            try
            {
                double coeffButtonLeftDistance = 11.7091595845137;
                double coeffMainComponentWidth = 89.7072710103872;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setMixerComponentsLayout: {ex.Message}");
            }
        }
        
        public static void setBottomComponentsLayoutPositions()
        {
            try
            {
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setBottomComponentsLayoutPositions: {ex.Message}");
            }
        }
        
        private static void ErrorLogWrite(string level, string message)
        {
        }
        
        private static void showOrHideSomeMultiElements(bool visible)
        {
        }
        
        private static void restoreVisibleElements()
        {
        }
        
        private static void resizePlaylist()
        {
        }
        
        private static void resizeReserveSongs()
        {
        }
        
        private static void resizeSwitchOut()
        {
        }
        
        private static void setPlaylistLayoutPositions(bool param)
        {
        }
        
        private static void processSendSerialOutputByDevice(string action, int device, string caller)
        {
        }
        
        private static int PLAYLIST_ITEMS_MAX = 100;
        private static int defPlaylistCorrectTopPerformer_Songs;
        private static int defPlaylistCorrectTop_Songs;
        private static int defPlaylistCorrectTop_Version;
        private static bool playerIsLoaded;
        private static bool playerIsLocked;
        private static bool playerIsInManualJumpEmptyCLXMode;
        private static bool playerIsInIdleMode;
        private static bool blnAllowFadeEditorStop;
        private static int[] playDevice = new int[4];
    }
}

