```csharp
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modFadeEditor_Common_PFLOptions
    {
        // Track options settings - teljes metódus kommentezve volt a VB6-ban is
        // public static void resetTrackOptionsColors()
        // {
        //     // UI-specifikus kód - nem konvertáljuk
        // }

        // TRACK
        public static void setPFLOptionsTrackVolume(int Index, int newVolume)
        {
            try
            {
                // Form betöltöttségi ellenőrzés - UI-specifikus, kihagyjuk
                if (newVolume > 4) return;
                if (newVolume < -9) return;

                modFadeEditor_BASSPlayer.pfl_intVolume[Index] = newVolume;
                modFadeEditor_BASSPlayer.pfl_Volume[Index] = modFadeEditor_BASSPlayer.SetVolume(modFadeEditor_BASSPlayer.pfl_intVolume[Index]);
                // UI frissítés: .btnTrackVolume(Index).Caption = pfl_intVolume(Index) & " dB"

                if (modFadeEditor_BASSPlayer.pfl_isCLX[Index] == 0)
                {
                    if (Un4seen.Bass.Bass.BASS_ChannelIsActive(modFadeEditor_BASSPlayer.PFL_Handle[Index]) != 0)
                    {
                        Un4seen.Bass.Bass.BASS_ChannelSetAttribute(modFadeEditor_BASSPlayer.PFL_Handle[Index], Un4seen.Bass.BASSAttribute.BASS_ATTRIB_VOL, modFadeEditor_BASSPlayer.pfl_Volume[Index]);
                    }
                }
                else
                {
                    if (Un4seen.Bass.Bass.BASS_ChannelIsActive(modFadeEditor_BASSPlayer.PFL_ClxBegHandle[Index]) != 0)
                    {
                        Un4seen.Bass.Bass.BASS_ChannelSetAttribute(modFadeEditor_BASSPlayer.PFL_ClxBegHandle[Index], Un4seen.Bass.BASSAttribute.BASS_ATTRIB_VOL, modFadeEditor_BASSPlayer.pfl_Volume[Index]);
                    }
                    if (Un4seen.Bass.Bass.BASS_ChannelIsActive(modFadeEditor_BASSPlayer.PFL_ClxEndHandle[Index]) != 0)
                    {
                        Un4seen.Bass.Bass.BASS_ChannelSetAttribute(modFadeEditor_BASSPlayer.PFL_ClxEndHandle[Index], Un4seen.Bass.BASSAttribute.BASS_ATTRIB_VOL, modFadeEditor_BASSPlayer.pfl_Volume[Index]);
                    }
                }

                // UI frissítés: .asxTracksChanged.Caption = time
            }
            catch (Exception ex)
            {
                modError.ErrorLogWrite("PLAYER-ERR", $"setPFLOptionsTrackVolume: {ex.Message}");
            }
        }

        // TRACK duck
        public static void setPFLOptionsDuckVolume(int newVolume)
        {
            try
            {
                if (newVolume > 0) return;
                if (newVolume < -9) return;

                modFadeEditor_BASSPlayer.defDuckIntVolume = newVolume;
                // UI frissítés: .btnDuckVolume.Caption = newVolume & " dB"
            }
            catch (Exception ex)
            {
                modError.ErrorLogWrite("PLAYER-ERR", $"setPFLOptionsDuckVolume: {ex.Message}");
            }
        }

        public static void setPFLOptionsDuckStartLength(long newLength)
        {
            try
            {
                if (newLength > 2000) return;
                if (newLength < 100) return;

                modFadeEditor_BASSPlayer.defDuckStart = newLength;
                // UI frissítés: .btnDuckStart.Caption = newLength / 1000 & " s"
            }
            catch (Exception ex)
            {
                modError.ErrorLogWrite("PLAYER-ERR", $"setPFLOptionsDuckStartVolume: {ex.Message}");
            }
        }

        public static void setPFLOptionsDuckEndLength(long newLength)
        {
            try
            {
                if (newLength > 2000) return;
                if (newLength < 100) return;

                modFadeEditor_BASSPlayer.defDuckEnd = newLength;
                // UI frissítés: .btnDuckEnd.Caption = newLength / 1000 & " s"
            }
            catch (Exception ex)
            {
                modError.ErrorLogWrite("PLAYER-ERR", $"setPFLOptionsDuckEndLength: {ex.Message}");
            }
        }

        public static void setPFLOptionsDuckNextVolume(int newVolume)
        {
            try
            {
                if (newVolume > 0) return;
                if (newVolume < -9) return;

                modFadeEditor_BASSPlayer.defDuckNextIntVolume = newVolume;
                // UI frissítés: .btnDuckNextVolume.Caption = newVolume & " dB"
            }
            catch (Exception ex)
            {
                modError.ErrorLogWrite("PLAYER-ERR", $"setPFLOptionsDuckNextVolume: {ex.Message}");
            }
        }

        // dropIn
        public static void setPFLOptionsDropInVolume(int Index, int newVolume)
        {
            try
            {
                if (newVolume > 4) return;
                if (newVolume < -9) return;

                modFadeEditor_ScrollComponents.dropInIntVolume[modFadeEditor_ScrollComponents.selScrollComponentIndex] = newVolume;
                // UI frissítés: .btnDropInVolume.Caption = newVolume & " dB"
                // UI frissítés: .asxTracksChanged.Caption = time
            }
            catch (Exception ex)
            {
                modError.ErrorLogWrite("PLAYER-ERR", $"setPFLOptionsDropInVolume: {ex.Message}");
            }
        }

        // dropIn duck
        public static void setPFLOptionsDropInDuckVolume(int newVolume)
        {
            try
            {
                if (newVolume > 0) return;
                if (newVolume < -9) return;

                modFadeEditor_BASSPlayer.defDropInDuckIntVolume = newVolume;
                // UI frissítés: .btnDropInDuckVolume.Caption = newVolume & " dB"
            }
            catch (Exception ex)
            {
                modError.ErrorLogWrite("PLAYER-ERR", $"setPFLOptionsDropInDuckVolume: {ex.Message}");
            }
        }

        public static void setPFLOptionsDropInDuckNextVolume(int newVolume)
        {
            try
            {
                if (newVolume > 0) return;
                if (newVolume < -9) return;

                modFadeEditor_BASSPlayer.defDropInDuckNextIntVolume = newVolume;
                // UI frissítés: .btnDropInDuckNextVolume.Caption = newVolume & " dB"
            }
            catch (Exception ex)
            {
                modError.ErrorLogWrite("PLAYER-ERR", $"setPFLOptionsDropInDuckNextVolume: {ex.Message}");
            }
        }

        public static void setPFLOptionsDropInDuckStartLength(long newLength)
        {
            try
            {
                if (newLength > 2000) return;
                if (newLength < 100) return;

                modFadeEditor_BASSPlayer.defDropInDuckStart = newLength;
                // UI frissítés: .btnDropInDuckStart.Caption = newLength / 1000 & " s"
            }
            catch (Exception ex)
            {
                modError.ErrorLogWrite("PLAYER-ERR", $"setPFLOptionsDropInDuckStartLength: {ex.Message}");
            }
        }

        public static void setPFLOptionsDropInDuckEndLength(long newLength)
        {
            try
            {
                if (newLength > 2000) return;
                if (newLength < 100) return;

                modFadeEditor_BASSPlayer.defDropInDuckEnd = newLength;
                // UI frissítés: .btnDropInDuckEnd.Caption = newLength / 1000 & " s"
            }
            catch (Exception ex)
            {
                modError.ErrorLogWrite("PLAYER-ERR", $"setPFLOptionsDropInDuckEndLength: {ex.Message}");
            }
        }

        // CLX
        public static void setPFLOptionsCLXBegEndVolume(int Index, int newVolume)
        {
            try
            {
                if (newVolume > 4) return;
                if (newVolume < -6) return;

                modFadeEditor_BASSPlayer.pfl_intVolume[Index] = newVolume;
                modFadeEditor_BASSPlayer.pfl_Volume[Index] = modFadeEditor_BASSPlayer.SetVolume(modFadeEditor_BASSPlayer.pfl_intVolume[Index]);
                // UI frissítés: .btnCLXBegEndVolume(Index).Caption = pfl_intVolume(Index) & " dB"
                
                if (Un4seen.Bass.Bass.BASS_ChannelIsActive(modFadeEditor_BASSPlayer.PFL_ClxBegHandle[Index]) != 0)
                {
                    Un4seen.Bass.Bass.BASS_ChannelSetAttribute(modFadeEditor_BASSPlayer.PFL_ClxBegHandle[Index], Un4seen.Bass.BASSAttribute.BASS_ATTRIB_VOL, modFadeEditor_BASSPlayer.pfl_Volume[Index]);
                }
                if (Un4seen.Bass.Bass.BASS_ChannelIsActive(modFadeEditor_BASSPlayer.PFL_ClxEndHandle[Index]) != 0)
                {
                    Un4seen.Bass.Bass.BASS_ChannelSetAttribute(modFadeEditor_BASSPlayer.PFL_ClxEndHandle[Index], Un4seen.Bass.BASSAttribute.BASS_ATTRIB_VOL, modFadeEditor_BASSPlayer.pfl_Volume[Index]);
                }

                // UI frissítés: .asxTracksChanged.Caption = time
            }
            catch (Exception ex)
            {
                modError.ErrorLogWrite("PLAYER-ERR", $"setPFLOptionsCLXBegEndVolume: {ex.Message}");
            }
        }

        public static void setPFLOptionsCLXItemVolume(int Index, int newVolume)
        {
            try
            {
                if (newVolume > 4) return;
                if (newVolume < -6) return;

                modFadeEditor_BASSPlayer.pfl_CLXIntVolume[Index] = newVolume;
                modFadeEditor_BASSPlayer.pfl_CLXVolume[Index] = modFadeEditor_BASSPlayer.SetVolume(modFadeEditor_BASSPlayer.pfl_CLXIntVolume[Index]);
                // UI frissítés: .btnCLXItemVolume(Index).Caption = pfl_CLXIntVolume(Index) & " dB"

                switch (Index)
                {
                    case 1:
                        if (int.TryParse(modFadeEditor_BASSPlayer.PFL_CLX[1]?.ToString(), out int clx1))
                        {
                            if (modFadeEditor_BASSPlayer.PFLclx1ItemHandle != null)
                            {
                                if (Un4seen.Bass.Bass.BASS_ChannelIsActive(modFadeEditor_BASSPlayer.PFLclx1ItemHandle[clx1]) != 0)
                                {
                                    Un4seen.Bass.Bass.BASS_ChannelSetAttribute(modFadeEditor_BASSPlayer.PFLclx1ItemHandle[clx1], Un4seen.Bass.BASSAttribute.BASS_ATTRIB_VOL, modFadeEditor_BASSPlayer.pfl_CLXVolume[1]);
                                }
                            }
                        }
                        break;
                    case 2:
                        if (int.TryParse(modFadeEditor_BASSPlayer.PFL_CLX[2]?.ToString(), out int clx2))
                        {
                            if (modFadeEditor_BASSPlayer.PFLclx2ItemHandle != null)
                            {
                                if (Un4seen.Bass.Bass.BASS_ChannelIsActive(modFadeEditor_BASSPlayer.PFLclx2ItemHandle[clx2]) != 0)
                                {
                                    Un4seen.Bass.Bass.BASS_ChannelSetAttribute(modFadeEditor_BASSPlayer.PFLclx2ItemHandle[clx2], Un4seen.Bass.BASSAttribute.BASS_ATTRIB_VOL, modFadeEditor_BASSPlayer.pfl_CLXVolume[2]);
                                }
                            }
                        }
                        break;
                    case 3:
                        if (int.TryParse(modFadeEditor_BASSPlayer.PFL_CLX[3]?.ToString(), out int clx3))
                        {
                            if (modFadeEditor_BASSPlayer.PFLclx3ItemHandle != null)
                            {
                                if (Un4seen.Bass.Bass.BASS_ChannelIsActive(modFadeEditor_BASSPlayer.PFLclx3ItemHandle[clx3]) != 0)
                                {
                                    Un4seen.Bass.Bass.BASS_ChannelSetAttribute(modFadeEditor_BASSPlayer.PFLclx3ItemHandle[clx3], Un4seen.Bass.BASSAttribute.BASS_ATTRIB_VOL, modFadeEditor_BASSPlayer.pfl_CLXVolume[3]);
                                }
                            }
                        }
                        break;
                }

                // UI frissítés: .asxTracksChanged.Caption = time
            }
            catch (Exception ex)
            {
                modError.ErrorLogWrite("PLAYER-ERR", $"setPFLOptionsCLXItemVolume: {ex.Message}");
            }
        }

        public static void setPFLOptionsCLXUnderlayVolume(int Index, int newVolume)
        {
            try
            {
                if (newVolume > 4) return;
                if (newVolume < -6) return;

                modFadeEditor_BASSPlayer.pfl_underlayIntVolume[Index] = newVolume;
                modFadeEditor_BASSPlayer.pfl_underlayVolume[Index] = modFadeEditor_BASSPlayer.SetVolume(modFadeEditor_BASSPlayer.pfl_underlayIntVolume[Index]);
                // UI frissítés: .btnCLXUnderlayVolume(Index).Caption = pfl_underlayIntVolume(Index) & " dB"
                
                if (Un4seen.Bass.Bass.BASS_ChannelIsActive(modFadeEditor_BASSPlayer.PFL_ClxUndHandle[Index]) != 0)
                {
                    Un4seen.Bass.Bass.BASS_ChannelSetAttribute(modFadeEditor_BASSPlayer.PFL_ClxUndHandle[Index], Un4seen.Bass.BASSAttribute.BASS_ATTRIB_VOL, modFadeEditor_BASSPlayer.pfl_underlayVolume[Index]);
                }

                // UI frissítés: .asxTracksChanged.Caption = time
            }
            catch (Exception ex)
            {
                modError.ErrorLogWrite("PLAYER-ERR", $"setPFLOptionsCLXUnderlayVol
