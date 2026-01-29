```csharp
using System;
using System.Linq;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modFadeEditor_Common_SetPFLDropIns
    {
        public static void erase_dropInArray_40()
        {
            try
            {
                Array.Clear(Globals.dropInOn, 0, Globals.dropInOn.Length);
                Array.Clear(Globals.dropInFlag, 0, Globals.dropInFlag.Length);
                Array.Clear(Globals.dropInTitle, 0, Globals.dropInTitle.Length);
                Array.Clear(Globals.dropInMSLenght, 0, Globals.dropInMSLenght.Length);
                Array.Clear(Globals.dropInMSPlayLenght, 0, Globals.dropInMSPlayLenght.Length);
                Array.Clear(Globals.dropInSoundPath, 0, Globals.dropInSoundPath.Length);
                Array.Clear(Globals.dropInOwnerTrack, 0, Globals.dropInOwnerTrack.Length);
                Array.Clear(Globals.dropInSoundPosition, 0, Globals.dropInSoundPosition.Length);
                Array.Clear(Globals.dropInTopPosition, 0, Globals.dropInTopPosition.Length);
                Array.Clear(Globals.dropInIntVolume, 0, Globals.dropInIntVolume.Length);
                Array.Clear(Globals.dropInLoopTrack, 0, Globals.dropInLoopTrack.Length);
                Array.Clear(Globals.dropInLoopDuration, 0, Globals.dropInLoopDuration.Length);
                Array.Clear(Globals.dropInIsLooped, 0, Globals.dropInIsLooped.Length);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"erase_dropInData_40: {ex.Message}");
            }
        }

        public static int setPFL_dropInArray_40(int track, int lastIndex)
        {
            try
            {
                string dropInData = Globals.pfl_dropInData[track].Replace("***DROPIN***", "");
                string[] dropInLineArray = dropInData.Split(new[] { "_|_" }, StringSplitOptions.None);

                int i = lastIndex;

                if (dropInLineArray == null || dropInLineArray.Length == 0)
                {
                    return i;
                }

                for (int D = 0; D < dropInLineArray.Length; D++)
                {
                    if (dropInLineArray[D].Trim().Length > 0)
                    {
                        string[] dropInArray = dropInLineArray[D].Split('~');
                        
                        if (dropInArray == null || dropInArray.Length == 0)
                        {
                            continue;
                        }

                        i++;
                        Globals.dropInOn[i] = 1;
                        Globals.dropInFlag[i] = dropInArray[0];
                        Globals.dropInTitle[i] = dropInArray[1];
                        Globals.dropInMSLenght[i] = long.Parse(dropInArray[2]);
                        Globals.dropInMSPlayLenght[i] = long.Parse(dropInArray[3]);
                        Globals.dropInSoundPath[i] = dropInArray[4];
                        Globals.dropInOwnerTrack[i] = track;
                        Globals.dropInSoundPosition[i] = long.Parse(dropInArray[6]);
                        Globals.dropInTopPosition[i] = int.Parse(dropInArray[7]);
                        Globals.dropInIntVolume[i] = int.Parse(dropInArray[8]);
                        Globals.dropInLoopTrack[i] = int.Parse(dropInArray[9]);
                        Globals.dropInLoopDuration[i] = long.Parse(dropInArray[10]);
                        Globals.dropInIsLooped[i] = int.Parse(dropInArray[11]);
                    }
                }

                return i;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"setPFL_dropInArray_40: {ex.Message}");
                return lastIndex;
            }
        }

        public static string getDropInListFromPlaylist(string dropInData)
        {
            try
            {
                dropInData = dropInData.Replace("***DROPIN***", "");
                string[] dropInLineArray = dropInData.Split(new[] { "_|_" }, StringSplitOptions.None);

                if (dropInLineArray == null || dropInLineArray.Length == 0)
                {
                    return string.Empty;
                }

                string dropInString = string.Empty;

                for (int D = 0; D < dropInLineArray.Length; D++)
                {
                    if (dropInLineArray[D].Trim().Length > 0)
                    {
                        string[] dropInArray = dropInLineArray[D].Split('~');
                        
                        if (dropInArray == null || dropInArray.Length == 0)
                        {
                            continue;
                        }

                        long soundPosition = checkLongNumeric(dropInArray[6]);
                        string title = dropInArray[1].Length > 20 ? dropInArray[1].Substring(0, 20) : dropInArray[1];
                        
                        dropInString += $"{GetShortTime(soundPosition / 1000)} ({dropInArray[0]}) {title}   ";
                    }
                }

                return dropInString;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"getDropInListFromPlaylist: {ex.Message}");
                return string.Empty;
            }
        }

        public static int getDropInTopPosition(int Index)
        {
            try
            {
                return Index switch
                {
                    1 => Globals.jingleTop1,
                    2 => Globals.defVisibleDropIn > 1 ? Globals.jingleTop2 : Globals.jingleTop1,
                    3 => Globals.defVisibleDropIn == 3 ? Globals.jingleTop3 : 
                         Globals.defVisibleDropIn == 2 ? Globals.jingleTop2 : Globals.jingleTop1,
                    _ => 0
                };
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"getDropInTopPosition: {ex.Message}");
                return 0;
            }
        }

        public static string createPFL_dropInCommand(int track)
        {
            try
            {
                string dropInCommand = string.Empty;

                for (int i = 1; i <= 40; i++)
                {
                    if (Globals.dropInOn[i] == 1 && Globals.dropInOwnerTrack[i] == track)
                    {
                        dropInCommand += $"{Globals.dropInFlag[i]}~";
                        dropInCommand += $"{Globals.dropInTitle[i]}~";
                        dropInCommand += $"{Globals.dropInMSLenght[i]}~";
                        dropInCommand += $"{Globals.dropInMSPlayLenght[i]}~";
                        dropInCommand += $"{Globals.dropInSoundPath[i]}~";
                        dropInCommand += $"{track}~";
                        dropInCommand += $"{Globals.dropInSoundPosition[i]}~";
                        dropInCommand += $"{Globals.dropInTopPosition[i]}~";
                        dropInCommand += $"{Globals.dropInIntVolume[i]}~";
                        dropInCommand += $"{Globals.dropInLoopTrack[i]}~";
                        dropInCommand += $"{Globals.dropInLoopDuration[i]}~";
                        dropInCommand += $"{Globals.dropInIsLooped[i]}_|_";
                    }
                }

                if (dropInCommand.Length > 0)
                {
                    return "***DROPIN***" + dropInCommand;
                }

                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"createPFL_dropInCommand: {ex.Message}");
                return string.Empty;
            }
        }

        public static string createPFL_dropInCommandInPlaylist(int track)
        {
            try
            {
                string dropInCommand = string.Empty;

                if (dropInCommand.Length > 0)
                {
                    return "***DROPIN***" + dropInCommand;
                }

                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"createPFL_dropInCommandInPlaylist: {ex.Message}");
                return string.Empty;
            }
        }

        public static void setPFL_dropInData_forAction(int track)
        {
            try
            {
                int j = 0;

                switch (track)
                {
                    case 1:
                        Globals.PFL_dropIn_Items[1] = 0;
                        Globals.PFL_dropIn_SelItem[1] = 0;
                        Globals.COND_PFL_DropIn1CanStart = new bool[0];
                        Globals.PFL_dropIn_FlagArray1 = new string[0];
                        Globals.PFL_dropIn_TitleArray1 = new string[0];
                        Globals.PFL_dropIn_MSLenghtArray1 = new long[0];
                        Globals.PFL_dropIn_MSPlayLenghtArray1 = new long[0];
                        Globals.PFL_dropIn_TotalPathArray1 = new string[0];
                        Globals.PFL_dropIn_PositionArray1 = new double[0];
                        Globals.PFL_dropIn_VolumeArray1 = new int[0];

                        for (int i = 1; i <= 40; i++)
                        {
                            if (Globals.dropInOn[i] == 1 && Globals.dropInOwnerTrack[i] == track)
                            {
                                Array.Resize(ref Globals.COND_PFL_DropIn1CanStart, j + 1);
                                Array.Resize(ref Globals.PFL_dropIn_FlagArray1, j + 1);
                                Array.Resize(ref Globals.PFL_dropIn_TitleArray1, j + 1);
                                Array.Resize(ref Globals.PFL_dropIn_MSLenghtArray1, j + 1);
                                Array.Resize(ref Globals.PFL_dropIn_MSPlayLenghtArray1, j + 1);
                                Array.Resize(ref Globals.PFL_dropIn_TotalPathArray1, j + 1);
                                Array.Resize(ref Globals.PFL_dropIn_PositionArray1, j + 1);
                                Array.Resize(ref Globals.PFL_dropIn_VolumeArray1, j + 1);

                                Globals.PFL_dropIn_FlagArray1[j] = Globals.dropInFlag[i];
                                Globals.PFL_dropIn_TitleArray1[j] = Globals.dropInTitle[i];
                                Globals.PFL_dropIn_MSLenghtArray1[j] = Globals.dropInMSLenght[i];
                                Globals.PFL_dropIn_MSPlayLenghtArray1[j] = Globals.dropInMSPlayLenght[i];
                                Globals.PFL_dropIn_TotalPathArray1[j] = getTotalPathBySoundPath(Globals.dropInFlag[i], Globals.dropInSoundPath[i]);
                                Globals.PFL_dropIn_PositionArray1[j] = Globals.dropInSoundPosition[i] / 1000.0;
                                Globals.PFL_dropIn_VolumeArray1[j] = SetVolume(Globals.dropInIntVolume[i]);

                                j++;
                            }
                        }
                        break;

                    case 2:
                        Globals.PFL_dropIn_Items[2] = 0;
                        Globals.PFL_dropIn_SelItem[2] = 0;
                        Globals.COND_PFL_DropIn2CanStart = new bool[0];
                        Globals.PFL_dropIn_FlagArray2 = new string[0];
                        Globals.PFL_dropIn_TitleArray2 = new string[0];
                        Globals.PFL_dropIn_MSLenghtArray2 = new long[0];
                        Globals.PFL_dropIn_MSPlayLenghtArray2 = new long[0];
                        Globals.PFL_dropIn_TotalPathArray2 = new string[0];
                        Globals.PFL_dropIn_PositionArray2 = new double[0];
                        Globals.PFL_dropIn_VolumeArray2 = new int[0];

                        for (int i = 1; i <= 40; i++)
                        {
                            if (Globals.dropInOn[i] == 1 && Globals.dropInOwnerTrack[i] == track)
                            {
                                Array.Resize(ref Globals.COND_PFL_DropIn2CanStart, j + 1);
                                Array.Resize(ref Globals.PFL_dropIn_FlagArray2, j + 1);
                                Array.Resize(ref Globals.PFL_dropIn_TitleArray2, j + 1);
                                Array.Resize(ref Globals.PFL_dropIn_MSLenghtArray2, j + 1);
                                Array.Resize(ref Globals.PFL_dropIn_MSPlayLenghtArray2, j + 1);
                                Array.Resize(ref Globals.PFL_dropIn_TotalPathArray2, j + 1);
                                Array.Resize(ref Globals.PFL_dropIn_PositionArray2, j + 1);
                                Array.Resize(ref Globals.PFL_dropIn_VolumeArray2, j + 1);

                                Globals.PFL_dropIn_FlagArray2[j] = Globals.dropInFlag[i];
                                Globals.PFL_dropIn_TitleArray2[j] = Globals.dropInTitle[i];
                                Globals.PFL_dropIn_MSLenghtArray2[j] = Globals.dropInMSLenght[i];
                                Globals.PFL_dropIn_MSPlayLenghtArray2[j] = Globals.dropInMSPlayLenght[i];
                                Globals.PFL_dropIn_TotalPathArray2[j] = getTotalPathBySoundPath(Globals.dropInFlag[i], Globals.dropInSoundPath[i]);
                                Globals.PFL_dropIn_PositionArray2[j] = Globals.dropInSoundPosition[i] / 1000.0;
                                Globals.PFL_dropIn_VolumeArray2[j] = SetVolume(Globals.dropInIntVolume[i]);

                                j++;
                            }
                        }
                        break;

                    case 3:
                        Globals.PFL_dropIn_Items[3] = 0;
                        Globals.PFL_dropIn_SelItem[3] = 0;
                        Globals.COND_PFL_DropIn3CanStart = new bool[0];
                        Globals.PFL_dropIn_FlagArray3 = new string[0];
                        Globals.PFL_dropIn_TitleArray3 = new string[0];
