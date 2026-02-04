
using System;
using System.Linq;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modFadeEditor_Common_SetSignalNewPFL
    {
        public static void setPFL_dropInData_inSingleTrack(int track)
        {
            try
            {
                string dropInData;
                string[] dropInLineArray;
                string[] dropInArray;
                byte D;
                byte I;
                byte J;

                // Erase arrays by reinitializing them
                modGlobalVariables.PFL_dropIn_FlagArray1 = new string[0];
                modGlobalVariables.PFL_dropIn_FlagArray2 = new string[0];
                modGlobalVariables.PFL_dropIn_FlagArray3 = new string[0];

                modGlobalVariables.PFL_dropIn_TitleArray1 = new string[0];
                modGlobalVariables.PFL_dropIn_TitleArray2 = new string[0];
                modGlobalVariables.PFL_dropIn_TitleArray3 = new string[0];

                modGlobalVariables.PFL_dropIn_MSLenghtArray1 = new string[0];
                modGlobalVariables.PFL_dropIn_MSLenghtArray2 = new string[0];
                modGlobalVariables.PFL_dropIn_MSLenghtArray3 = new string[0];

                modGlobalVariables.PFL_dropIn_MSPlayLenghtArray1 = new string[0];
                modGlobalVariables.PFL_dropIn_MSPlayLenghtArray2 = new string[0];
                modGlobalVariables.PFL_dropIn_MSPlayLenghtArray3 = new string[0];

                modGlobalVariables.PFL_dropIn_TotalPathArray1 = new string[0];
                modGlobalVariables.PFL_dropIn_TotalPathArray2 = new string[0];
                modGlobalVariables.PFL_dropIn_TotalPathArray3 = new string[0];

                modGlobalVariables.PFL_dropIn_PositionArray1 = new string[0];
                modGlobalVariables.PFL_dropIn_PositionArray2 = new string[0];
                modGlobalVariables.PFL_dropIn_PositionArray3 = new string[0];

                modGlobalVariables.PFL_dropIn_VolumeArray1 = new string[0];
                modGlobalVariables.PFL_dropIn_VolumeArray2 = new string[0];
                modGlobalVariables.PFL_dropIn_VolumeArray3 = new string[0];

                // first index in 40 is 1
                I = 1;

                // first index in one track is 0
                J = 0;

                dropInData = modGlobalVariables.pfl_dropInData[track].Replace("***DROPIN***", "");
                dropInLineArray = dropInData.Split(new string[] { "_|_" }, StringSplitOptions.None);

                if (dropInLineArray != null && dropInLineArray.Length > 0)
                {
                    for (D = 0; D <= (byte)(dropInLineArray.Length - 1); D++)
                    {
                        dropInArray = dropInLineArray[I].Split('~');
                        if (dropInArray != null && dropInArray.Length > 0)
                        {
                            modGlobalVariables.dropInOn[I] = 1;
                            modGlobalVariables.dropInFlag[I] = dropInArray[0];
                            modGlobalVariables.dropInTitle[I] = dropInArray[1];
                            modGlobalVariables.dropInMSLenght[I] = dropInArray[2];
                            modGlobalVariables.dropInMSPlayLenght[I] = dropInArray[3];
                            modGlobalVariables.dropInSoundPath[I] = dropInArray[4];
                            modGlobalVariables.dropInOwnerTrack[I] = dropInArray[track];
                            modGlobalVariables.dropInPosition[I] = dropInArray[5];
                            modGlobalVariables.dropInVolume[I] = dropInArray[6];

                            switch (track)
                            {
                                case 1:
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_FlagArray1, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_TitleArray1, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_MSLenghtArray1, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_MSPlayLenghtArray1, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_TotalPathArray1, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_PositionArray1, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_VolumeArray1, J + 1);

                                    modGlobalVariables.PFL_dropIn_FlagArray1[J] = dropInArray[0];
                                    modGlobalVariables.PFL_dropIn_TitleArray1[J] = dropInArray[1];
                                    modGlobalVariables.PFL_dropIn_MSLenghtArray1[J] = dropInArray[2];
                                    modGlobalVariables.PFL_dropIn_MSPlayLenghtArray1[J] = dropInArray[3];
                                    modGlobalVariables.PFL_dropIn_TotalPathArray1[J] = modFadeEditor_Common_Utilities.getTotalPathBySoundPath(dropInArray[0], dropInArray[4]);
                                    modGlobalVariables.PFL_dropIn_PositionArray1[J] = dropInArray[5];
                                    modGlobalVariables.PFL_dropIn_VolumeArray1[J] = dropInArray[6];
                                    break;
                                case 2:
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_FlagArray2, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_TitleArray2, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_MSLenghtArray2, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_MSPlayLenghtArray2, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_TotalPathArray2, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_PositionArray2, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_VolumeArray2, J + 1);

                                    modGlobalVariables.PFL_dropIn_FlagArray2[J] = dropInArray[0];
                                    modGlobalVariables.PFL_dropIn_TitleArray2[J] = dropInArray[1];
                                    modGlobalVariables.PFL_dropIn_MSLenghtArray2[J] = dropInArray[2];
                                    modGlobalVariables.PFL_dropIn_MSPlayLenghtArray2[J] = dropInArray[3];
                                    modGlobalVariables.PFL_dropIn_TotalPathArray2[J] = modFadeEditor_Common_Utilities.getTotalPathBySoundPath(dropInArray[0], dropInArray[4]);
                                    modGlobalVariables.PFL_dropIn_PositionArray2[J] = dropInArray[5];
                                    modGlobalVariables.PFL_dropIn_VolumeArray2[J] = dropInArray[6];
                                    break;
                                case 3:
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_FlagArray3, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_TitleArray3, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_MSLenghtArray3, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_MSPlayLenghtArray3, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_TotalPathArray3, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_PositionArray3, J + 1);
                                    Array.Resize(ref modGlobalVariables.PFL_dropIn_VolumeArray3, J + 1);

                                    modGlobalVariables.PFL_dropIn_FlagArray3[J] = dropInArray[0];
                                    modGlobalVariables.PFL_dropIn_TitleArray3[J] = dropInArray[1];
                                    modGlobalVariables.PFL_dropIn_MSLenghtArray3[J] = dropInArray[2];
                                    modGlobalVariables.PFL_dropIn_MSPlayLenghtArray3[J] = dropInArray[3];
                                    modGlobalVariables.PFL_dropIn_TotalPathArray3[J] = modFadeEditor_Common_Utilities.getTotalPathBySoundPath(dropInArray[0], dropInArray[4]);
                                    modGlobalVariables.PFL_dropIn_PositionArray3[J] = dropInArray[5];
                                    modGlobalVariables.PFL_dropIn_VolumeArray3[J] = dropInArray[6];
                                    break;
                            }

                            I++;
                            J++;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("PLAYER-ERR", $"setPFL_dropInData: {ex.Message}");
            }
        }

        public static void erase_dropInArray_40()
        {
            try
            {
                modGlobalVariables.dropInOn = new int[0];
                modGlobalVariables.dropInFlag = new string[0];
                modGlobalVariables.dropInTitle = new string[0];
                modGlobalVariables.dropInMSLenght = new string[0];
                modGlobalVariables.dropInMSPlayLenght = new string[0];
                modGlobalVariables.dropInSoundPath = new string[0];
                modGlobalVariables.dropInOwnerTrack = new string[0];
                modGlobalVariables.dropInPosition = new string[0];
                modGlobalVariables.dropInVolume = new string[0];
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("PLAYER-ERR", $"erase_dropInData_40: {ex.Message}");
            }
        }
    }
}

