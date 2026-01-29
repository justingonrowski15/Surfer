using System;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_Layout
    {
        public static float defCaptionHeight;
        public static bool blnVisibleIfNotSong;

        public static void setMetaDataMenuButton(int Index)
        {
            try
            {
                for (int i = 0; i <= 8; i++)
                {
                    if (i != Index)
                    {
                        frm42MetaData.btnMenu[i].backColor = 0x808080;
                        frm42MetaData.btnMenu[i].TextColor = 0xFFFFFF;
                        frm42MetaData.pctForm[i].Visible = false;
                    }
                    else
                    {
                        frm42MetaData.btnMenu[i].backColor = 0x80FF;
                        frm42MetaData.btnMenu[i].TextColor = 0xFFFFFF;
                        frm42MetaData.pctForm[i].Visible = true;
                    }
                }

                switch (Index)
                {
                    case 10:
                        frm42MetaData.btnMenu[10].backColor = 0x80FF;
                        frm42MetaData.btnMenu[10].TextColor = 0xFFFFFF;
                        frm42MetaData.pctForm[8].Visible = true;

                        frm42MetaData.btnMenu[11].backColor = 0x808080;
                        frm42MetaData.btnMenu[11].TextColor = 0xFFFFFF;
                        frm42MetaData.pctForm[11].Visible = false;
                        break;

                    case 11:
                        frm42MetaData.btnMenu[10].backColor = 0x808080;
                        frm42MetaData.btnMenu[10].TextColor = 0xFFFFFF;
                        frm42MetaData.pctForm[8].Visible = false;

                        frm42MetaData.btnMenu[11].backColor = 0x80FF;
                        frm42MetaData.btnMenu[11].TextColor = 0xFFFFFF;
                        frm42MetaData.pctForm[11].Visible = true;
                        break;

                    default:
                        if (Index != 8)
                        {
                            frm42MetaData.pctForm[8].Visible = false;
                        }

                        frm42MetaData.btnMenu[10].backColor = 0x808080;
                        frm42MetaData.btnMenu[10].TextColor = 0xFFFFFF;

                        frm42MetaData.btnMenu[11].backColor = 0x808080;
                        frm42MetaData.btnMenu[11].TextColor = 0xFFFFFF;

                        frm42MetaData.pctForm[11].Visible = false;
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setMetaDataMenuButton: {ex.Message}");
            }
        }

        public static void setMetaDataLayout_AtStart()
        {
            try
            {
                for (int i = 0; i <= 11; i++)
                {
                    if (i != 10)
                    {
                        frm42MetaData.pctForm[i].Left = frm42MetaData.pctMenu.Left + frm42MetaData.pctMenu.Width;
                        frm42MetaData.pctForm[i].top = frm42MetaData.pctTop.Height;
                    }
                }

                frm42MetaData.fraCategorySettings[1].backColor = 0xFFFFFF;
                frm42MetaData.fraCategorySettings[2].backColor = 0xFFFFFF;

                frm42MetaData.fraCategorySettings[0].Left = 240;
                frm42MetaData.fraCategorySettings[1].Left = 240;
                frm42MetaData.fraCategorySettings[2].Left = 240;

                frm42MetaData.fraCategorySettings[0].top = 360;
                frm42MetaData.fraCategorySettings[1].top = 360;
                frm42MetaData.fraCategorySettings[2].top = 360;

                frm42MetaData.fraCuePoints = 240;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setMetaDataLayout_AtStart: {ex.Message}");
            }
        }

        public static void setMetaDataCaptions_AtStart()
        {
            try
            {
                frm42MetaData.btnFlagButton[0].ToolTipText = sysCaptions_common_expression(30);
                frm42MetaData.btnFlagButton[1].ToolTipText = sysCaptions_common_expression(31);
                frm42MetaData.btnFlagButton[2].ToolTipText = sysCaptions_common_expression(33);
                frm42MetaData.btnFlagButton[3].ToolTipText = sysCaptions_common_expression(34);
                frm42MetaData.btnFlagButton[4].ToolTipText = sysCaptions_common_expression(50);

                frm42MetaData.lblMetaDataHeader_Label[0].Caption = sysCaptions_common_metadata(20);
                frm42MetaData.lblMetaDataHeader_Label[1].Caption = sysCaptions_common_metadata(21);
                frm42MetaData.lblMetaDataHeader_Label[2].Caption = sysCaptions_common_metadata(22);
                frm42MetaData.lblMetaDataHeader_Label[3].Caption = sysCaptions_common_metadata(23);
                frm42MetaData.lblMetaDataHeader_Label[4].Caption = sysCaptions_common_metadata(24);
                frm42MetaData.lblMetaDataHeader_Label[5].Caption = sysCaptions_common_metadata(25);

                frm42MetaData.btnMenu[0].Caption = sysCaptions_common_metadata(31);
                frm42MetaData.btnMenu[7].Caption = sysCaptions_common_metadata(32);
                frm42MetaData.btnMenu[1].Caption = sysCaptions_common_metadata(33);
                frm42MetaData.btnMenu[2].Caption = sysCaptions_common_metadata(34);
                frm42MetaData.btnMenu[3].Caption = sysCaptions_common_metadata(35);
                frm42MetaData.btnMenu[4].Caption = sysCaptions_common_metadata(36);
                frm42MetaData.btnMenu[5].Caption = sysCaptions_common_metadata(37);
                frm42MetaData.btnMenu[6].Caption = sysCaptions_common_metadata(38);
                frm42MetaData.btnMenu[8].Caption = sysCaptions_common_metadata(39);
                frm42MetaData.btnMenu[9].Caption = sysCaptions_common_metadata(40);
                frm42MetaData.btnMenu[10].Caption = sysCaptions_common_metadata(41);

                frm42MetaData.btnMenu[0].ToolTipText = frm42MetaData.btnMenu[0].Caption;
                frm42MetaData.btnMenu[7].ToolTipText = frm42MetaData.btnMenu[7].Caption;
                frm42MetaData.btnMenu[1].ToolTipText = frm42MetaData.btnMenu[1].Caption;
                frm42MetaData.btnMenu[2].ToolTipText = sysCaptions_common_metadata(45);
                frm42MetaData.btnMenu[3].ToolTipText = frm42MetaData.btnMenu[3].Caption;
                frm42MetaData.btnMenu[4].ToolTipText = frm42MetaData.btnMenu[4].Caption;
                frm42MetaData.btnMenu[5].ToolTipText = frm42MetaData.btnMenu[5].Caption;
                frm42MetaData.btnMenu[6].ToolTipText = frm42MetaData.btnMenu[6].Caption;
                frm42MetaData.btnMenu[8].ToolTipText = frm42MetaData.btnMenu[8].Caption;
                frm42MetaData.btnMenu[9].ToolTipText = frm42MetaData.btnMenu[9].Caption;
                frm42MetaData.btnMenu[10].ToolTipText = frm42MetaData.btnMenu[10].Caption;

                frm42MetaData.btnVoiceChange.Caption = sysCaptions_common_metadata(55);
                frm42MetaData.btnVoiceCancel.Caption = sysCaptions_common_metadata(56);
                frm42MetaData.btnVoiceEdit.Caption = sysCaptions_common_metadata(57);
                frm42MetaData.btnVoiceSave.Caption = sysCaptions_common_metadata(58);
                frm42MetaData.btnVoiceDelete.Caption = sysCaptions_common_metadata(59);

                frm42MetaData.lblMetaData_00_Left[0].Caption = sysCaptions_common_metadata(61);
                frm42MetaData.lblMetaData_00_Left[5].Caption = sysCaptions_common_metadata(62);
                frm42MetaData.lblMetaData_00_Left[2].Caption = sysCaptions_common_metadata(63);
                frm42MetaData.lblMetaData_00_Left[6].Caption = sysCaptions_common_metadata(64);
                frm42MetaData.lblMetaData_00_Left[21].Caption = sysCaptions_common_metadata(65);
                frm42MetaData.lblMetaData_00_Left[3].Caption = sysCaptions_common_metadata(66);
                frm42MetaData.lblMetaData_00_Left[13].Caption = sysCaptions_common_metadata(67);
                frm42MetaData.lblMetaData_00_Left[1].Caption = sysCaptions_common_metadata(68);
                frm42MetaData.lblMetaData_00_Left[22].Caption = sysCaptions_common_metadata(69);
                frm42MetaData.lblMetaData_00_Left[24].Caption = sysCaptions_common_metadata(75);
                frm42MetaData.lblMetaData_00_Left[25].Caption = sysCaptions_common_metadata(76);
                frm42MetaData.lblMetaData_00_Left[26].Caption = sysCaptions_common_metadata(77);
                frm42MetaData.lblMetaData_00_Left[27].Caption = sysCaptions_common_metadata(78);
                frm42MetaData.lblMetaData_00_Left[28].Caption = sysCaptions_common_metadata(79);
                frm42MetaData.lblMetaData_00_Left[29].Caption = sysCaptions_common_metadata(80);
                frm42MetaData.lblMetaData_00_Left[30].Caption = sysCaptions_common_metadata(81);
                frm42MetaData.lblMetaData_00_Left[31].Caption = sysCaptions_common_metadata(82);
                frm42MetaData.lblMetaData_00_Left[32].Caption = sysCaptions_common_metadata(83);
                frm42MetaData.lblMetaData_03_Left[16].Caption = sysCaptions_common_metadata(84);
                frm42MetaData.lblMetaData_00_Left[9].Caption = sysCaptions_common_metadata(85);
                frm42MetaData.lblMetaData_00_Left[12].Caption = sysCaptions_common_metadata(86);
                frm42MetaData.lblMetaData_00_Left[10].Caption = sysCaptions_common_metadata(87);
                frm42MetaData.lblMetaData_00_Left[11].Caption = sysCaptions_common_metadata(88);

                frm42MetaData.optClassification[0].Caption = sysCaptions_common_metadata(90);
                frm42MetaData.optClassification[1].Caption = sysCaptions_common_metadata(91);
                frm42MetaData.optClassification[2].Caption = sysCaptions_common_metadata(92);

                frm42MetaData.optOrigin[0].Caption = sysCaptions_common_metadata(94);
                frm42MetaData.optOrigin[1].Caption = sysCaptions_common_metadata(93);

                frm42MetaData.optMttv[0].Caption = sysCaptions_common_expression(11);
                frm42MetaData.optMttv[1].Caption = sysCaptions_common_expression(10);

                frm42MetaData.optOwnProduction[0].Caption = sysCaptions_common_expression(11);
                frm42MetaData.optOwnProduction[1].Caption = sysCaptions_common_expression(10);

                frm42MetaData.lblMetaData_00_Right[0].Caption = sysCaptions_common_metadata(95);
                frm42MetaData.lblMetaData_00_Right[1].Caption = sysCaptions_common_metadata(96);
                frm42MetaData.lblMetaData_00_Right[2].Caption = sysCaptions_common_metadata(97);
                frm42MetaData.lblMetaData_00_Right[4].Caption = sysCaptions_common_metadata(98);
                frm42MetaData.lblMetaData_00_Right[5].Caption = sysCaptions_common_metadata(99);
                frm42MetaData.lblMetaData_00_Right[3].Caption = sysCaptions_common_metadata(100);
                frm42MetaData.lblMetaData_00_Right[7].Caption = sysCaptions_common_metadata(101);
                frm42MetaData.lblMetaData_00_Right[8].Caption = sysCaptions_common_metadata(102);
                frm42MetaData.lblMetaData_00_Right[9].Caption = sysCaptions_common_metadata(103);
                frm42MetaData.lblMetaData_00_Right[10].Caption = sysCaptions_common_metadata(104);
                frm42MetaData.lblMetaData_00_Right[11].Caption = sysCaptions_common_metadata(105);
                frm42MetaData.lblMetaData_00_Right[12].Caption = sysCaptions_common_metadata(106);
                frm42MetaData.lblMetaData_00_Right[14].Caption = sysCaptions_common_metadata(107);
                frm42MetaData.lblMetaData_00_Right[6].Caption = sysCaptions_common_metadata(108);
                frm42MetaData.lblMetaData_00_Right[13].Caption = sysCaptions_common_metadata(109);
                frm42MetaData.lblMetaData_00_Middle[0].Caption = sysCaptions_common_metadata(110);
                frm42MetaData.lblMetaData_00_Right[15].Caption = sysCaptions_common_metadata(111);
                frm42MetaData.lblMetaData_00_Right[16].Caption = sysCaptions_common_metadata(112);
                frm42MetaData.lblMetaData_00_Right[17].Caption = sysCaptions_common_metadata(113);

                frm42MetaData.btnInSoundLabel[4].Caption = sysCaptions_common_metadata(114);
                frm42MetaData.btnInSoundLabel[5].Caption = sysCaptions
