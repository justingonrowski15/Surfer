
using System;
using System.Drawing;
using System.Windows.Forms;

namespace Surfer.Core.LegacyLogic
{
    public static class modComSkin
    {
        public static bool ResizeCanChangeSkin;
        public static int prevSize;
        public static bool skinIsSet;
        public static cNeoCaption m_cN;
        public static cSkinConfiguration m_cSkin;

        public static cNeoCaption m_cN_editor1;
        public static cNeoCaption m_cN_editor2;
        public static cNeoCaption m_cN_editor3;

        public static cSkinConfiguration m_cSkin_editor1;
        public static cSkinConfiguration m_cSkin_editor2;
        public static cSkinConfiguration m_cSkin_editor3;

        public static void setSkin(Form selForm)
        {
            try
            {
                if (skinIsSet == true)
                {
                    m_cN?.Detach();
                    m_cN = null;
                }

                m_cN = new cNeoCaption();
                SelectSkin();
                m_cN.Attach2(selForm, m_cSkin);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setSkin: " + ex.Message);
            }
        }

        public static void setSkinEditor(int selected, Form selForm)
        {
            try
            {
                if (selected == 1)
                {
                    m_cN_editor1?.Detach();
                    m_cN_editor1 = null;

                    m_cN_editor1 = new cNeoCaption();
                    m_cSkin_editor1 = new cSkinConfiguration();
                    SelectSkinEditor1(m_cSkin_editor1);
                    m_cN_editor1.Attach2(selForm, m_cSkin_editor1);
                }
                else if (selected == 2)
                {
                    m_cN_editor2?.Detach();
                    m_cN_editor2 = null;

                    m_cN_editor2 = new cNeoCaption();
                    m_cSkin_editor2 = new cSkinConfiguration();
                    SelectSkinEditor2(m_cSkin_editor2);
                    m_cN_editor2.Attach2(selForm, m_cSkin_editor2);
                }
                else
                {
                    m_cN_editor3?.Detach();
                    m_cN_editor3 = null;

                    m_cN_editor3 = new cNeoCaption();
                    m_cSkin_editor3 = new cSkinConfiguration();
                    SelectSkinEditor2(m_cSkin_editor3);
                    m_cN_editor3.Attach2(selForm, m_cSkin_editor3);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setSkinEditor: " + ex.Message);
            }
        }

        public static void SelectSkin()
        {
            try
            {
                Font sFont = new Font("Tahoma", 8);
                m_cSkin = null;
                m_cSkin = new cSkinConfiguration();

                m_cSkin.name = "Roki";
                m_cSkin.ActiveCaptionColor = Color.White;
                m_cSkin.InActiveCaptionColor = Color.White;
                m_cSkin.CaptionFont = sFont;

                m_cSkin.ActiveMenuColor = Color.FromArgb(0x666666);
                m_cSkin.ActiveMenuColorOver = Color.FromArgb(0x0);
                m_cSkin.InActiveMenuColor = Color.FromArgb(0x333333);
                m_cSkin.MenuBackgroundColor = Color.FromArgb(0xFFFFFF);

                m_cSkin.MenuFont = sFont;

                m_cSkin.Caption = frmComSkinForm.picResource[0].Picture;
                m_cSkin.Borders = frmComSkinForm.picResource[1].Picture;

                m_cSkin.BorderHasInactiveVersion = true;
                m_cSkin.ButtonHeight = 13;
                m_cSkin.ButtonWidth = 14;

                m_cSkin.ActiveLeftEnd = 54;
                m_cSkin.ActiveRightStart = 81;
                m_cSkin.ActiveRightEnd = 146;

                m_cSkin.InactiveOffset = 210;

                m_cSkin.LeftBorderWidth = 5;
                m_cSkin.RightBorderWidth = 5;

                m_cSkin.ControlButtonHasInactiveVersion = true;
                m_cSkin.CustomControlButtonPosition = true;
                m_cSkin.ControlButtonOffsetX = -6;
                m_cSkin.ControlButtonOffsetY = 6;

                m_cSkin.TitleStartOffsetY = 6;
                m_cSkin.BottomSizingBorderHeight = 2;
                m_cSkin.TopSizingBorderHeight = 2;
                m_cSkin.MenuStartOffsetY = 0;
                m_cSkin.DrawTitle = true;

                skinIsSet = true;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "SelectSkin: " + ex.Message);
            }
        }

        public static void SelectSkinEditor1(cSkinConfiguration m_cSkin)
        {
            try
            {
                Font sFont = new Font("Tahoma", 8);

                m_cSkin.name = "RokiEditor1";
                m_cSkin.ActiveCaptionColor = Color.White;
                m_cSkin.InActiveCaptionColor = Color.White;
                m_cSkin.CaptionFont = sFont;

                m_cSkin.ActiveMenuColor = Color.FromArgb(0xFFFFFF);
                m_cSkin.ActiveMenuColorOver = Color.FromArgb(0xFFFFFF);
                m_cSkin.InActiveMenuColor = Color.FromArgb(0xFFFFFF);
                m_cSkin.MenuBackgroundColor = Color.FromArgb(0x404040);
                m_cSkin.MenuFont = sFont;

                m_cSkin.Caption = frmComSkinForm.picResource[0].Picture;
                m_cSkin.Borders = frmComSkinForm.picResource[1].Picture;

                m_cSkin.BorderHasInactiveVersion = true;
                m_cSkin.ButtonHeight = 13;
                m_cSkin.ButtonWidth = 14;

                m_cSkin.ActiveLeftEnd = 54;
                m_cSkin.ActiveRightStart = 81;
                m_cSkin.ActiveRightEnd = 146;

                m_cSkin.InactiveOffset = 210;

                m_cSkin.LeftBorderWidth = 5;
                m_cSkin.RightBorderWidth = 5;

                m_cSkin.ControlButtonHasInactiveVersion = true;
                m_cSkin.CustomControlButtonPosition = true;
                m_cSkin.ControlButtonOffsetX = -6;
                m_cSkin.ControlButtonOffsetY = 6;

                m_cSkin.TitleStartOffsetY = 6;
                m_cSkin.BottomSizingBorderHeight = 2;
                m_cSkin.TopSizingBorderHeight = 2;
                m_cSkin.MenuStartOffsetY = 0;
                m_cSkin.DrawTitle = true;

                skinIsSet = true;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "SelectSkinEditor: " + ex.Message);
            }
        }

        public static void SelectSkinEditor2(cSkinConfiguration m_cSkin)
        {
            try
            {
                Font sFont = new Font("Tahoma", 7);

                m_cSkin.name = "RokiEditor2";
                m_cSkin.ActiveCaptionColor = Color.White;
                m_cSkin.InActiveCaptionColor = Color.White;
                m_cSkin.CaptionFont = sFont;

                m_cSkin.ActiveMenuColor = Color.FromArgb(0xFFFFFF);
                m_cSkin.ActiveMenuColorOver = Color.FromArgb(0xFFFFFF);
                m_cSkin.InActiveMenuColor = Color.FromArgb(0xFFFFFF);
                m_cSkin.MenuBackgroundColor = Color.FromArgb(0x404040);
                m_cSkin.MenuFont = sFont;

                m_cSkin.Caption = frmComSkinForm.pctEditorResource.Picture;
                m_cSkin.Borders = frmComSkinForm.pctEditorResource.Picture;

                m_cSkin.BorderHasInactiveVersion = true;
                m_cSkin.ButtonHeight = 0;
                m_cSkin.ButtonWidth = 0;

                m_cSkin.ActiveLeftEnd = 54;
                m_cSkin.ActiveRightStart = 81;
                m_cSkin.ActiveRightEnd = 146;

                m_cSkin.InactiveOffset = 210;

                m_cSkin.LeftBorderWidth = 5;
                m_cSkin.RightBorderWidth = 5;

                m_cSkin.ControlButtonHasInactiveVersion = true;
                m_cSkin.CustomControlButtonPosition = true;
                m_cSkin.ControlButtonOffsetX = -6;
                m_cSkin.ControlButtonOffsetY = 6;

                m_cSkin.TitleStartOffsetY = 1;
                m_cSkin.BottomSizingBorderHeight = 2;
                m_cSkin.TopSizingBorderHeight = 2;
                m_cSkin.MenuStartOffsetY = 0;
                m_cSkin.DrawTitle = false;

                skinIsSet = true;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "SelectSkinEditor: " + ex.Message);
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging implementation
        }
    }
}

