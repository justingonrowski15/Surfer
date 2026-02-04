
using System;
using System.Drawing;

namespace Surfer.Core.LegacyLogic
{
    public static class modComSkinEditor
    {
        public static cNeoCaption m_cN;
        public static cSkinConfiguration m_cSkin;

        public static cNeoCaption m_cN_playlist;
        public static cNeoCaption m_cN_soundsource;
        public static cNeoCaption m_cN_statistics;
        public static cNeoCaption m_cN_plussongs;
        public static cNeoCaption m_cN_fixstartend;

        public static cSkinConfiguration m_cSkin_playlist;
        public static cSkinConfiguration m_cSkin_soundsource;
        public static cSkinConfiguration m_cSkin_statistics;
        public static cSkinConfiguration m_cSkin_plussongs;
        public static cSkinConfiguration m_cSkin_fixstartend;

        public static void setSkinMain(object selForm)
        {
            try
            {
                m_cN = new cNeoCaption();
                SelectSkinMain();
                m_cN.Attach2(selForm, m_cSkin);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setSkinMain: {ex.HResult}  {ex.Message}");
            }
        }

        public static void setSkinEditor(ref cNeoCaption skinObject, ref cSkinConfiguration conFiguration, object selForm)
        {
            try
            {
                skinObject = new cNeoCaption();
                conFiguration = new cSkinConfiguration();
                SelectSkinEditorOthers(conFiguration);
                skinObject.Attach2(selForm, conFiguration);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setSkinEditor: {ex.HResult}  {ex.Message}");
            }
        }

        public static void SelectSkinMain()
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
                
                m_cSkin.ActiveMenuColor = Color.White;
                m_cSkin.ActiveMenuColorOver = Color.FromArgb(0xE0, 0xE0, 0xE0);
                
                m_cSkin.InActiveMenuColor = Color.FromArgb(0x33, 0x33, 0x33);
                
                m_cSkin.MenuBackgroundColor = Color.FromArgb(0x80, 0x80, 0x80);
                
                m_cSkin.MenuFont = sFont;
                
                m_cSkin.Caption = frmComSkinFormEditor.picResource[0].Picture;
                m_cSkin.Borders = frmComSkinFormEditor.picResource[1].Picture;
                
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
                
                m_cSkin.TitleStartOffsetY = 7;
                m_cSkin.BottomSizingBorderHeight = 2;
                m_cSkin.TopSizingBorderHeight = 2;
                
                m_cSkin.MenuStartOffsetX = -180;
                m_cSkin.MenuStartOffsetY = 1;
                m_cSkin.DrawTitle = true;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"SelectSkinMain: {ex.HResult}  {ex.Message}");
            }
        }

        public static void SelectSkinEditorOthers(cSkinConfiguration thisSkin)
        {
            try
            {
                Font sFont = new Font("Tahoma", 7);
                
                thisSkin.name = "RokiEditor2";
                thisSkin.ActiveCaptionColor = Color.White;
                thisSkin.InActiveCaptionColor = Color.White;
                thisSkin.CaptionFont = sFont;
                
                thisSkin.ActiveMenuColor = Color.FromArgb(0xFF, 0xFF, 0xFF);
                thisSkin.ActiveMenuColorOver = Color.FromArgb(0xFF, 0xFF, 0xFF);
                thisSkin.InActiveMenuColor = Color.FromArgb(0xFF, 0xFF, 0xFF);
                thisSkin.MenuBackgroundColor = Color.FromArgb(0x40, 0x40, 0x40);
                thisSkin.MenuFont = sFont;
                
                thisSkin.Caption = frmComSkinFormEditor.pctEditorResource.Picture;
                thisSkin.Borders = frmComSkinFormEditor.pctEditorResource.Picture;
                
                thisSkin.BorderHasInactiveVersion = true;
                thisSkin.ButtonHeight = 0;
                thisSkin.ButtonWidth = 0;
                
                thisSkin.ActiveLeftEnd = 54;
                thisSkin.ActiveRightStart = 81;
                thisSkin.ActiveRightEnd = 146;
                
                thisSkin.InactiveOffset = 210;
                
                thisSkin.LeftBorderWidth = 5;
                thisSkin.RightBorderWidth = 5;
                
                thisSkin.ControlButtonHasInactiveVersion = true;
                thisSkin.CustomControlButtonPosition = true;
                thisSkin.ControlButtonOffsetX = -6;
                thisSkin.ControlButtonOffsetY = 6;
                
                thisSkin.TitleStartOffsetY = 1;
                thisSkin.BottomSizingBorderHeight = 2;
                thisSkin.TopSizingBorderHeight = 2;
                thisSkin.MenuStartOffsetY = 0;
                thisSkin.DrawTitle = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"SelectSkinEditorOthers: {ex.HResult}  {ex.Message}");
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging implementation
        }
    }

    public class cNeoCaption
    {
        public void Attach2(object form, cSkinConfiguration skin)
        {
            // Placeholder for implementation
        }
    }

    public class cSkinConfiguration
    {
        public string name { get; set; }
        public Color ActiveCaptionColor { get; set; }
        public Color InActiveCaptionColor { get; set; }
        public Font CaptionFont { get; set; }
        public Color ActiveMenuColor { get; set; }
        public Color ActiveMenuColorOver { get; set; }
        public Color InActiveMenuColor { get; set; }
        public Color MenuBackgroundColor { get; set; }
        public Font MenuFont { get; set; }
        public object Caption { get; set; }
        public object Borders { get; set; }
        public bool BorderHasInactiveVersion { get; set; }
        public int ButtonHeight { get; set; }
        public int ButtonWidth { get; set; }
        public int ActiveLeftEnd { get; set; }
        public int ActiveRightStart { get; set; }
        public int ActiveRightEnd { get; set; }
        public int InactiveOffset { get; set; }
        public int LeftBorderWidth { get; set; }
        public int RightBorderWidth { get; set; }
        public bool ControlButtonHasInactiveVersion { get; set; }
        public bool CustomControlButtonPosition { get; set; }
        public int ControlButtonOffsetX { get; set; }
        public int ControlButtonOffsetY { get; set; }
        public int TitleStartOffsetY { get; set; }
        public int BottomSizingBorderHeight { get; set; }
        public int TopSizingBorderHeight { get; set; }
        public int MenuStartOffsetX { get; set; }
        public int MenuStartOffsetY { get; set; }
        public bool DrawTitle { get; set; }
    }

    public static class frmComSkinFormEditor
    {
        public static PictureResource[] picResource { get; set; } = new PictureResource[2];
        public static PictureResource pctEditorResource { get; set; } = new PictureResource();
    }

    public class PictureResource
    {
        public object Picture { get; set; }
    }
}

