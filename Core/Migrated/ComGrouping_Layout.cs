
using System;
using Surfer.Core.Infrastructure;

namespace Surfer.Core.LegacyLogic
{
    public static class modComGrouping_Layout
    {
        public static void resizeMetaDataGrouping()
        {
            try
            {
                var frm42NetGrouping = FormRegistry.GetForm<frm42NetGrouping>();
                var frm42MetaData = FormRegistry.GetForm<frm42MetaData>();
                
                if (frm42MetaData != null && frm42NetGrouping != null)
                {
                    if (frm42MetaData.pctForm != null && frm42MetaData.pctForm.Length > 8 && frm42MetaData.pctForm[8].Visible == true)
                    {
                        frm42NetGrouping.Width = frm42MetaData.pctForm[8].ScaleWidth;
                        frm42NetGrouping.Height = frm42MetaData.pctForm[8].ScaleHeight;
                        frm42NetGrouping.Move(0, 0);
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"resizeMetaDataGrouping: {ex.Message}");
            }
        }

        public static void setMetaDataGroupingLayout()
        {
            try
            {
                var frm42NetGrouping = FormRegistry.GetForm<frm42NetGrouping>();
                
                if (frm42NetGrouping != null)
                {
                    double formWidth = frm42NetGrouping.Width / Screen.TwipsPerPixelX;
                    double formHeight = (frm42NetGrouping.Height / Screen.TwipsPerPixelY) - 10;

                    if (frm42NetGrouping.pctGrouping != null && frm42NetGrouping.pctGrouping.Length > 4 && frm42NetGrouping.pctGrouping[4].Visible == true)
                    {
                        setMetaDataGroupingLayout_VoiceGroups(formWidth, formHeight);
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setMetaDataGroupingLayout: {ex.HResult}  {ex.Message}");
            }
        }

        public static void setMetaDataGroupingLayout_VoiceGroups(double formWidth, double formHeight)
        {
            try
            {
                var frm42NetGrouping = FormRegistry.GetForm<frm42NetGrouping>();
                
                if (frm42NetGrouping != null && frm42NetGrouping.pctGrouping != null && frm42NetGrouping.pctGrouping.Length > 4)
                {
                    frm42NetGrouping.pctGrouping[4].Width = formWidth;
                    frm42NetGrouping.pctGrouping[4].Height = formHeight;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setMetaDataGroupingLayout_VoiceGroups: {ex.HResult}  {ex.Message}");
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            ErrorLogger.LogError(level, message);
        }
    }

    internal static class Screen
    {
        public static double TwipsPerPixelX => 15.0;
        public static double TwipsPerPixelY => 15.0;
    }

    internal static class FormRegistry
    {
        public static T GetForm<T>() where T : class
        {
            return null;
        }
    }

    internal class frm42NetGrouping
    {
        public double Width { get; set; }
        public double Height { get; set; }
        public PictureBox[] pctGrouping { get; set; }
        
        public void Move(int x, int y)
        {
        }
    }

    internal class frm42MetaData
    {
        public PictureBox[] pctForm { get; set; }
    }

    internal class PictureBox
    {
        public bool Visible { get; set; }
        public double ScaleWidth { get; set; }
        public double ScaleHeight { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
    }

    internal static class ErrorLogger
    {
        public static void LogError(string level, string message)
        {
        }
    }
}

