
using System;
using System.IO;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public class ModComLogin
    {
        public static void SetLoginCaptions(LoginFormData formData)
        {
            try
            {
                formData.LblLoginCaption = SysCaptionsCommonExpression(40) + " ";
                formData.LblPasswordCaption = SysCaptionsCommonExpression(41) + " ";
                formData.OKButtonCaption = SysCaptionsCommonExpression(42);
                formData.CancelButtonCaption = SysCaptionsCommonExpression(43);
            }
            catch (Exception ex)
            {
                ErrorLogWriteLogin("ERR", $"setLoginCaptions: {ex.GetHashCode()}  {ex.Message}");
            }
        }

        public static void ErrorLogWriteLogin(string flag, string errorString)
        {
            StreamWriter writer = null;
            try
            {
                string fileName = Path.Combine(
                    GlobalConfig.DefErrorLogPath,
                    $"error-login-{GlobalConfig.DefApplicationName}_{DateTime.Now:yyMMdd}.err"
                );

                string errorS = $"{flag}\t{DateTime.Now:yyyy.MM.dd HH:mm:ss}\t{errorString}";

                writer = new StreamWriter(fileName, true);
                writer.WriteLine($"\"{errorS}\"");
            }
            catch
            {
                // Suppress secondary errors
            }
            finally
            {
                writer?.Close();
            }
        }

        public static void InitLogin(LoginFormData formData)
        {
            try
            {
                formData.Width = 9030;
                formData.Height = 5445;

                formData.LblLoginMoverBackStyle = 0;

                formData.ImgLogin0Width = 9005;
                formData.ImgLogin0Height = 5415;
                formData.ImgLogin0Left = 10;
                formData.ImgLogin0Top = 10;

                formData.ImgLogin1Width = 9005;
                formData.ImgLogin1Height = 5415;
                formData.ImgLogin1Left = 10;
                formData.ImgLogin1Top = 10;

                formData.ImgLogin0Visible = true;
                formData.ImgLogin1Visible = false;

                formData.LblLoginVisible = false;
                formData.LblPasswordVisible = false;
                formData.TxtUserNameVisible = false;
                formData.TxtPasswordVisible = false;
                formData.OKButtonVisible = false;
                formData.CancelButtonVisible = false;

                formData.LblIndicatorCaption = "";

                formData.ProgressBar1Visible = false;
                formData.PgbRetrievingVisible = false;
            }
            catch (Exception ex)
            {
                ErrorLogWriteLogin("ERR", $"initLogin: {ex.GetHashCode()}  {ex.Message}");
            }
        }

        public static void ShowLogin(LoginFormData formData, int index)
        {
            try
            {
                if (index == 0)
                {
                    formData.ImgLogin0Visible = true;
                    formData.ImgLogin1Visible = false;

                    formData.TxtUserNameText = "";
                    formData.TxtPasswordText = "";

                    formData.LblLoginVisible = true;
                    formData.LblPasswordVisible = true;

                    formData.TxtUserNameVisible = true;
                    formData.TxtPasswordVisible = true;

                    formData.OKButtonVisible = true;
                    formData.CancelButtonVisible = true;

                    SetButton(formData.OKButtonData, true, ButtonColor.BtnColorOrange);
                    SetButton(formData.CancelButtonData, true, ButtonColor.BtnColorGray);

                    formData.LblIndicatorCaption = "";

                    formData.ProgressBar1Visible = false;
                    formData.PgbRetrievingVisible = false;
                }
                else if (index == 1)
                {
                    formData.ImgLogin0Visible = false;
                    formData.ImgLogin1Visible = true;

                    formData.LblLoginVisible = false;
                    formData.LblPasswordVisible = false;
                    formData.TxtUserNameVisible = false;
                    formData.TxtPasswordVisible = false;

                    formData.OKButtonVisible = false;
                    formData.CancelButtonVisible = false;

                    formData.LblIndicatorCaption = GetLoginDisplayText(GlobalConfig.DefLanguage);

                    formData.ProgressBar1Top = 2595;
                    formData.ProgressBar1Left = 165;
                    formData.ProgressBar1Width = 8680;

                    formData.PgbRetrievingTop = 2595;
                    formData.PgbRetrievingLeft = 165;
                    formData.PgbRetrievingWidth = 8680;
                    formData.PgbRetrievingVisible = true;
                }
                else if (index == 2)
                {
                    formData.LblLoginVisible = false;
                    formData.LblPasswordVisible = false;
                    formData.TxtUserNameVisible = false;
                    formData.TxtPasswordVisible = false;
                    formData.OKButtonVisible = false;
                    formData.CancelButtonVisible = false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWriteLogin("ERR", $"showLogin: {ex.GetHashCode()}  {ex.Message}");
            }
        }

        private static string SysCaptionsCommonExpression(int index)
        {
            // Placeholder - implement actual caption retrieval logic
            return $"Caption_{index}";
        }

        private static void SetButton(ButtonData buttonData, bool enabled, ButtonColor color)
        {
            buttonData.Enabled = enabled;
            buttonData.Color = color;
        }

        private static string GetLoginDisplayText(string language)
        {
            // Placeholder - implement actual display text retrieval logic
            return "Loading...";
        }
    }

    public class LoginFormData
    {
        public int Width { get; set; }
        public int Height { get; set; }
        public int LblLoginMoverBackStyle { get; set; }
        
        public int ImgLogin0Width { get; set; }
        public int ImgLogin0Height { get; set; }
        public int ImgLogin0Left { get; set; }
        public int ImgLogin0Top { get; set; }
        public bool ImgLogin0Visible { get; set; }
        
        public int ImgLogin1Width { get; set; }
        public int ImgLogin1Height { get; set; }
        public int ImgLogin1Left { get; set; }
        public int ImgLogin1Top { get; set; }
        public bool ImgLogin1Visible { get; set; }
        
        public string LblLoginCaption { get; set; }
        public bool LblLoginVisible { get; set; }
        
        public string LblPasswordCaption { get; set; }
        public bool LblPasswordVisible { get; set; }
        
        public string TxtUserNameText { get; set; }
        public bool TxtUserNameVisible { get; set; }
        
        public string TxtPasswordText { get; set; }
        public bool TxtPasswordVisible { get; set; }
        
        public string OKButtonCaption { get; set; }
        public bool OKButtonVisible { get; set; }
        public ButtonData OKButtonData { get; set; } = new ButtonData();
        
        public string CancelButtonCaption { get; set; }
        public bool CancelButtonVisible { get; set; }
        public ButtonData CancelButtonData { get; set; } = new ButtonData();
        
        public string LblIndicatorCaption { get; set; }
        
        public bool ProgressBar1Visible { get; set; }
        public int ProgressBar1Top { get; set; }
        public int ProgressBar1Left { get; set; }
        public int ProgressBar1Width { get; set; }
        
        public bool PgbRetrievingVisible { get; set; }
        public int PgbRetrievingTop { get; set; }
        public int PgbRetrievingLeft { get; set; }
        public int PgbRetrievingWidth { get; set; }
    }

    public class ButtonData
    {
        public bool Enabled { get; set; }
        public ButtonColor Color { get; set; }
    }

    public enum ButtonColor
    {
        BtnColorOrange,
        BtnColorGray
    }

    public static class GlobalConfig
    {
        public static string DefErrorLogPath { get; set; } = @"C:\Logs\";
        public static string DefApplicationName { get; set; } = "SurferMAM";
        public static string DefLanguage { get; set; } = "EN";
    }
}

