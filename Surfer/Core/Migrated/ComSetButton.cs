
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComSetButton
    {
        public const long btnColorRed = 0xFF;
        public const long btnColorOrange = 0x80FF;
        public const long btnColorGray = 0x808080;
        public const long btnColorGreen = 0xC000;
        public const long btnColorBlue = 0xFF0000;
        public const long btnColorBrown = 0x40C0;
        public const long btnColorBlack = 0x0;
        public const long btnColorYellow = 0xFFFF;
        public const long btnColorPurple = 0xC000C0;
        public const long btnColorCustomBlue = 0xC0C000;
        public const long btnColorCustomBrown = 0xC0;
        public const long btnColorCustomGreen = 0x80FF80;
        public const long btnColorDarkBlue = 0x800000;
        public const long btnColorDarkGreen = 0x8000;

        public static void setButton(object buttonComponent, bool toEnable, long colorType)
        {
            try
            {
                if (buttonComponent == null) return;

                dynamic button = buttonComponent;
                
                if (toEnable)
                {
                    button.Enabled = true;
                    button.BackColor = colorType;
                }
                else
                {
                    button.BackColor = 0xC0C0C0;
                    button.Enabled = false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setButton: {ex.GetHashCode()}  {ex.Message}");
            }
        }

        private static void ErrorLogWrite(string logType, string message)
        {
            // Business logic placeholder for error logging
            // Original implementation would be in another module
        }
    }
}

