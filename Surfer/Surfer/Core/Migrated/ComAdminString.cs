
namespace Surfer.Core.LegacyLogic
{
    public static class modComAdminString
    {
        public static string adminString;

        private static string chkString = string.Empty;

        public static void checkAdminString(int inKey)
        {
            if (inKey == 32)
            {
                chkString = string.Empty;
                return;
            }

            chkString = chkString + inKey.ToString();

            if (chkString == "4849494849")
            {
                // frm42Commercials.pctAdmin.Visible = True
                // UI logic omitted - should be handled in presentation layer
                chkString = string.Empty;
            }
            else if (chkString == "4949494949")
            {
                // frm42Commercials.pctAdmin.Visible = False
                // UI logic omitted - should be handled in presentation layer
                chkString = string.Empty;
            }
        }
    }
}

