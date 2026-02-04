
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class ComFormWithinForm
    {
        // ****************************************
        // *
        // * Comments         : Display forms within a form
        // *
        // ****************************************
        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetParent(IntPtr hWndChild, IntPtr hWndNewParent);

        public static bool FormWithinForm(IntPtr parentHandle, IntPtr childHandle)
        {
            // This will display a form within a form,
            // but can also be used to display and kind of child
            // control within a container.  You can adjust the
            // positioning of the parent or child as needed

            try
            {
                IntPtr result = SetParent(childHandle, parentHandle);
                return result != IntPtr.Zero;
            }
            catch
            {
                return false;
            }
        }
    }
}

