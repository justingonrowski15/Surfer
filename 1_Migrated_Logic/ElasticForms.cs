
using System;
using System.Drawing;
using System.Windows.Forms;

namespace Surfer.Core.LegacyLogic
{
    /// <summary>
    /// Title:    Elastic Forms
    /// Author:   Leigh Bowers
    /// Email:    compulsion@esheep.freeserve.co.uk
    /// WWW:      http://www.esheep.freeserve.co.uk/compulsion
    /// Version:  1.01
    /// Date:     19th June 1999
    /// License:  Freely Distributable (non-commercial use)
    /// </summary>
    public class clsElasticForms : IDisposable
    {
        private Form fForm;

        private int lOriginalWidth;
        private int lOriginalHeight;

        private int lMinWidth;
        private int lMinHeight;

        private struct udtControl
        {
            public int lLeft;
            public int lTop;
            public int lWidth;
            public int lHeight;
        }

        private udtControl[] aControls;

        private bool bDisableResize;
        private int lPreviousWidth;
        private int lPreviousHeight;

        public Form Form
        {
            set
            {
                fForm = value;

                lOriginalWidth = fForm.Width;
                lOriginalHeight = fForm.Height;

                int iCount = 0;
                aControls = new udtControl[fForm.Controls.Count];

                foreach (Control cControl in fForm.Controls)
                {
                    try
                    {
                        aControls[iCount].lLeft = cControl.Left;
                        aControls[iCount].lTop = cControl.Top;
                        aControls[iCount].lWidth = cControl.Width;
                        aControls[iCount].lHeight = cControl.Height;
                    }
                    catch
                    {
                    }
                    iCount++;
                }
            }
        }

        public void FormResize()
        {
            if (fForm == null || bDisableResize)
                return;

            if (fForm.WindowState == FormWindowState.Minimized)
                return;

            bDisableResize = true;
            if (fForm.Width < lMinWidth)
                fForm.Width = lMinWidth;
            if (fForm.Height < lMinHeight)
                fForm.Height = lMinHeight;
            bDisableResize = false;

            if (lPreviousWidth == fForm.Width && lPreviousHeight == fForm.Height)
                return;

            lPreviousWidth = fForm.Width;
            lPreviousHeight = fForm.Height;

            int iTaskBarHeight = 28;
            float sOriginalWidthUnit = (float)lOriginalWidth / fForm.Width;
            float sOriginalHeightUnit = (float)(lOriginalHeight - iTaskBarHeight) / (fForm.Height - iTaskBarHeight);

            int iCount = 0;

            foreach (Control cControl in fForm.Controls)
            {
                try
                {
                    cControl.Left = (int)(aControls[iCount].lLeft / sOriginalWidthUnit);
                    cControl.Top = (int)(aControls[iCount].lTop / sOriginalHeightUnit);
                    cControl.Width = (int)(aControls[iCount].lWidth / sOriginalWidthUnit);
                    cControl.Height = (int)(aControls[iCount].lHeight / sOriginalHeightUnit);
                }
                catch
                {
                }
                iCount++;
            }
        }

        public int MinWidth
        {
            set { lMinWidth = value; }
        }

        public int MinHeight
        {
            set { lMinHeight = value; }
        }

        public void Dispose()
        {
            fForm = null;
        }
    }
}

