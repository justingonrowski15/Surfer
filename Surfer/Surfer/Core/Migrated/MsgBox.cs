
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public enum eMsgIcon
    {
        mbNone,
        mbExclamation,
        mbInformation,
        mbCritical,
        mbQuestion
    }

    public enum StandardIconEnum : uint
    {
        IDI_ASTERISK = 32516,
        IDI_EXCLAMATION = 32515,
        IDI_HAND = 32513,
        IDI_QUESTION = 32514
    }

    public enum eBtns
    {
        mbOKOnly,
        mbOKCancel,
        mbAbortRetryIgnore,
        mbYesNoCancel,
        mbYesNo,
        mbRetryCancel
    }

    public class MsgBoxLogic
    {
        private const uint MB_ICONEXCLAMATION = 49;
        private const uint MB_ICONHAND = 17;
        private const uint MB_ICONINFORMATION = 65;

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr LoadIcon(IntPtr hInstance, StandardIconEnum lpIconNum);

        [DllImport("user32.dll")]
        private static extern bool DrawIcon(IntPtr hDC, int x, int y, IntPtr hIcon);

        [DllImport("user32.dll")]
        private static extern bool MessageBeep(uint uType);

        public long g_lBtnClicked { get; private set; }
        public bool g_bDontAsk { get; private set; }

        public MsgBoxLogic()
        {
            g_lBtnClicked = 0;
            g_bDontAsk = false;
        }

        public long Msg(string prompt, 
                       eBtns buttons = eBtns.mbOKOnly, 
                       string title = "", 
                       eMsgIcon msgIcon = eMsgIcon.mbNone, 
                       long defaultBtn = 1, 
                       bool showDontAsk = false)
        {
            try
            {
                string[] btnText;

                string titleBar = SetTitleBar(title);
                LoadIconInternal(msgIcon);
                
                switch (buttons)
                {
                    case eBtns.mbOKOnly:
                        btnText = new[] { "Ok" };
                        break;
                    case eBtns.mbOKCancel:
                        btnText = new[] { "Ok", "Cancel" };
                        break;
                    case eBtns.mbAbortRetryIgnore:
                        btnText = new[] { "Abort", "Retry", "Ignore" };
                        break;
                    case eBtns.mbYesNoCancel:
                        btnText = new[] { "Yes", "No", "Cancel" };
                        break;
                    case eBtns.mbYesNo:
                        btnText = new[] { "Yes", "No" };
                        break;
                    case eBtns.mbRetryCancel:
                        btnText = new[] { "Retry", "Cancel" };
                        break;
                    default:
                        btnText = new[] { "Ok" };
                        break;
                }

                ProcessButtons(btnText, msgIcon, prompt, showDontAsk, defaultBtn);
                
                return g_lBtnClicked;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Msg: {ex.Message}");
                return 0;
            }
        }

        public long MsgCstm(string prompt, 
                           string title, 
                           eMsgIcon msgIcon, 
                           long defaultBtn, 
                           bool showDontAsk, 
                           params string[] btnText)
        {
            try
            {
                string titleBar = SetTitleBar(title);
                LoadIconInternal(msgIcon);
                
                ProcessButtons(btnText, msgIcon, prompt, showDontAsk, defaultBtn);
                
                return g_lBtnClicked;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"MsgCstm: {ex.Message}");
                return 0;
            }
        }

        public void BtnActionClick(int index, bool dontAskValue)
        {
            try
            {
                g_lBtnClicked = index + 1;
                g_bDontAsk = dontAskValue;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"btnAction_Click: {ex.Message}");
            }
        }

        public void FormLoad()
        {
            try
            {
                g_lBtnClicked = 0;
                g_bDontAsk = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Form_Load: {ex.Message}");
            }
        }

        private void LoadIconInternal(eMsgIcon msgIcon)
        {
            try
            {
                if (msgIcon != eMsgIcon.mbNone)
                {
                    IntPtr hIcon = IntPtr.Zero;
                    
                    switch (msgIcon)
                    {
                        case eMsgIcon.mbExclamation:
                            hIcon = LoadIcon(IntPtr.Zero, StandardIconEnum.IDI_EXCLAMATION);
                            MessageBeep(MB_ICONEXCLAMATION);
                            break;
                        case eMsgIcon.mbInformation:
                            hIcon = LoadIcon(IntPtr.Zero, StandardIconEnum.IDI_ASTERISK);
                            MessageBeep(MB_ICONINFORMATION);
                            break;
                        case eMsgIcon.mbCritical:
                            hIcon = LoadIcon(IntPtr.Zero, StandardIconEnum.IDI_HAND);
                            MessageBeep(MB_ICONHAND);
                            break;
                        case eMsgIcon.mbQuestion:
                            hIcon = LoadIcon(IntPtr.Zero, StandardIconEnum.IDI_QUESTION);
                            break;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"LoadIcon: {ex.Message}");
            }
        }

        private void ProcessButtons(string[] btnText, eMsgIcon msgIcon, string prompt, bool showDontAsk, long defaultBtn)
        {
            try
            {
                int buttonCount = btnText.Length;
                
                if (defaultBtn > buttonCount)
                {
                    defaultBtn = buttonCount;
                }
                else if (defaultBtn < 1)
                {
                    defaultBtn = 1;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"PositionForm: {ex.Message}");
            }
        }

        private ButtonLayoutInfo SetBtns(string[] btnText, eMsgIcon msgIcon, int screenWidth, int formWidth, int textWidth)
        {
            try
            {
                var layoutInfo = new ButtonLayoutInfo();
                
                int maxWidth;
                if (formWidth < screenWidth / 4)
                {
                    maxWidth = screenWidth / 4;
                }
                else if (formWidth < screenWidth / 2)
                {
                    maxWidth = screenWidth / 2;
                }
                else
                {
                    maxWidth = (int)(screenWidth * 0.75);
                }

                List<int> rowWidth = new List<int> { 0 };
                List<int> btnsInRow = new List<int> { 0 };
                int currentRow = 0;
                int rightMost = 0;

                for (int i = 0; i < btnText.Length; i++)
                {
                    int buttonWidth = CalculateButtonWidth(btnText[i], textWidth);
                    
                    layoutInfo.ButtonWidths.Add(buttonWidth);
                    
                    rowWidth[currentRow] += buttonWidth + 120;
                    btnsInRow[currentRow]++;
                }

                layoutInfo.RowWidths = rowWidth;
                layoutInfo.ButtonsInRow = btnsInRow;
                layoutInfo.FormWidth = formWidth;
                
                return layoutInfo;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"SetBtns: {ex.Message}");
                return new ButtonLayoutInfo();
            }
        }

        private int CalculateButtonWidth(string text, int baseWidth)
        {
            return baseWidth * (text.Length + 2);
        }

        private int SetDontAsk(bool showDontAsk, int buttonTop, int buttonHeight)
        {
            try
            {
                int formHeight;
                
                if (showDontAsk)
                {
                    int checkBoxTop = buttonTop + buttonHeight + 120;
                    formHeight = checkBoxTop + 195 + 630;
                }
                else
                {
                    formHeight = buttonTop + buttonHeight + 630;
                }

                return formHeight;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"SetDontAsk: {ex.Message}");
                return 0;
            }
        }

        private LabelDimensions SetLabelWidth(string prompt, eMsgIcon msgIcon, int screenWidth, int textWidth, int textHeight)
        {
            try
            {
                var dimensions = new LabelDimensions();
                
                int labelWidth = textWidth * prompt.Length;
                int labelLeft = msgIcon != eMsgIcon.mbNone ? 780 : 180;
                
                dimensions.Width = labelWidth;
                dimensions.Left = labelLeft;
                dimensions.Height = textHeight;
                
                int formWidth = labelLeft + labelWidth + 240;
                if (formWidth < 3330)
                {
                    formWidth = 3330;
                }

                if (labelLeft + labelWidth + 240 > screenWidth * 0.75)
                {
                    dimensions.Width = (int)(screenWidth * 0.75) - (labelLeft + 120);
                    dimensions.WordWrap = true;
                    formWidth = screenWidth;
                }
                else
                {
                    dimensions.WordWrap = false;
                }

                dimensions.FormWidth = formWidth;
                
                return dimensions;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"SetLabelWidth: {ex.Message}");
                return new LabelDimensions();
            }
        }

        private string SetTitleBar(string title)
        {
            try
            {
                if (!string.IsNullOrEmpty(title))
                {
                    return title;
                }
                else
                {
                    return System.Reflection.Assembly.GetExecutingAssembly().GetName().Name ?? "42NET Surfer";
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"SetTitleBar: {ex.Message}");
                return "42NET Surfer";
            }
        }

        private void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging implementation
            System.Diagnostics.Debug.WriteLine($"[{level}] {message}");
        }

        private class ButtonLayoutInfo
        {
            public List<int> ButtonWidths { get; set; } = new List<int>();
            public List<int> RowWidths { get; set; } = new List<int>();
            public List<int> ButtonsInRow { get; set; } = new List<int>();
            public int FormWidth { get; set; }
        }

        private class LabelDimensions
        {
            public int Width { get; set; }
            public int Height { get; set; }
            public int Left { get; set; }
            public int FormWidth { get; set; }
            public bool WordWrap { get; set; }
        }
    }
}

