
using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace Surfer.Core.LegacyLogic
{
    public partial class frmMessage : Form
    {
        // Windows API declarations for window positioning
        [DllImport("user32.dll")]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);

        private static readonly IntPtr HWND_TOPMOST = new IntPtr(-1);
        private const uint SWP_NOMOVE = 0x0002;
        private const uint SWP_NOSIZE = 0x0001;

        private Label lblMessage;
        private TextBox txtMessage;
        private Button Command1;

        public frmMessage()
        {
            InitializeComponent();
        }

        private void InitializeComponent()
        {
            this.lblMessage = new Label();
            this.txtMessage = new TextBox();
            this.Command1 = new Button();
            
            this.SuspendLayout();
            
            // lblMessage
            this.lblMessage.BackColor = System.Drawing.Color.Transparent;
            this.lblMessage.Font = new System.Drawing.Font("MS Sans Serif", 8.25F, System.Drawing.FontStyle.Bold);
            this.lblMessage.ForeColor = System.Drawing.Color.Yellow;
            this.lblMessage.Location = new System.Drawing.Point(120, 120);
            this.lblMessage.Name = "lblMessage";
            this.lblMessage.Size = new System.Drawing.Size(3375, 375);
            this.lblMessage.TabIndex = 0;
            
            // txtMessage
            this.txtMessage.BackColor = System.Drawing.Color.Black;
            this.txtMessage.BorderStyle = BorderStyle.None;
            this.txtMessage.Font = new System.Drawing.Font("MS Sans Serif", 8.25F, System.Drawing.FontStyle.Bold);
            this.txtMessage.ForeColor = System.Drawing.Color.White;
            this.txtMessage.Location = new System.Drawing.Point(120, 600);
            this.txtMessage.Multiline = true;
            this.txtMessage.Name = "txtMessage";
            this.txtMessage.ReadOnly = true;
            this.txtMessage.Size = new System.Drawing.Size(3375, 975);
            this.txtMessage.TabIndex = 1;
            
            // Command1
            this.Command1.Location = new System.Drawing.Point(2160, 1800);
            this.Command1.Name = "Command1";
            this.Command1.Size = new System.Drawing.Size(1335, 255);
            this.Command1.TabIndex = 2;
            this.Command1.Text = "OK";
            this.Command1.Click += new EventHandler(this.Command1_Click);
            
            // frmMessage
            this.BackColor = System.Drawing.Color.Black;
            this.ClientSize = new System.Drawing.Size(3615, 2175);
            this.Controls.Add(this.Command1);
            this.Controls.Add(this.txtMessage);
            this.Controls.Add(this.lblMessage);
            this.FormBorderStyle = FormBorderStyle.FixedToolWindow;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "frmMessage";
            this.ShowInTaskbar = false;
            this.StartPosition = FormStartPosition.WindowsDefaultLocation;
            this.Load += new EventHandler(this.Form_Load);
            
            this.ResumeLayout(false);
            this.PerformLayout();
        }

        private void Command1_Click(object sender, EventArgs e)
        {
            this.Hide();
        }

        private void Form_Load(object sender, EventArgs e)
        {
            //Call SetTranslucent(Me.hWnd, 180)
            //Me.ZOrder 0
            OnTop(this);
        }

        private void OnTop(Form form)
        {
            SetWindowPos(form.Handle, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE);
        }
    }
}

