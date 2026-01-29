
using System;
using System.Data;
using Microsoft.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;

namespace Surfer.Core.LegacyLogic
{
    public class frmComSkinForm : Form
    {
        private Button[] cmdAdmin;
        private CheckBox[] chkTimer;
        private PictureBox pctEditorResource;
        private TextBox Text1;
        private PictureBox[] picResource;
        private object[] jingleButton;
        private object[] asxNetwork;

        public frmComSkinForm()
        {
            InitializeComponent();
        }

        private void InitializeComponent()
        {
            this.Text = "Form2";
            this.ClientSize = new Size(8220, 5535);
            this.StartPosition = FormStartPosition.WindowsDefaultLocation;

            cmdAdmin = new Button[25];
            cmdAdmin[24] = new Button();
            cmdAdmin[24].Text = "stop1";
            cmdAdmin[24].Size = new Size(615, 255);
            cmdAdmin[24].Location = new Point(1440, 4440);
            cmdAdmin[24].TabIndex = 6;

            chkTimer = new CheckBox[2];
            chkTimer[1] = new CheckBox();
            chkTimer[1].Text = "main";
            chkTimer[1].Size = new Size(855, 255);
            chkTimer[1].Location = new Point(360, 1920);
            chkTimer[1].TabIndex = 5;

            pctEditorResource = new PictureBox();
            pctEditorResource.BorderStyle = BorderStyle.None;
            pctEditorResource.Size = new Size(6735, 135);
            pctEditorResource.Location = new Point(840, 3480);
            pctEditorResource.TabIndex = 4;

            Text1 = new TextBox();
            Text1.BackColor = Color.Yellow;
            Text1.Size = new Size(2055, 285);
            Text1.Location = new Point(4440, 2400);
            Text1.TabIndex = 3;
            Text1.Text = "Text1";

            picResource = new PictureBox[2];
            picResource[0] = new PictureBox();
            picResource[0].BorderStyle = BorderStyle.None;
            picResource[0].Size = new Size(6135, 495);
            picResource[0].Location = new Point(1440, 1440);
            picResource[0].TabIndex = 1;

            picResource[1] = new PictureBox();
            picResource[1].BorderStyle = BorderStyle.None;
            picResource[1].Size = new Size(2100, 600);
            picResource[1].Location = new Point(2640, 480);
            picResource[1].TabIndex = 0;
            picResource[1].Visible = false;
            picResource[1].TabStop = false;
            picResource[1].SizeMode = PictureBoxSizeMode.AutoSize;

            this.Controls.Add(cmdAdmin[24]);
            this.Controls.Add(chkTimer[1]);
            this.Controls.Add(pctEditorResource);
            this.Controls.Add(Text1);
            this.Controls.Add(picResource[0]);
            this.Controls.Add(picResource[1]);
        }
    }
}

