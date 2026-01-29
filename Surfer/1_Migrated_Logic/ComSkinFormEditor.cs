
using System;
using System.Drawing;
using System.Windows.Forms;

namespace Surfer.Core.LegacyLogic
{
    public class frmComSkinFormEditor : Form
    {
        private PictureBox pctEditorResource;
        private PictureBox pctEditorResource111;
        private TextBox Text1;
        private PictureBox[] picResource;
        private object[] jingleButton;

        public frmComSkinFormEditor()
        {
            InitializeComponent();
        }

        private void InitializeComponent()
        {
            this.Text = "Form2";
            this.ClientSize = new Size(19830, 5535);
            this.StartPosition = FormStartPosition.WindowsDefaultLocation;
            this.BackColor = SystemColors.Control;

            pctEditorResource = new PictureBox();
            pctEditorResource.BorderStyle = BorderStyle.None;
            pctEditorResource.Size = new Size(18975, 135);
            pctEditorResource.Location = new Point(120, 4200);
            pctEditorResource.TabIndex = 5;

            pctEditorResource111 = new PictureBox();
            pctEditorResource111.BorderStyle = BorderStyle.None;
            pctEditorResource111.Size = new Size(18975, 135);
            pctEditorResource111.Location = new Point(0, 3480);
            pctEditorResource111.TabIndex = 4;

            Text1 = new TextBox();
            Text1.BackColor = Color.FromArgb(224, 224, 224);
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
            picResource[1].Location = new Point(2520, 360);
            picResource[1].TabIndex = 0;
            picResource[1].Visible = false;
            picResource[1].SizeMode = PictureBoxSizeMode.AutoSize;

            jingleButton = new object[2];

            this.Controls.Add(pctEditorResource);
            this.Controls.Add(pctEditorResource111);
            this.Controls.Add(Text1);
            this.Controls.Add(picResource[0]);
            this.Controls.Add(picResource[1]);
        }
    }
}

