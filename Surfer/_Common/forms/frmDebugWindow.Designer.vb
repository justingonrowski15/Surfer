<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class frmDebugWindow
    Inherits System.Windows.Forms.Form

    'Form overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()> _
    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
        Try
            If disposing AndAlso components IsNot Nothing Then
                components.Dispose()
            End If
        Finally
            MyBase.Dispose(disposing)
        End Try
    End Sub

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> _
    Private Sub InitializeComponent()
        Me.splMain = New System.Windows.Forms.SplitContainer()
        Me.txtDebug = New System.Windows.Forms.TextBox()
        Me.splMainRight = New System.Windows.Forms.SplitContainer()
        Me.txtLog = New System.Windows.Forms.TextBox()
        Me.splMainRightBottom = New System.Windows.Forms.SplitContainer()
        Me.btnOpacity = New System.Windows.Forms.Button()
        Me.txtNotice = New System.Windows.Forms.TextBox()
        CType(Me.splMain, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.splMain.Panel1.SuspendLayout()
        Me.splMain.Panel2.SuspendLayout()
        Me.splMain.SuspendLayout()
        CType(Me.splMainRight, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.splMainRight.Panel1.SuspendLayout()
        Me.splMainRight.Panel2.SuspendLayout()
        Me.splMainRight.SuspendLayout()
        CType(Me.splMainRightBottom, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.splMainRightBottom.Panel1.SuspendLayout()
        Me.splMainRightBottom.Panel2.SuspendLayout()
        Me.splMainRightBottom.SuspendLayout()
        Me.SuspendLayout()
        '
        'splMain
        '
        Me.splMain.Dock = System.Windows.Forms.DockStyle.Fill
        Me.splMain.Location = New System.Drawing.Point(0, 0)
        Me.splMain.Name = "splMain"
        '
        'splMain.Panel1
        '
        Me.splMain.Panel1.Controls.Add(Me.txtDebug)
        '
        'splMain.Panel2
        '
        Me.splMain.Panel2.Controls.Add(Me.splMainRight)
        Me.splMain.Size = New System.Drawing.Size(104, 0)
        Me.splMain.SplitterDistance = 34
        Me.splMain.TabIndex = 0
        '
        'txtDebug
        '
        Me.txtDebug.BackColor = System.Drawing.Color.FromArgb(CType(CType(64, Byte), Integer), CType(CType(64, Byte), Integer), CType(CType(64, Byte), Integer))
        Me.txtDebug.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.txtDebug.Dock = System.Windows.Forms.DockStyle.Fill
        Me.txtDebug.ForeColor = System.Drawing.Color.Yellow
        Me.txtDebug.Location = New System.Drawing.Point(0, 0)
        Me.txtDebug.Multiline = True
        Me.txtDebug.Name = "txtDebug"
        Me.txtDebug.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.txtDebug.Size = New System.Drawing.Size(34, 0)
        Me.txtDebug.TabIndex = 0
        '
        'splMainRight
        '
        Me.splMainRight.Dock = System.Windows.Forms.DockStyle.Fill
        Me.splMainRight.Location = New System.Drawing.Point(0, 0)
        Me.splMainRight.Name = "splMainRight"
        Me.splMainRight.Orientation = System.Windows.Forms.Orientation.Horizontal
        '
        'splMainRight.Panel1
        '
        Me.splMainRight.Panel1.Controls.Add(Me.txtLog)
        '
        'splMainRight.Panel2
        '
        Me.splMainRight.Panel2.Controls.Add(Me.splMainRightBottom)
        Me.splMainRight.Size = New System.Drawing.Size(66, 0)
        Me.splMainRight.SplitterDistance = 25
        Me.splMainRight.TabIndex = 0
        '
        'txtLog
        '
        Me.txtLog.BackColor = System.Drawing.Color.DarkSlateGray
        Me.txtLog.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.txtLog.Dock = System.Windows.Forms.DockStyle.Fill
        Me.txtLog.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.75!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(238, Byte))
        Me.txtLog.ForeColor = System.Drawing.Color.White
        Me.txtLog.Location = New System.Drawing.Point(0, 0)
        Me.txtLog.Multiline = True
        Me.txtLog.Name = "txtLog"
        Me.txtLog.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.txtLog.Size = New System.Drawing.Size(66, 25)
        Me.txtLog.TabIndex = 1
        '
        'splMainRightBottom
        '
        Me.splMainRightBottom.Dock = System.Windows.Forms.DockStyle.Fill
        Me.splMainRightBottom.Location = New System.Drawing.Point(0, 0)
        Me.splMainRightBottom.Name = "splMainRightBottom"
        '
        'splMainRightBottom.Panel1
        '
        Me.splMainRightBottom.Panel1.BackColor = System.Drawing.Color.Black
        Me.splMainRightBottom.Panel1.Controls.Add(Me.btnOpacity)
        '
        'splMainRightBottom.Panel2
        '
        Me.splMainRightBottom.Panel2.Controls.Add(Me.txtNotice)
        Me.splMainRightBottom.Size = New System.Drawing.Size(66, 25)
        Me.splMainRightBottom.SplitterDistance = 25
        Me.splMainRightBottom.TabIndex = 0
        '
        'btnOpacity
        '
        Me.btnOpacity.Anchor = CType(((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Left) _
            Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.btnOpacity.BackColor = System.Drawing.Color.Gray
        Me.btnOpacity.FlatStyle = System.Windows.Forms.FlatStyle.Flat
        Me.btnOpacity.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.75!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(238, Byte))
        Me.btnOpacity.ForeColor = System.Drawing.Color.White
        Me.btnOpacity.Location = New System.Drawing.Point(14, 17)
        Me.btnOpacity.Name = "btnOpacity"
        Me.btnOpacity.Size = New System.Drawing.Size(0, 31)
        Me.btnOpacity.TabIndex = 3
        Me.btnOpacity.Text = "Opacity"
        Me.btnOpacity.UseVisualStyleBackColor = False
        '
        'txtNotice
        '
        Me.txtNotice.BackColor = System.Drawing.SystemColors.InactiveCaption
        Me.txtNotice.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.txtNotice.Dock = System.Windows.Forms.DockStyle.Fill
        Me.txtNotice.ForeColor = System.Drawing.Color.White
        Me.txtNotice.Location = New System.Drawing.Point(0, 0)
        Me.txtNotice.Multiline = True
        Me.txtNotice.Name = "txtNotice"
        Me.txtNotice.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.txtNotice.Size = New System.Drawing.Size(37, 25)
        Me.txtNotice.TabIndex = 1
        '
        'frmDebugWindow
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(104, 0)
        Me.Controls.Add(Me.splMain)
        Me.Name = "frmDebugWindow"
        Me.Text = "Debug window"
        Me.splMain.Panel1.ResumeLayout(False)
        Me.splMain.Panel1.PerformLayout()
        Me.splMain.Panel2.ResumeLayout(False)
        CType(Me.splMain, System.ComponentModel.ISupportInitialize).EndInit()
        Me.splMain.ResumeLayout(False)
        Me.splMainRight.Panel1.ResumeLayout(False)
        Me.splMainRight.Panel1.PerformLayout()
        Me.splMainRight.Panel2.ResumeLayout(False)
        CType(Me.splMainRight, System.ComponentModel.ISupportInitialize).EndInit()
        Me.splMainRight.ResumeLayout(False)
        Me.splMainRightBottom.Panel1.ResumeLayout(False)
        Me.splMainRightBottom.Panel2.ResumeLayout(False)
        Me.splMainRightBottom.Panel2.PerformLayout()
        CType(Me.splMainRightBottom, System.ComponentModel.ISupportInitialize).EndInit()
        Me.splMainRightBottom.ResumeLayout(False)
        Me.ResumeLayout(False)

    End Sub
    Friend WithEvents splMain As System.Windows.Forms.SplitContainer
    Friend WithEvents splMainRight As System.Windows.Forms.SplitContainer
    Friend WithEvents splMainRightBottom As System.Windows.Forms.SplitContainer
    Friend WithEvents txtDebug As System.Windows.Forms.TextBox
    Friend WithEvents txtLog As System.Windows.Forms.TextBox
    Friend WithEvents txtNotice As System.Windows.Forms.TextBox
    Friend WithEvents btnOpacity As System.Windows.Forms.Button
End Class
