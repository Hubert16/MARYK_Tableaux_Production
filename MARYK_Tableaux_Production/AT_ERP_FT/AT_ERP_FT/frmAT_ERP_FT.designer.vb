<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class frmAT_ERP_FT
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
        Dim DataGridViewCellStyle1 As System.Windows.Forms.DataGridViewCellStyle = New System.Windows.Forms.DataGridViewCellStyle()
        Dim DataGridViewCellStyle2 As System.Windows.Forms.DataGridViewCellStyle = New System.Windows.Forms.DataGridViewCellStyle()
        Dim DataGridViewCellStyle3 As System.Windows.Forms.DataGridViewCellStyle = New System.Windows.Forms.DataGridViewCellStyle()
        Dim DataGridViewCellStyle4 As System.Windows.Forms.DataGridViewCellStyle = New System.Windows.Forms.DataGridViewCellStyle()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(frmAT_ERP_FT))
        Me.pnTop = New System.Windows.Forms.Panel()
        Me.chkPF = New System.Windows.Forms.RadioButton()
        Me.pnBottom = New System.Windows.Forms.Panel()
        Me.cmdCrea_FT = New System.Windows.Forms.Button()
        Me.cmdNew_FT = New System.Windows.Forms.Button()
        Me.cmdLoad_Cells = New System.Windows.Forms.Button()
        Me.pnCenter = New System.Windows.Forms.Panel()
        Me.dgvIngre = New System.Windows.Forms.DataGridView()
        Me.idMP = New System.Windows.Forms.DataGridViewTextBoxColumn()
        Me.MP_FR = New System.Windows.Forms.DataGridViewTextBoxColumn()
        Me.MP_NL = New System.Windows.Forms.DataGridViewTextBoxColumn()
        Me.Sel = New System.Windows.Forms.DataGridViewCheckBoxColumn()
        Me.Pourc = New System.Windows.Forms.DataGridViewTextBoxColumn()
        Me.Pourc_Display = New System.Windows.Forms.DataGridViewCheckBoxColumn()
        Me.pnTop.SuspendLayout()
        Me.pnBottom.SuspendLayout()
        Me.pnCenter.SuspendLayout()
        CType(Me.dgvIngre, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'pnTop
        '
        Me.pnTop.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(255, Byte), Integer), CType(CType(192, Byte), Integer))
        Me.pnTop.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.pnTop.Controls.Add(Me.chkPF)
        Me.pnTop.Dock = System.Windows.Forms.DockStyle.Top
        Me.pnTop.Location = New System.Drawing.Point(0, 0)
        Me.pnTop.Name = "pnTop"
        Me.pnTop.Size = New System.Drawing.Size(726, 50)
        Me.pnTop.TabIndex = 0
        '
        'chkPF
        '
        Me.chkPF.AutoSize = True
        Me.chkPF.Checked = True
        Me.chkPF.Location = New System.Drawing.Point(45, 14)
        Me.chkPF.Name = "chkPF"
        Me.chkPF.Size = New System.Drawing.Size(129, 17)
        Me.chkPF.TabIndex = 0
        Me.chkPF.TabStop = True
        Me.chkPF.Text = "Le produit sélectionné"
        Me.chkPF.UseVisualStyleBackColor = True
        '
        'pnBottom
        '
        Me.pnBottom.BackColor = System.Drawing.Color.FromArgb(CType(CType(192, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(255, Byte), Integer))
        Me.pnBottom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.pnBottom.Controls.Add(Me.cmdCrea_FT)
        Me.pnBottom.Controls.Add(Me.cmdNew_FT)
        Me.pnBottom.Controls.Add(Me.cmdLoad_Cells)
        Me.pnBottom.Dock = System.Windows.Forms.DockStyle.Bottom
        Me.pnBottom.Location = New System.Drawing.Point(0, 416)
        Me.pnBottom.Name = "pnBottom"
        Me.pnBottom.Size = New System.Drawing.Size(726, 42)
        Me.pnBottom.TabIndex = 1
        '
        'cmdCrea_FT
        '
        Me.cmdCrea_FT.BackColor = System.Drawing.Color.Yellow
        Me.cmdCrea_FT.Cursor = System.Windows.Forms.Cursors.Hand
        Me.cmdCrea_FT.Font = New System.Drawing.Font("Microsoft Sans Serif", 12.0!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmdCrea_FT.ForeColor = System.Drawing.Color.Black
        Me.cmdCrea_FT.Location = New System.Drawing.Point(28, 5)
        Me.cmdCrea_FT.Name = "cmdCrea_FT"
        Me.cmdCrea_FT.Size = New System.Drawing.Size(134, 32)
        Me.cmdCrea_FT.TabIndex = 82
        Me.cmdCrea_FT.Text = "Création FT"
        Me.cmdCrea_FT.UseVisualStyleBackColor = False
        '
        'cmdNew_FT
        '
        Me.cmdNew_FT.Cursor = System.Windows.Forms.Cursors.Hand
        Me.cmdNew_FT.Location = New System.Drawing.Point(545, 5)
        Me.cmdNew_FT.Name = "cmdNew_FT"
        Me.cmdNew_FT.Size = New System.Drawing.Size(161, 28)
        Me.cmdNew_FT.TabIndex = 1
        Me.cmdNew_FT.Text = "Nouvelle fiche technique"
        Me.cmdNew_FT.UseVisualStyleBackColor = True
        '
        'cmdLoad_Cells
        '
        Me.cmdLoad_Cells.Cursor = System.Windows.Forms.Cursors.Hand
        Me.cmdLoad_Cells.Location = New System.Drawing.Point(350, 5)
        Me.cmdLoad_Cells.Name = "cmdLoad_Cells"
        Me.cmdLoad_Cells.Size = New System.Drawing.Size(161, 28)
        Me.cmdLoad_Cells.TabIndex = 0
        Me.cmdLoad_Cells.Text = "Chargement des données AT"
        Me.cmdLoad_Cells.UseVisualStyleBackColor = True
        '
        'pnCenter
        '
        Me.pnCenter.BackColor = System.Drawing.Color.FromArgb(CType(CType(224, Byte), Integer), CType(CType(224, Byte), Integer), CType(CType(224, Byte), Integer))
        Me.pnCenter.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.pnCenter.Controls.Add(Me.dgvIngre)
        Me.pnCenter.Dock = System.Windows.Forms.DockStyle.Fill
        Me.pnCenter.Location = New System.Drawing.Point(0, 50)
        Me.pnCenter.Name = "pnCenter"
        Me.pnCenter.Size = New System.Drawing.Size(726, 366)
        Me.pnCenter.TabIndex = 2
        '
        'dgvIngre
        '
        Me.dgvIngre.AllowUserToAddRows = False
        Me.dgvIngre.AllowUserToDeleteRows = False
        Me.dgvIngre.AllowUserToResizeRows = False
        Me.dgvIngre.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize
        Me.dgvIngre.Columns.AddRange(New System.Windows.Forms.DataGridViewColumn() {Me.idMP, Me.MP_FR, Me.MP_NL, Me.Sel, Me.Pourc, Me.Pourc_Display})
        Me.dgvIngre.Location = New System.Drawing.Point(-1, -1)
        Me.dgvIngre.Name = "dgvIngre"
        Me.dgvIngre.Size = New System.Drawing.Size(721, 361)
        Me.dgvIngre.TabIndex = 1
        '
        'idMP
        '
        DataGridViewCellStyle1.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(224, Byte), Integer), CType(CType(192, Byte), Integer))
        Me.idMP.DefaultCellStyle = DataGridViewCellStyle1
        Me.idMP.HeaderText = "Code"
        Me.idMP.Name = "idMP"
        Me.idMP.ReadOnly = True
        '
        'MP_FR
        '
        DataGridViewCellStyle2.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(224, Byte), Integer), CType(CType(192, Byte), Integer))
        Me.MP_FR.DefaultCellStyle = DataGridViewCellStyle2
        Me.MP_FR.HeaderText = "MP FR"
        Me.MP_FR.Name = "MP_FR"
        Me.MP_FR.ReadOnly = True
        Me.MP_FR.Width = 200
        '
        'MP_NL
        '
        DataGridViewCellStyle3.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(224, Byte), Integer), CType(CType(192, Byte), Integer))
        Me.MP_NL.DefaultCellStyle = DataGridViewCellStyle3
        Me.MP_NL.HeaderText = "MP NL"
        Me.MP_NL.Name = "MP_NL"
        Me.MP_NL.ReadOnly = True
        Me.MP_NL.Width = 200
        '
        'Sel
        '
        Me.Sel.HeaderText = "Sel"
        Me.Sel.Name = "Sel"
        Me.Sel.Resizable = System.Windows.Forms.DataGridViewTriState.[True]
        Me.Sel.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic
        Me.Sel.Width = 50
        '
        'Pourc
        '
        DataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter
        DataGridViewCellStyle4.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(224, Byte), Integer), CType(CType(192, Byte), Integer))
        Me.Pourc.DefaultCellStyle = DataGridViewCellStyle4
        Me.Pourc.HeaderText = "%"
        Me.Pourc.Name = "Pourc"
        Me.Pourc.ReadOnly = True
        Me.Pourc.Width = 70
        '
        'Pourc_Display
        '
        Me.Pourc_Display.HeaderText = "Display %"
        Me.Pourc_Display.Name = "Pourc_Display"
        Me.Pourc_Display.Resizable = System.Windows.Forms.DataGridViewTriState.[True]
        Me.Pourc_Display.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic
        Me.Pourc_Display.Width = 50
        '
        'frmAT_ERP_FT
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(726, 458)
        Me.Controls.Add(Me.pnCenter)
        Me.Controls.Add(Me.pnBottom)
        Me.Controls.Add(Me.pnTop)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "frmAT_ERP_FT"
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen
        Me.Text = "Dossiers Fiches Techniques"
        Me.pnTop.ResumeLayout(False)
        Me.pnTop.PerformLayout()
        Me.pnBottom.ResumeLayout(False)
        Me.pnCenter.ResumeLayout(False)
        CType(Me.dgvIngre, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)

    End Sub
    Friend WithEvents pnTop As System.Windows.Forms.Panel
    Friend WithEvents pnBottom As System.Windows.Forms.Panel
    Friend WithEvents pnCenter As System.Windows.Forms.Panel
    Friend WithEvents chkPF As System.Windows.Forms.RadioButton
    Friend WithEvents cmdNew_FT As System.Windows.Forms.Button
    Friend WithEvents cmdLoad_Cells As System.Windows.Forms.Button
    Friend WithEvents dgvIngre As System.Windows.Forms.DataGridView
    Friend WithEvents cmdCrea_FT As System.Windows.Forms.Button
    Friend WithEvents idMP As System.Windows.Forms.DataGridViewTextBoxColumn
    Friend WithEvents MP_FR As System.Windows.Forms.DataGridViewTextBoxColumn
    Friend WithEvents MP_NL As System.Windows.Forms.DataGridViewTextBoxColumn
    Friend WithEvents Sel As System.Windows.Forms.DataGridViewCheckBoxColumn
    Friend WithEvents Pourc As System.Windows.Forms.DataGridViewTextBoxColumn
    Friend WithEvents Pourc_Display As System.Windows.Forms.DataGridViewCheckBoxColumn

End Class
