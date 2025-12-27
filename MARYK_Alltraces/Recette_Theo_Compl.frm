VERSION 5.00
Object = "{C30897B9-75AC-11D2-94E3-000000000000}#1.4#0"; "arbutton.ocx"
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "spr32x30.ocx"
Object = "{8DDE6232-1BB0-11D0-81C3-0080C7A2EF7D}#3.0#0"; "flp32a30.ocx"
Begin VB.Form frmRecette_Theo_Compl 
   BackColor       =   &H00FFC0C0&
   Caption         =   "Données complémentaires"
   ClientHeight    =   12525
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9465
   LinkTopic       =   "Form1"
   ScaleHeight     =   12525
   ScaleWidth      =   9465
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraAction_Ingre 
      BackColor       =   &H00C0E0FF&
      Caption         =   "FROID - Action Ingrédient "
      Height          =   2655
      Left            =   0
      TabIndex        =   33
      Top             =   6480
      Width           =   9375
      Begin FPSpread.vaSpread ssIngre 
         Height          =   2055
         Left            =   120
         TabIndex        =   34
         Top             =   360
         Width           =   9255
         _Version        =   196608
         _ExtentX        =   16325
         _ExtentY        =   3625
         _StockProps     =   64
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SpreadDesigner  =   "Recette_Theo_Compl.frx":0000
      End
   End
   Begin VB.Frame fraAction_Barq 
      BackColor       =   &H00C0E0FF&
      Caption         =   "Mise en barquette"
      Height          =   2655
      Left            =   0
      TabIndex        =   28
      Top             =   9240
      Width           =   9375
      Begin FPSpread.vaSpread ssIngre_Barq 
         Height          =   2055
         Left            =   120
         TabIndex        =   29
         Top             =   360
         Width           =   9255
         _Version        =   196608
         _ExtentX        =   16325
         _ExtentY        =   3625
         _StockProps     =   64
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SpreadDesigner  =   "Recette_Theo_Compl.frx":2CDC
      End
   End
   Begin VB.Frame fraIngre 
      BackColor       =   &H00C0E0FF&
      Caption         =   "Recette"
      Height          =   3975
      Left            =   0
      TabIndex        =   18
      Top             =   720
      Width           =   9375
      Begin LpLib.fpCombo fpCboPostTr 
         Bindings        =   "Recette_Theo_Compl.frx":59B8
         Height          =   315
         Left            =   1800
         TabIndex        =   22
         Top             =   720
         Width           =   1425
         _Version        =   196608
         _ExtentX        =   2514
         _ExtentY        =   556
         Text            =   "fpCboPostTr"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Enabled         =   -1  'True
         MousePointer    =   0
         Object.TabStop         =   0   'False
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         Text            =   "fpCboPostTr"
         Columns         =   2
         Sorted          =   0
         SelDrawFocusRect=   -1  'True
         ColumnSeparatorChar=   9
         ColumnSearch    =   -1
         ColumnWidthScale=   2
         RowHeight       =   -1
         WrapList        =   0   'False
         WrapWidth       =   0
         AutoSearch      =   2
         SearchMethod    =   0
         VirtualMode     =   0   'False
         VRowCount       =   0
         DataSync        =   1
         ThreeDInsideStyle=   1
         ThreeDInsideHighlightColor=   -2147483633
         ThreeDInsideShadowColor=   -2147483627
         ThreeDInsideWidth=   1
         ThreeDOutsideStyle=   1
         ThreeDOutsideHighlightColor=   -2147483628
         ThreeDOutsideShadowColor=   -2147483632
         ThreeDOutsideWidth=   1
         ThreeDFrameWidth=   0
         BorderStyle     =   0
         BorderColor     =   -2147483642
         BorderWidth     =   1
         ThreeDOnFocusInvert=   0   'False
         ThreeDFrameColor=   -2147483633
         Appearance      =   0
         BorderDropShadow=   0
         BorderDropShadowColor=   -2147483632
         BorderDropShadowWidth=   3
         ScrollHScale    =   2
         ScrollHInc      =   0
         ColsFrozen      =   0
         ScrollBarV      =   1
         NoIntegralHeight=   0   'False
         HighestPrecedence=   0
         AllowColResize  =   2
         AllowColDragDrop=   0
         ReadOnly        =   0   'False
         VScrollSpecial  =   0   'False
         VScrollSpecialType=   0
         EnableKeyEvents =   -1  'True
         EnableTopChangeEvent=   -1  'True
         DataAutoHeadings=   0   'False
         DataAutoSizeCols=   0
         SearchIgnoreCase=   -1  'True
         ScrollBarH      =   1
         DataFieldList   =   ""
         ColumnEdit      =   1
         ColumnBound     =   -1
         Style           =   0
         MaxDrop         =   8
         ListWidth       =   1200
         EditHeight      =   -1
         GrayAreaColor   =   -2147483633
         ListLeftOffset  =   0
         ComboGap        =   -2
         MaxEditLen      =   150
         VirtualPageSize =   0
         VirtualPagesAhead=   0
         ExtendCol       =   0
         ColumnLevels    =   1
         ListGrayAreaColor=   -2147483637
         GroupHeaderHeight=   -1
         GroupHeaderShow =   0   'False
         AllowGrpResize  =   0
         AllowGrpDragDrop=   0
         MergeAdjustView =   0   'False
         ColumnHeaderShow=   -1  'True
         ColumnHeaderHeight=   -1
         GrpsFrozen      =   0
         BorderGrayAreaColor=   -2147483637
         ExtendRow       =   0
         ListPosition    =   0
         ButtonThreeDAppearance=   0
         OLEDragMode     =   0
         OLEDropMode     =   0
         Redraw          =   -1  'True
         AutoSearchFill  =   -1  'True
         AutoSearchFillDelay=   3000
         EditMarginLeft  =   1
         EditMarginTop   =   1
         EditMarginRight =   0
         EditMarginBottom=   3
         ResizeRowToFont =   0   'False
         TextTipMultiLine=   0
         AutoMenu        =   -1  'True
         EditAlignH      =   0
         EditAlignV      =   0
         AllowAnimate    =   -1  'True
         ColDesigner     =   "Recette_Theo_Compl.frx":59D1
      End
      Begin VB.CheckBox chkCumul_Semaine 
         Height          =   255
         Left            =   1800
         TabIndex        =   31
         Top             =   360
         Width           =   180
      End
      Begin VB.TextBox txtIdPT 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4080
         TabIndex        =   25
         ToolTipText     =   "Durée machine en minutes"
         Top             =   720
         Width           =   375
      End
      Begin VB.TextBox txtUnite 
         Height          =   285
         Left            =   1800
         TabIndex        =   23
         ToolTipText     =   "Durée machine en minutes"
         Top             =   3480
         Width           =   1455
      End
      Begin VB.Data dataPostTr 
         Appearance      =   0  'Flat
         Caption         =   "dataPostTr"
         Connect         =   "Access"
         DatabaseName    =   "C:\Alltraces\Data\AT_97.mdb"
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   315
         Left            =   3240
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   2  'Snapshot
         RecordSource    =   "tblPosteTravail"
         Top             =   360
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.TextBox txtAction 
         Appearance      =   0  'Flat
         Height          =   2175
         Left            =   1800
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   20
         Top             =   1200
         Width           =   7095
      End
      Begin ARButtonCtrl.ARButton ARPosteTravail 
         Height          =   255
         Left            =   3360
         TabIndex        =   32
         ToolTipText     =   "Liste des jours de production"
         Top             =   720
         Width           =   255
         _ExtentX        =   450
         _ExtentY        =   450
         Caption         =   "ARPosteTravail"
         ForeColor       =   -2147483630
         BackColorOnMouse=   -2147483633
         BackColor       =   -2147483633
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Style           =   1
         BorderStyle     =   3
         Picture         =   "Recette_Theo_Compl.frx":5CCA
         PictureDown     =   "Recette_Theo_Compl.frx":601C
         PictureOn       =   "Recette_Theo_Compl.frx":636E
      End
      Begin VB.Label lvlExplic 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Double Click pour afficher les tableaux"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   5880
         TabIndex        =   36
         Top             =   840
         Width           =   3015
      End
      Begin VB.Label lblCumul_Semaine 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         Caption         =   "Cumul Semaine"
         Height          =   255
         Left            =   360
         TabIndex        =   30
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label lblUnite 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         Caption         =   "Unité"
         Height          =   255
         Left            =   840
         TabIndex        =   24
         Top             =   3480
         Width           =   855
      End
      Begin VB.Label lblTableau 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         Caption         =   "Jour Production"
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label lblDescr 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         Caption         =   "Action"
         Height          =   255
         Left            =   840
         TabIndex        =   19
         Top             =   1200
         Width           =   855
      End
   End
   Begin VB.Frame fraAjust 
      BackColor       =   &H00C0E0FF&
      Caption         =   "Ajustements - Correction"
      Height          =   1575
      Left            =   0
      TabIndex        =   6
      Top             =   4800
      Width           =   9495
      Begin VB.TextBox txtCorr 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   6600
         TabIndex        =   16
         ToolTipText     =   "Nombre de décimales pour les quantités"
         Top             =   840
         Width           =   495
      End
      Begin VB.TextBox txtAjust_En_Plus_V 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4320
         TabIndex        =   14
         ToolTipText     =   "Nombre de décimales pour les quantités"
         Top             =   1080
         Width           =   495
      End
      Begin VB.TextBox txtAjust_En_Plus_M 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2400
         TabIndex        =   13
         ToolTipText     =   "Nombre de décimales pour les quantités"
         Top             =   1080
         Width           =   495
      End
      Begin VB.TextBox txtAjust_Plat_Temoin_V 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4320
         TabIndex        =   11
         ToolTipText     =   "Nombre de décimales pour les quantités"
         Top             =   600
         Width           =   495
      End
      Begin VB.TextBox txtAjust_Plat_Temoin_M 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2400
         TabIndex        =   9
         ToolTipText     =   "Nombre de décimales pour les quantités"
         Top             =   600
         Width           =   495
      End
      Begin VB.Label lblCoeff2 
         BackColor       =   &H00C0E0FF&
         Caption         =   "%"
         Height          =   255
         Left            =   7320
         TabIndex        =   17
         Top             =   840
         Width           =   495
      End
      Begin VB.Label lblCorr 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         Caption         =   "Correction"
         Height          =   255
         Left            =   5040
         TabIndex        =   15
         Top             =   840
         Width           =   1335
      End
      Begin VB.Label lblAjust_En_Plus 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         Caption         =   "Ajust.En Plus"
         Height          =   255
         Left            =   840
         TabIndex        =   12
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label lblVendredi 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Vendredi"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   3960
         TabIndex        =   10
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label lblAjust_Plat_Temoin 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         Caption         =   "Ajust. Plat Témoin"
         Height          =   255
         Left            =   600
         TabIndex        =   8
         Top             =   600
         Width           =   1575
      End
      Begin VB.Label lblMercredi 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Mercredi"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2040
         TabIndex        =   7
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.Frame fraBottom 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      ForeColor       =   &H80000008&
      Height          =   720
      Left            =   0
      TabIndex        =   2
      Top             =   11760
      Width           =   9375
      Begin VB.CommandButton cmdIngre 
         Caption         =   "Ingrédients - FROID - TOTAL"
         Height          =   300
         Left            =   3000
         MouseIcon       =   "Recette_Theo_Compl.frx":66C0
         MousePointer    =   99  'Custom
         TabIndex        =   35
         Top             =   240
         Width           =   3855
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "Fermer"
         Height          =   300
         Left            =   7680
         MouseIcon       =   "Recette_Theo_Compl.frx":6812
         MousePointer    =   99  'Custom
         TabIndex        =   1
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "Sauver"
         Height          =   300
         Left            =   600
         MouseIcon       =   "Recette_Theo_Compl.frx":6964
         MousePointer    =   99  'Custom
         TabIndex        =   0
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.Frame fraTop 
      BackColor       =   &H00FFC0C0&
      Height          =   615
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   9495
      Begin VB.Label lblPF 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "lblPF"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1320
         TabIndex        =   27
         Top             =   240
         Width           =   4095
      End
      Begin VB.Label lblPF0 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFC0C0&
         Caption         =   "Recette"
         Height          =   255
         Left            =   120
         TabIndex        =   26
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lblIdRecette 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "lblIdRecette"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6960
         TabIndex        =   5
         Top             =   240
         Width           =   2055
      End
      Begin VB.Label lblIdRecette0 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFC0C0&
         Caption         =   "Code Recette"
         Height          =   255
         Left            =   5760
         TabIndex        =   4
         Top             =   240
         Width           =   1095
      End
   End
End
Attribute VB_Name = "frmRecette_Theo_Compl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ynModif As Boolean

Private Sub Form_Load()
On Error GoTo Form_Load_Err

    Dim strSql$, strPosteTravail$
    Dim lngIdPT As Long
    
    Dim rsRecette As Recordset, rsPosteTravail As Recordset
    
    gstrFormPrevious = "frmRecette_Theo_Compl"

    dataPostTr.DatabaseName = gstrDBName
        
    strSql = "select * from tblPosteTravail order by idPT"      'PosteTravail
    Set grsDAO3_6 = gdb.OpenRecordset(strSql, dbOpenSnapshot)
    Set dataPostTr.Recordset = grsDAO3_6
    
    lblPF.Caption = frmRecette_Theo.fpCboPF.Text
    lblIdRecette.Caption = frmRecette_Theo.txtIdRecette.Text
    
    strSql = "select * from tblRecette where idRecette='" & lblIdRecette.Caption & "'"
    'pLoggS 4, strSql
    Set rsRecette = gdb.OpenRecordset(strSql, dbOpenSnapshot)
    If rsRecette.EOF Then
        MsgBox "Recette pas trouvée !", vbCritical, "Erreur"
        rsRecette.Close
        Exit Sub
    End If
    
    txtAjust_Plat_Temoin_M.Text = rsRecette!Ajust_Plat_Temoin_M
    txtAjust_En_Plus_M.Text = rsRecette!Ajust_En_Plus_M
    txtAjust_Plat_Temoin_V.Text = rsRecette!Ajust_Plat_Temoin_V
    txtAjust_En_Plus_V.Text = rsRecette!Ajust_En_Plus_V
    chkCumul_Semaine.Value = IIf(rsRecette!Cumul_Semaine, 1, 0)
    txtCorr.Text = rsRecette!Correction
    txtAction.Text = IIf(IsNull(rsRecette!Action), "", rsRecette!Action)
    txtUnite.Text = IIf(IsNull(rsRecette!Unite), "", rsRecette!Unite)
    
    lngIdPT = IIf(IsNull(rsRecette!idPt), 0, rsRecette!idPt)
    strSql = "select * from tblPosteTravail where idPt=" & lngIdPT
    Set rsPosteTravail = gdb.OpenRecordset(strSql)
    If rsPosteTravail.EOF Then
        txtIdPT.Text = ""
        fpCboPostTr.Text = ""
    Else
        txtIdPT.Text = lngIdPT
        fpCboPostTr.Text = rsPosteTravail!PosteTravail
    End If
    rsPosteTravail.Close
       
    rsRecette.Close
    
    txtIdPT.Visible = False
    
    pLoad_Ingre
    pLoad_Ingre_Barq
    
    ynModif = False
   
'    strSql = "select * from tblRecette_Opel where idRecette='" & lblIdRecette.Caption & "' and Seq='1'"
'    pLoggS 4, strSql
'    Set rsRecette_OpEl = gdb.OpenRecordset(strSql, dbOpenSnapshot)
'    If rsRecette_OpEl.EOF Then
'        txtDescr.Text = ""
'        lngIdPt = 0
'        txtIdPT.Text = ""
'        fpCboPostTr.Text = ""
'        txtUnite.Text = ""
'    Else
'        txtDescr.Text = rsRecette_OpEl!Descr
'        lngIdPt = rsRecette_OpEl!idPt
'        txtUnite.Text = rsRecette_OpEl!Unite
'
'        strSql = "select * from tblPosteTravail where idPt=" & lngIdPt
'       Set rsPosteTravail = gdb.OpenRecordset(strSql)
'        If rsPosteTravail.EOF Then
'            txtIdPT.Text = ""
'            fpCboPostTr.Text = ""
'        Else
'            txtIdPT.Text = lngIdPt
'            fpCboPostTr.Text = rsPosteTravail!PosteTravail
'        End If
'        rsPosteTravail.Close
'
'        'txtIdPT.Text = IIf(Len(fpCboPostTr.ColList(0, fpCboPostTr.ListIndex)) = 0, 0, fpCboPostTr.ColList(0, fpCboPostTr.ListIndex))
'        pLoad_Ingre
'
'    End If
'    rsRecette_OpEl.Close
  

    Exit Sub

Form_Load_Err:
    pLoggW err
    Exit Sub
    Resume Next

End Sub

Private Sub Form_Unload(Cancel As Integer)
    If ynModif Then
        ret = fMsg(0, 3, "", "", "", 1)   'Voulez-vous sauver les modifications?
        If ret = vbCancel Then
            Cancel = True
            Exit Sub
        ElseIf ret = vbYes Then
            cmdSave_Click
        End If
    End If
End Sub

Private Sub fpCboPostTr_Change()
    ynModif = True
End Sub

Private Sub fpCboPostTr_Click()
    txtIdPT.Text = fpCboPostTr.ColList(0, fpCboPostTr.ListIndex)
End Sub

Private Sub cmdSave_Click()
On Error GoTo cmdSave_Click_Err
    
    Dim strSql$, strAction$, strAction_Barq$, strIdMP$
    Dim intPosteTr%, intRow%

    If Len(txtIdPT.Text) = 0 Then
        MsgBox "Sélectionnez un Jour de Production !", vbCritical, "Erreur"
        fpCboPostTr.SetFocus
        Exit Sub
    End If
    
    strAction = txtAction.Text
    strAction = Replace(strAction, "'", "''")
    
    intPosteTr = IIf(Len(txtIdPT.Text) = 0, 0, txtIdPT.Text)
    strUnite = txtUnite.Text
    
    strSql = "update tblRecette Set Ajust_Plat_Temoin_M='" & txtAjust_Plat_Temoin_M.Text & "', Ajust_Plat_Temoin_V='" & txtAjust_Plat_Temoin_V.Text & "', Ajust_En_Plus_M='" & txtAjust_En_Plus_M.Text & "', Ajust_En_Plus_V='" & txtAjust_En_Plus_V.Text
    strSql = strSql & "', Cumul_Semaine='" & IIf(chkCumul_Semaine.Value, 1, 0) & "', Correction='" & txtCorr.Text & "', idPt=" & txtIdPT.Text & ", Action='" & strAction & "', Unite='" & txtUnite.Text & "'"
    strSql = strSql & " Where idRecette = '" & lblIdRecette.Caption & "'"
    gdb.Execute strSql, dbFailOnError
            
    For intRow = 1 To ssIngre.MaxRows
        ssIngre.Row = intRow
        ssIngre.Col = 2
        strAction = ssIngre.Text
        strAction = Replace(strAction, "'", "''")
    
        ssIngre.Col = 3
        strIdMP = ssIngre.Text
        
        strSql = "update tblRecette_MP set Action='" & strAction & "' Where idRecette = '" & lblIdRecette.Caption & "' and idMP='" & strIdMP & "'"
        gdb.Execute strSql, dbFailOnError
    Next intRow
       
    For intRow = 1 To ssIngre_Barq.MaxRows
        ssIngre_Barq.Row = intRow
        ssIngre_Barq.Col = 2
        strAction_Barq = ssIngre_Barq.Text
        strAction_Barq = Replace(strAction_Barq, "'", "''")
    
        ssIngre_Barq.Col = 3
        strIdMP = ssIngre_Barq.Text
        
        strSql = "update tblRecette_MP set Action_Barq='" & strAction_Barq & "' Where idRecette = '" & lblIdRecette.Caption & "' and idMP='" & strIdMP & "'"
        gdb.Execute strSql, dbFailOnError
    Next intRow
       
    ynModif = False
    
    MsgBox "Données sauvées avec succès"

    Unload Me
    Exit Sub

cmdSave_Click_Err:
    pLoggW err
    Exit Sub
    Resume Next

End Sub

Private Sub ssIngre_Barq_Change(ByVal Col As Long, ByVal Row As Long)
    ynModif = True
End Sub

Private Sub ssIngre_Change(ByVal Col As Long, ByVal Row As Long)
    ynModif = True
End Sub

Private Sub txtAjust_Plat_Temoin_M_GotFocus()
    txtAjust_Plat_Temoin_M.SelStart = 0
    txtAjust_Plat_Temoin_M.SelLength = 999
End Sub

Private Sub txtAjust_Plat_Temoin_M_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case 48 To 57   '0 à 9
    Case 3, 8, 9, 13, 22 'copy/backspace/tab/enter/paste
    Case Else
        KeyAscii = 0
        Exit Sub
    End Select
End Sub

Private Sub txtAjust_En_Plus_M_GotFocus()
    txtAjust_En_Plus_M.SelStart = 0
    txtAjust_En_Plus_M.SelLength = 999
End Sub

Private Sub txtAjust_En_Plus_M_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case 48 To 57   '0 à 9
    Case 3, 8, 9, 13, 22 'copy/backspace/tab/enter/paste
    Case Else
        KeyAscii = 0
        Exit Sub
    End Select
End Sub

Private Sub txtAjust_Plat_Temoin_M_Change()
    ynModif = True
End Sub

Private Sub txtAjust_En_Plus_M_Change()
    ynModif = True
End Sub

Private Sub txtAjust_Plat_Temoin_V_GotFocus()
    txtAjust_Plat_Temoin_V.SelStart = 0
    txtAjust_Plat_Temoin_V.SelLength = 999
End Sub

Private Sub txtAjust_Plat_Temoin_V_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case 48 To 57   '0 à 9
    Case 3, 8, 9, 13, 22 'copy/backspace/tab/enter/paste
    Case Else
        KeyAscii = 0
        Exit Sub
    End Select
End Sub

Private Sub txtAjust_En_Plus_V_GotFocus()
    txtAjust_En_Plus_V.SelStart = 0
    txtAjust_En_Plus_V.SelLength = 999
End Sub

Private Sub txtAjust_En_Plus_V_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case 48 To 57   '0 à 9
    Case 3, 8, 9, 13, 22 'copy/backspace/tab/enter/paste
    Case Else
        KeyAscii = 0
        Exit Sub
    End Select
End Sub

Private Sub txtAjust_Plat_Temoin_V_Change()
    ynModif = True
End Sub

Private Sub txtAjust_En_Plus_V_Change()
    ynModif = True
End Sub

Private Sub chkCumul_Semaine_Click()
    ynModif = True
End Sub

Private Sub txtCorr_Change()
    ynModif = True
End Sub

Private Sub txtCorr_GotFocus()
    txtCorr.SelStart = 0
    txtCorr.SelLength = 999
End Sub

Private Sub txtCorr_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case 48 To 57   '0 à 9
    Case 3, 8, 9, 13, 22, 43, 44, 45 'copy/backspace/tab/enter/paste/+/,/-
    Case 46 '.
        KeyAscii = 44
    Case Else
        KeyAscii = 0
        Exit Sub
    End Select
End Sub

Private Sub txtAction_Change()
    ynModif = True
End Sub

Private Sub txtUnite_Change()
    ynModif = True
End Sub

'HL-19/01/25 - La gestion des données pour MARYK se fait maintenant dans frmRecette_Theo_Compl
Private Sub txtAction_DblClick()
    CallByName frmRecette_Theo_Action, "ZOrder", VbMethod, 0      'Mettre form en 1r plan
    frmRecette_Theo_Action.Show 1
End Sub

Private Sub pLoad_Ingre()
On Error GoTo pLoad_Ingre_Err

    Dim strSql$, strIdMP$, strMP$, strTyp$
    Dim intRow%
    
    Dim rsRecette_MP As Recordset
    
    ssIngre.MaxCols = 3
    
    ssIngre.ColWidth(1) = 15
    ssIngre.ColWidth(2) = 40
    ssIngre.ColWidth(3) = 15
    
    ssIngre.NoBeep = True
    
    ssIngre.Row = -1
    ssIngre.Col = 1     'MP
    ssIngre.Protect = True
    ssIngre.Lock = True
    ssIngre.BackColor = RGB(255, 255, 192)    'yellow

    ssIngre.Row = -1
    ssIngre.Col = 3     'idMP
    ssIngre.Protect = True
    ssIngre.Lock = True
    ssIngre.BackColor = RGB(255, 255, 192)    'yellow
    
    ssIngre.Row = 0
    ssIngre.Col = 1
    ssIngre.Text = "Ingrédient"
    
    ssIngre.Col = 2
    ssIngre.Text = "Action"
    
    ssIngre.Col = 3
    ssIngre.Text = "Code"
         
    intRow = 0
    strSql = "select * from tblRecette_MP where idRecette='" & lblIdRecette.Caption & "' order by Seq"
    Set rsRecette_MP = gdb.OpenRecordset(strSql, dbOpenSnapshot)
    Do While Not rsRecette_MP.EOF
        intRow = intRow + 1
        ssIngre.Row = intRow
        
        strIdMP = rsRecette_MP!idMP
        
        strTyp = rsRecette_MP!Typ
        If strTyp = "MP" Then
            strMP = fGetMP("ANY", CLng(strIdMP), False)
        Else        'PF
            strMP = fGet_PF_Libel(strIdMP)
        End If
        
        ssIngre.Col = 1
        ssIngre.Text = strMP
        
        ssIngre.Col = 2
        ssIngre.Text = IIf(IsNull(rsRecette_MP!Action), "", rsRecette_MP!Action)
        
        ssIngre.Col = 3
        ssIngre.Text = strIdMP
        
        rsRecette_MP.MoveNext
    Loop
    rsRecette_MP.Close

    ssIngre.MaxRows = intRow
    
    Exit Sub

pLoad_Ingre_Err:
    pLoggW err
    Exit Sub
    Resume Next

End Sub

Private Sub pLoad_Ingre_Barq()
On Error GoTo pLoad_Ingre_Err

    Dim strSql$, strIdMP$, strMP$, strTyp$
    Dim intRow%
    
    Dim rsRecette_MP As Recordset
    
    ssIngre_Barq.MaxCols = 3
    
    ssIngre_Barq.ColWidth(1) = 15
    ssIngre_Barq.ColWidth(2) = 40
    ssIngre_Barq.ColWidth(3) = 15
    
    ssIngre_Barq.NoBeep = True
    
    ssIngre_Barq.Row = -1
    ssIngre_Barq.Col = 1     'MP
    ssIngre.Protect = True
    ssIngre_Barq.Lock = True
    ssIngre_Barq.BackColor = RGB(255, 255, 192)    'yellow

    ssIngre_Barq.Row = -1
    ssIngre_Barq.Col = 3     'idMP
    ssIngre_Barq.Protect = True
    ssIngre_Barq.Lock = True
    ssIngre_Barq.BackColor = RGB(255, 255, 192)    'yellow
    
    ssIngre_Barq.Row = 0
    ssIngre_Barq.Col = 1
    ssIngre_Barq.Text = "Ingrédient"
    
    ssIngre_Barq.Col = 2
    ssIngre_Barq.Text = "Action"
    
    ssIngre_Barq.Col = 3
    ssIngre_Barq.Text = "Code"
         
    intRow = 0
    strSql = "select * from tblRecette_MP where idRecette='" & lblIdRecette.Caption & "' order by Seq"
    Set rsRecette_MP = gdb.OpenRecordset(strSql, dbOpenSnapshot)
    Do While Not rsRecette_MP.EOF
        intRow = intRow + 1
        ssIngre_Barq.Row = intRow
        
        strIdMP = rsRecette_MP!idMP
        
        strTyp = rsRecette_MP!Typ
        If strTyp = "MP" Then
            strMP = fGetMP("ANY", CLng(strIdMP), False)
        Else        'PF
            strMP = fGet_PF_Libel(strIdMP)
        End If
        
        ssIngre_Barq.Col = 1
        ssIngre_Barq.Text = strMP
        
        ssIngre_Barq.Col = 2
        ssIngre_Barq.Text = IIf(IsNull(rsRecette_MP!Action_Barq), "", rsRecette_MP!Action_Barq)
        
        ssIngre_Barq.Col = 3
        ssIngre_Barq.Text = strIdMP
        
        rsRecette_MP.MoveNext
    Loop
    rsRecette_MP.Close

    ssIngre_Barq.MaxRows = intRow
    
    Exit Sub

pLoad_Ingre_Err:
    pLoggW err
    Exit Sub
    Resume Next

End Sub

Private Sub ARPosteTravail_Click()
    If Not fVerif_Acces("frmPosteTravail") Then
        Exit Sub
    End If

    gynSelect = True
    CallByName frmPosteTravail, "ZOrder", VbMethod, 0      'Mettre form en 1r plan
    frmPosteTravail.Show 1
End Sub

Private Sub cmdIngre_Click()
    CallByName frmRecette_Theo_Compl_Ingre, "ZOrder", VbMethod, 0      'Mettre form en 1r plan
    frmRecette_Theo_Compl_Ingre.Show 1
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub



