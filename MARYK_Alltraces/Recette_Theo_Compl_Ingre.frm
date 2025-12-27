VERSION 5.00
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "spr32x30.ocx"
Begin VB.Form frmRecette_Theo_Compl_Ingre 
   Caption         =   "Liste des ingrédients - FROID - TOTAL"
   ClientHeight    =   5235
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   14160
   LinkTopic       =   "Form1"
   ScaleHeight     =   5235
   ScaleWidth      =   14160
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraBottom 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      ForeColor       =   &H80000008&
      Height          =   720
      Left            =   0
      TabIndex        =   1
      Top             =   4440
      Width           =   14055
      Begin VB.CommandButton cmdClose 
         Caption         =   "Fermer"
         Height          =   300
         Left            =   11760
         MouseIcon       =   "Recette_Theo_Compl_Ingre.frx":0000
         MousePointer    =   99  'Custom
         TabIndex        =   2
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lblMsg2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Sauvetage automatique"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   7560
         TabIndex        =   4
         Top             =   240
         Width           =   3135
      End
      Begin VB.Label lblMsg 
         Caption         =   "lblMsg"
         Height          =   375
         Left            =   840
         TabIndex        =   3
         Top             =   240
         Width           =   2895
      End
   End
   Begin VB.Data dataCatMP_Prod 
      Appearance      =   0  'Flat
      Caption         =   "dataCatMP_Prod"
      Connect         =   "Access"
      DatabaseName    =   "C:\Alltraces\Data\AT_MP_97.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   315
      Left            =   0
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   2  'Snapshot
      RecordSource    =   "qryCatMP_Prod"
      Top             =   3960
      Width           =   14055
   End
   Begin FPSpread.vaSpread ssCatMP_Prod 
      Bindings        =   "Recette_Theo_Compl_Ingre.frx":0152
      Height          =   3975
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14055
      _Version        =   196608
      _ExtentX        =   24791
      _ExtentY        =   7011
      _StockProps     =   64
      DAutoSave       =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   4
      MaxRows         =   20
      SpreadDesigner  =   "Recette_Theo_Compl_Ingre.frx":016F
   End
End
Attribute VB_Name = "frmRecette_Theo_Compl_Ingre"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim strSqlLoadCatMP_Prod$, strOrderByCatMP_Prod$
Dim aynSortMP(20) As Boolean

Private Sub Form_Load()
On Error GoTo Form_Load_Err

    Dim strSql$

    dataCatMP_Prod.DatabaseName = gstrDBName

    strSqlLoadCatMP_Prod = "SELECT * From qryCatMP_Prod"
    strOrderByCatMP_Prod = " order by MP"
    
    strSql = strSqlLoadCatMP_Prod & strOrderByCatMP_Prod
    pLoggS 4, strSql
    Set grsDAO3_6 = gdb.OpenRecordset(strSql, dbOpenSnapshot)
    Set dataCatMP_Prod.Recordset = grsDAO3_6

    pLoad_CatMP_Prod
    
    For i = 1 To 20
        aynSortMP(i) = True
    Next i
    
    'ssCatMP_Prod.Row = 0
    'ssCatMP_Prod.Col = -1
    'ssCatMP_Prod.BackColor = RGB(255, 0, 0) '&HFFC0C0       'blue light
    'ssCatMP_Prod.Protect = True
    'ssCatMP_Prod.Lock = True

    intColSortMP = 1
    'ssCatMP_Prod.Row = -1
    'ssCatMP_Prod.Col = intColSortMP
    'ssCatMP_Prod.BackColor = glngColorSortCol
    
    lblMsg.Visible = False
    
    Exit Sub
    
Form_Load_Err:
    pLoggW err
    Exit Sub
    Resume Next
    
End Sub

Private Sub dataCatMP_Prod_Reposition()
On Error GoTo dataCatMP_Prod_Reposition_Err
    Dim intTotalFiche%
    
    pLoggS 2, "dataCatMP_Prod_Reposition"
    intTotalFiche = dataCatMP_Prod.Recordset.RecordCount
    If intTotalFiche = 0 Then
        dataCatMP_Prod.Caption = "Record : 0/0"
    Else
        dataCatMP_Prod.Caption = "Record : " & dataCatMP_Prod.Recordset.AbsolutePosition + 1 & " / " & intTotalFiche
    End If
        
    Exit Sub

dataCatMP_Prod_Reposition_Err:
    pLoggW err
    Exit Sub
    Resume Next

End Sub

Private Sub pLoad_CatMP_Prod()
On Error GoTo pLoad_CatMP_Prod_Err

    Dim intRow%
    
    Dim rsCatalogueMP As Recordset
    
    ssCatMP_Prod.MaxCols = 4
    
    ssCatMP_Prod.ColWidth(1) = 20
    ssCatMP_Prod.ColWidth(2) = 10
    ssCatMP_Prod.ColWidth(3) = 40
    ssCatMP_Prod.ColWidth(4) = 40
    
    ssCatMP_Prod.NoBeep = True
    
    ssCatMP_Prod.Row = 0
    ssCatMP_Prod.Col = 1
    ssCatMP_Prod.Text = "Article"
    
    ssCatMP_Prod.Col = 2
    ssCatMP_Prod.Text = "Code"
    
    ssCatMP_Prod.Col = 3
    ssCatMP_Prod.Text = "Production Action"
         
    ssCatMP_Prod.Col = 4
    ssCatMP_Prod.Text = "Production Recette"
             
    Exit Sub

pLoad_CatMP_Prod_Err:
    pLoggW err
    Exit Sub
    Resume Next

End Sub

Private Sub ssCatMP_Prod_Click(ByVal Col As Long, ByVal Row As Long)
On Error GoTo ssCatMP_Prod_Click_Err
    Dim strColName$, strSql$

    pLoggS 2, "ssCatMP_Prod_Click_Err"
    If Row = 0 And Col > 0 Then
        ssCatMP_Prod.Col = Col
        strColName = ssCatMP_Prod.DataField
        aynSortMP(Col) = Not aynSortMP(Col)
        
        strOrderByCatMP_Prod = " order by " & strColName & " " & IIf(aynSortMP(Col), "ASC", "DESC")
        strSql = strSqlLoadCatMP_Prod & strOrderByCatMP_Prod
        pLoggS 4, strSql
        Set grsDAO3_6 = gdb.OpenRecordset(strSql, dbOpenSnapshot)
        Set dataCatMP_Prod.Recordset = grsDAO3_6
    
    'old column
        ssCatMP_Prod.Row = -1
        ssCatMP_Prod.Col = intColSortMP
        ssCatMP_Prod.BackColor = RGB(255, 255, 255)
    ' new column
        ssCatMP_Prod.BlockMode = False
        ssCatMP_Prod.Row = -1
        ssCatMP_Prod.Col = Col
        ssCatMP_Prod.BackColor = glngColorSortCol
        intColSortMP = Col
        
        ssCatMP_Prod.ColWidth(1) = 20
        ssCatMP_Prod.ColWidth(2) = 10
        ssCatMP_Prod.ColWidth(3) = 40
        ssCatMP_Prod.ColWidth(4) = 40
        
        Exit Sub
    End If

    Exit Sub
    
ssCatMP_Prod_Click_Err:
    pLoggW err
    Exit Sub
    Resume Next

End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub ssCatMP_Prod_LeaveCell(ByVal Col As Long, ByVal Row As Long, ByVal NewCol As Long, ByVal NewRow As Long, Cancel As Boolean)
On Error GoTo ssCatMP_Prod_LeaveCell_Err
    Dim strProduction_Action$, strProduction_Recette$
    Dim lngIdMP As Long

    ssCatMP_Prod.Row = Row
    ssCatMP_Prod.Col = Col
    If Col > 2 Then
        'lblMsg.Caption = ssCatMP_Prod.Text
        
        ssCatMP_Prod.Col = 2
        lngIdMP = ssCatMP_Prod.Text
        
        ssCatMP_Prod.Col = 3
        strProduction_Action = Replace(ssCatMP_Prod.Text, "'", "''")
        
        ssCatMP_Prod.Col = 4
        strProduction_Recette = Replace(ssCatMP_Prod.Text, "'", "''")
        
        strSql = "update tblCatalogueMP set Production_Action='" & strProduction_Action & "', Production_Recette='" & strProduction_Recette & "' where idMP=" & lngIdMP
        gdb.Execute strSql, dbFailOnError
                
    End If

    Exit Sub
    
ssCatMP_Prod_LeaveCell_Err:
    pLoggW err
    Exit Sub
    Resume Next
    
End Sub
