'Gestion des dossiers FT (Fiches Techniques)

Option Explicit On
Imports VB = Microsoft.VisualBasic
Imports System.IO

Imports Microsoft.Office.Interop

Imports Microsoft.Office.Interop.Word
Imports Microsoft.Office.Interop.Word.WdBorderType
Imports Microsoft.Office.Interop.Word.WdLineStyle
Imports Microsoft.Office.Interop.Word.WdGoToItem

Public Class frmAT_ERP_FT

    Dim fstrWin_UserName As String
    Dim fynIdMP_Numeric As Boolean

    Private Sub frmAT_ERP_FT_Shown(sender As Object, e As EventArgs) Handles Me.Shown
        On Error GoTo frmAT_ERP_FT_Shown_Err

        Dim strParam, strW1, strW2, strIdMP, strFile As String
        Dim astrParam() As String
        Dim astrIdMP(100) As String
        Dim adblQuantitePerte(100) As Double
        Dim iastrIdMP, intRow As Short
        Dim dblPoids_Tot_Rec, dblPourc As Double
        Dim ynIdMP_Exist As Boolean

        Dim rsWork_Ingre_Expand As ADODB.Recordset

        strParam = VB.Command()
        'MsgBox("strParam=" & strParam)

        astrParam = Split(strParam, "#")

        gstrLang = astrParam(0)
        gstrLocal_Path = astrParam(1)
        gstrNetwork_Path = astrParam(2)
        gstrRtfPath = gstrNetwork_Path & "FicheTech\"
        gstrIdPF = astrParam(3)     'Recette
        'HL-29/01/25 - Ajout SeqCond
        glngSeqCond = astrParam(4)

        gstrNS_Classe = astrParam(5)    'A,B,C,D ou E

        'HL-29/07/24 - Pour FSF ajout dernier param ("FSF") - utilisé dans fGet_MP (variable idMP)
        'MsgBox(astrParam.Count)
        'If astrParam.Count = 7 Then
        '    gstrCompany_Short = astrParam(5)     'FSF
        'Else
        '    gstrCompany_Short = ""
        'End If
        gstrCompany_Short = astrParam(6)
        'idMP numérique pour tous sauf FSF
        fynIdMP_Numeric = IIf(gstrCompany_Short = "FSF", False, True)

        gstrLocal_Path = "c:\Alltraces\"

        gstrDBName = gstrLocal_Path & "Data\Alltraces_local.mdb"

        gcnnADODB = New ADODB.Connection

        '32 bit uniquement
        'gcnnADODB.Open("Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & gstrDBName & ";Jet OLEDB:Database Password=AT06")
        '32 et 64 bit - https://www.connectionstrings.com/access/
        gcnnADODB.Open("Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & gstrDBName & ";Jet OLEDB:Database Password=AT06")

        'HL-05/06/24
        strFile = gstrNetwork_Path & "Data\CLOUD.txt"
        'MsgBox("strFile=" & strFile)
        If File.Exists(strFile) Then    'CLOUD
            fstrWin_UserName = Environ("Username")
        Else
            'MsgBox("Not Found")
            fstrWin_UserName = ""
        End If

        'cmdLoad_Cells_Click(Nothing, Nothing)

        'Recherche Ingre
        gstrSql = "select * from tblWork_Ingre_Expand Where Typ='MP' order by QuantitePerte desc"
        rsWork_Ingre_Expand = New ADODB.Recordset
        rsWork_Ingre_Expand.Open(gstrSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)

        iastrIdMP = -1
        Do While Not rsWork_Ingre_Expand.EOF

            'strMP_FR = rsWork_Ingre_Expand("MP").Value
            strIdMP = rsWork_Ingre_Expand("idMP").Value

            ynIdMP_Exist = False
            For i = 0 To iastrIdMP    'Bypass doubles idMP
                If astrIdMP(i) = strIdMP Then
                    ynIdMP_Exist = True
                    Exit For
                End If
            Next

            If ynIdMP_Exist Then
                adblQuantitePerte(iastrIdMP) += rsWork_Ingre_Expand("QuantitePerte").Value
            Else
                iastrIdMP += 1
                astrIdMP(iastrIdMP) = rsWork_Ingre_Expand("idMP").Value
                adblQuantitePerte(iastrIdMP) = rsWork_Ingre_Expand("QuantitePerte").Value
            End If

            rsWork_Ingre_Expand.MoveNext()
        Loop
        rsWork_Ingre_Expand.Close()

        'Calcul Poids Total Recette
        dblPoids_Tot_Rec = 0
        gstrSql = "select * from tblWork_Ingre_Expand where Typ='MP'"
        rsWork_Ingre_Expand = New ADODB.Recordset
        rsWork_Ingre_Expand.Open(gstrSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)
        Do While Not rsWork_Ingre_Expand.EOF
            dblPoids_Tot_Rec += rsWork_Ingre_Expand("QuantitePerte").Value

            rsWork_Ingre_Expand.MoveNext()
        Loop
        rsWork_Ingre_Expand.Close()

        ''Calcul % MP
        'For i = 0 To iastrIdMP
        '    intRow = dgvIngre.Rows.Add
        '    dgvIngre.Rows(intRow).Cells("MP").Value = fGet_MP(astrIdMP(i), "FR")
        '    dgvIngre.Rows(intRow).Cells("Sel").Value = True
        'Next i

        'Display Ingre
        For i = 0 To iastrIdMP
            intRow = dgvIngre.Rows.Add
            dgvIngre.Rows(intRow).Cells("idMP").Value = astrIdMP(i)
            dgvIngre.Rows(intRow).Cells("MP_FR").Value = fGet_MP(astrIdMP(i), "FR")
            dgvIngre.Rows(intRow).Cells("MP_NL").Value = fGet_MP(astrIdMP(i), "NL")
            dgvIngre.Rows(intRow).Cells("Sel").Value = True

            dblPourc = Math.Round(adblQuantitePerte(i) * 100 / dblPoids_Tot_Rec, 2)
            dgvIngre.Rows(intRow).Cells("Pourc").Value = dblPourc
        Next i

        Exit Sub

frmAT_ERP_FT_Shown_Err:
        MsgBox(Me.Name & " - frmAT_ERP_FT_Shown - Err=" & Err.Number & " - " & Err.Description, True)
        Exit Sub
        Resume Next

    End Sub

    Private Sub cmdCrea_FT_Click(sender As Object, e As EventArgs) Handles cmdCrea_FT.Click
        On Error GoTo cmdCrea_FT_Click_Err

        Dim strFT_Local_DOCX, strFT_Local_PDF, strNewFile_DOCX, strNewFile_FT As String
        Dim strTemplate_FT_Network, strDir, strRec As String
        Dim strPF_FR, strPF_NL, strBarcode_1, strPoids_Net_Gr, strMP_FR, strMP_NL, strIngre_FR, strIngre_NL, strValNut, strCond As String
        Dim strPath_Img, strOpel, strIdMP, strText, strAll, strFile As String
        Dim write As IO.StreamWriter

        'Dim astrMP_FR(100) As String
        'Dim astrMP_NL(100) As String
        Dim astrIdMP(100) As String

        Dim intDLC_J, iastrIdMP As Short
        Dim dblPoids_Net As Double
        Dim ynGetObjectOK, ynWrdOpen, ynIdMP_Exist As Boolean

        Dim objWord As Microsoft.Office.Interop.Word.Application
        Dim docWord As Word.Document
        Dim selWord As Word.Selection
        Dim rgTable As Microsoft.Office.Interop.Word.Table

        Dim rsCataloguePF, rsCataloguePF_Descr, rsCatPF_Cond, rsCatPF_Cond_Client, rsRecette_Opel As ADODB.Recordset
        Dim rsWork_Ingre_Expand, rsWork_AllergenePF, rsWork_ValNut_PF As ADODB.Recordset

        System.Windows.Forms.Cursor.Current = System.Windows.Forms.Cursors.WaitCursor

        'MsgBox("cmdCrea_FT_Click-1")
        pKill_WinWord()
        pKill_Acrobat()

        ynGetObjectOK = True

        objWord = GetObject(, "Word.Application") '-- ouvrir une session Word
        If Not ynGetObjectOK Then
            objWord = CreateObject("Word.Application")
        End If

        strTemplate_FT_Network = gstrNetwork_Path & "Template\Template_AT_ERP_FT.docx"
        'MsgBox("strTemplate_FT_Network=" & strTemplate_FT_Network)

        'HL-05/06/24
        'strFT_Local = "c:\Temp\AT_ERP_FT_" & gstrIdPF & ".docx"
        If Len(fstrWin_UserName) = 0 Then
            strFT_Local_DOCX = "c:\Temp\AT_ERP_FT_" & gstrIdPF & ".docx"
        Else        'CLOUD
            strFT_Local_DOCX = "c:\Temp_" & fstrWin_UserName & "\AT_ERP_FT_" & gstrIdPF & ".docx"
        End If

        strDir = Dir(strFT_Local_DOCX)
        If Len(strDir) <> 0 Then
            Kill(strFT_Local_DOCX)
        End If

        FileCopy(strTemplate_FT_Network, strFT_Local_DOCX)
        'MsgBox("cmdCrea_FT_Click-2")

        docWord = objWord.Documents.Open(strFT_Local_DOCX)
        'MsgBox("2B")

        selWord = objWord.Selection
        'MsgBox("2C")

        '******************************
        'MsgBox("Visible=true")
        'objWord.Visible = True

        objWord.Visible = False
        '******************************

        ynWrdOpen = True

        'GoTo Ingre_FR_lab

        'PF ******************************************************************************
        selWord.GoTo(What:=wdGoToBookmark, Name:="PF")

        gstrSql = "select * from tblCataloguePF Where idPF='" & gstrIdPF & "'"
        rsCataloguePF = New ADODB.Recordset
        rsCataloguePF.Open(gstrSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)

        If rsCataloguePF.EOF Then
            strPF_FR = "Produit inconnu!"
        Else
            strPF_FR = rsCataloguePF("PF").Value
        End If
        rsCataloguePF.Close()

        'NL
        gstrSql = "select * from tblCataloguePF_Descr Where idPF='" & gstrIdPF & "' and Lang='NL'"

        rsCataloguePF_Descr = New ADODB.Recordset
        rsCataloguePF_Descr.Open(gstrSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)

        If rsCataloguePF_Descr.EOF Then
            strPF_NL = ""
        Else
            strPF_NL = rsCataloguePF_Descr("PF").Value
        End If
        rsCataloguePF_Descr.Close()
        'MsgBox("cmdCrea_FT_Click-3")

        selWord.Tables(1).Select()
        rgTable = selWord.Tables(1)

        'HL-29/01/25 - Ajout Conditionnement
        strCond = ""
        If gstrCompany_Short = "FSF" Then
            strCond = Chr(10) & fGet_Cond(glngSeqCond)
        End If

        rgTable.Cell(Row:=1, Column:=1).Range.Text = strPF_FR & " - " & strPF_NL & strCond
        rgTable.Cell(Row:=1, Column:=1).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite

        'Info_PF **************************************************************************
        selWord.GoTo(What:=wdGoToBookmark, Name:="Info_PF")

        selWord.Tables(1).Select()
        rgTable = selWord.Tables(1)

        rgTable.Cell(Row:=2, Column:=2).Range.Text = strPF_FR & " - " & strPF_NL
        rgTable.Cell(Row:=2, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite

        rgTable.Cell(Row:=3, Column:=2).Range.Text = gstrIdPF
        rgTable.Cell(Row:=3, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite

        '1 seul record par PF
        'HL-29/01/25
        'gstrSql = "select * from tblCatPF_Cond_Client Where idPF='" & gstrIdPF & "'"
        gstrSql = "select * from tblCatPF_Cond_Client Where idPF='" & gstrIdPF & "' and SeqCond=" & glngSeqCond
        rsCatPF_Cond_Client = New ADODB.Recordset
        rsCatPF_Cond_Client.Open(gstrSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)

        If rsCatPF_Cond_Client.EOF Then
            strBarcode_1 = "Conditionnement inconnu!"
            intDLC_J = 0
        Else
            strBarcode_1 = rsCatPF_Cond_Client("Barcode_1").Value
            intDLC_J = rsCatPF_Cond_Client("DLC_J").Value
        End If
        rsCatPF_Cond_Client.Close()

        rgTable.Cell(Row:=4, Column:=2).Range.Text = strBarcode_1
        rgTable.Cell(Row:=4, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
        'MsgBox("cmdCrea_FT_Click-4")

        'HL-29/01/25
        'gstrSql = "select * from tblCatPF_Cond Where idPF='" & gstrIdPF & "'"
        gstrSql = "select * from tblCatPF_Cond Where idPF='" & gstrIdPF & "' and SeqCond=" & glngSeqCond
        rsCatPF_Cond = New ADODB.Recordset
        rsCatPF_Cond.Open(gstrSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)

        If rsCatPF_Cond.EOF Then
            dblPoids_Net = 0
        Else
            dblPoids_Net = rsCatPF_Cond("Poids_Net").Value
        End If
        rsCatPF_Cond.Close()

        strPoids_Net_Gr = (1000 * dblPoids_Net) & "g"
        rgTable.Cell(Row:=6, Column:=2).Range.Text = strPoids_Net_Gr
        rgTable.Cell(Row:=6, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite

        rgTable.Cell(Row:=8, Column:=2).Range.Text = intDLC_J & " jours - " & intDLC_J & " dagen"
        rgTable.Cell(Row:=8, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite

        'Ingre FR **************************************************************************
Ingre_FR_lab:
        selWord.GoTo(What:=wdGoToBookmark, Name:="Ingre_FR")

        selWord.Tables(1).Select()
        rgTable = selWord.Tables(1)

        strIngre_FR = ""
        strIngre_NL = ""
        'MsgBox("cmdCrea_FT_Click-5")

        For Each row As DataGridViewRow In dgvIngre.Rows
            If row.Cells("Sel").Value Then
                'FR *********************************************
                strText = row.Cells("MP_FR").Value

                'Pourcentage
                If row.Cells("Pourc_Display").Value Then
                    strText &= " (" & row.Cells("Pourc").Value & "%)"
                End If

                'Allergène
                'HL-15/08/24
                'strAll = fGet_All("MARYK", row.Cells("idMP").Value, "FR")
                strAll = fGet_All(row.Cells("idMP").Value, "FR")

                'If Len(strAll) > 0 Then
                '    strText &= strAll       '& ", "
                'End If

                strIngre_FR &= strText & ", "

                'NL *********************************************
                strText = row.Cells("MP_NL").Value

                'Pourcentage
                If row.Cells("Pourc_Display").Value Then
                    strText &= " (" & row.Cells("Pourc").Value & "%)"
                End If

                'Allergène
                'HL-15/08/24
                'strAll = fGet_All("MARYK", row.Cells("idMP").Value, "NL")
                strAll = fGet_All(row.Cells("idMP").Value, "NL")

                'If Len(strAll) > 0 Then
                '    strText &= strAll       '& ", "
                'End If

                strIngre_NL &= strText & ", "
            End If
        Next
        'MsgBox("cmdCrea_FT_Click-6")

        If Len(strIngre_FR) > 0 Then
            strIngre_FR = VB.Left(strIngre_FR, Len(strIngre_FR) - 1)     'Drop last char.
        End If

        rgTable.Cell(Row:=1, Column:=1).Range.Text = strIngre_FR
        rgTable.Cell(Row:=1, Column:=1).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite

        'HL-23/04/24
        strFile = gstrNetwork_Path & "Document\Label\AT_ERP_FT\" & gstrIdPF & "_Ingre_FR_FT.txt"
        'FileOpen(1, strFile, OpenMode.Output)
        'PrintLine(1, strIngre_FR)
        'FileClose(1)
        write = New IO.StreamWriter(strFile)
        write.Write(strIngre_FR)
        write.Close()

        'Ingre NL **************************************************************************
        selWord.GoTo(What:=wdGoToBookmark, Name:="Ingre_NL")

        selWord.Tables(1).Select()
        rgTable = selWord.Tables(1)

        If Len(strIngre_NL) > 0 Then
            strIngre_NL = VB.Left(strIngre_NL, Len(strIngre_NL) - 1)     'Drop last char.
        End If

        rgTable.Cell(Row:=1, Column:=1).Range.Text = strIngre_NL
        rgTable.Cell(Row:=1, Column:=1).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite

        'HL-23/04/24
        strFile = gstrNetwork_Path & "Document\Label\AT_ERP_FT\" & gstrIdPF & "_Ingre_NL_FT.txt"
        'FileOpen(1, strFile, OpenMode.Output)
        'PrintLine(1, strIngre_NL)
        'FileClose(1)
        write = New IO.StreamWriter(strFile)
        write.Write(strIngre_NL)
        write.Close()
        'MsgBox("cmdCrea_FT_Click-7")

        'Allerg **************************************************************************
        selWord.GoTo(What:=wdGoToBookmark, Name:="Allerg")

        selWord.Tables(1).Select()
        rgTable = selWord.Tables(1)

        'HL-16/08/24 - Pour autres que MARYK enlever 10 unités dans les n° Allergènes
        'Allergènes chez MARYK 1, 2, 3, ...
        'Allergènes chez FSF 11, 12, 13, ...
        If Not fynIdMP_Numeric Then
            gstrSql = "UPDATE tblWork_AllergenePF SET idAllergene = [idAllergene]-10"
            gcnnADODB.Execute(gstrSql, ADODB.ExecuteOptionEnum.adExecuteNoRecords)
        End If

        'MsgBox("cmdCrea_FT_Click-7B")
        gstrSql = "select * from tblWork_AllergenePF order by idAllergene"
        rsWork_AllergenePF = New ADODB.Recordset
        rsWork_AllergenePF.Open(gstrSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)

        Do While Not rsWork_AllergenePF.EOF
            Select Case rsWork_AllergenePF("idAllergene").Value
                Case 1
                    If rsWork_AllergenePF("YesNo").Value Then
                        rgTable.Cell(Row:=3, Column:=2).Range.Text = "X"
                    Else
                        rgTable.Cell(Row:=3, Column:=3).Range.Text = "X"
                    End If
                    rgTable.Cell(Row:=3, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    rgTable.Cell(Row:=3, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                Case 2
                    If rsWork_AllergenePF("YesNo").Value Then
                        rgTable.Cell(Row:=4, Column:=2).Range.Text = "X"
                    Else
                        rgTable.Cell(Row:=4, Column:=3).Range.Text = "X"
                    End If
                    rgTable.Cell(Row:=4, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    rgTable.Cell(Row:=4, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                Case 3
                    If rsWork_AllergenePF("YesNo").Value Then
                        rgTable.Cell(Row:=5, Column:=2).Range.Text = "X"
                    Else
                        rgTable.Cell(Row:=5, Column:=3).Range.Text = "X"
                    End If
                    rgTable.Cell(Row:=5, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    rgTable.Cell(Row:=5, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                Case 4
                    If rsWork_AllergenePF("YesNo").Value Then
                        rgTable.Cell(Row:=6, Column:=2).Range.Text = "X"
                    Else
                        rgTable.Cell(Row:=6, Column:=3).Range.Text = "X"
                    End If
                    rgTable.Cell(Row:=6, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    rgTable.Cell(Row:=6, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                Case 5
                    If rsWork_AllergenePF("YesNo").Value Then
                        rgTable.Cell(Row:=7, Column:=2).Range.Text = "X"
                    Else
                        rgTable.Cell(Row:=7, Column:=3).Range.Text = "X"
                    End If
                    rgTable.Cell(Row:=7, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    rgTable.Cell(Row:=7, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                Case 6
                    If rsWork_AllergenePF("YesNo").Value Then
                        rgTable.Cell(Row:=9, Column:=2).Range.Text = "X"
                    Else
                        rgTable.Cell(Row:=9, Column:=3).Range.Text = "X"
                    End If
                    rgTable.Cell(Row:=9, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    rgTable.Cell(Row:=9, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                Case 7
                    If rsWork_AllergenePF("YesNo").Value Then
                        rgTable.Cell(Row:=8, Column:=2).Range.Text = "X"
                    Else
                        rgTable.Cell(Row:=8, Column:=3).Range.Text = "X"
                    End If
                    rgTable.Cell(Row:=8, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    rgTable.Cell(Row:=8, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                Case 8
                    If rsWork_AllergenePF("YesNo").Value Then
                        rgTable.Cell(Row:=10, Column:=2).Range.Text = "X"
                    Else
                        rgTable.Cell(Row:=10, Column:=3).Range.Text = "X"
                    End If
                    rgTable.Cell(Row:=10, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    rgTable.Cell(Row:=10, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                Case 9
                    If rsWork_AllergenePF("YesNo").Value Then
                        rgTable.Cell(Row:=11, Column:=2).Range.Text = "X"
                    Else
                        rgTable.Cell(Row:=11, Column:=3).Range.Text = "X"
                    End If
                    rgTable.Cell(Row:=11, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    rgTable.Cell(Row:=11, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                Case 10
                    If rsWork_AllergenePF("YesNo").Value Then
                        rgTable.Cell(Row:=12, Column:=2).Range.Text = "X"
                    Else
                        rgTable.Cell(Row:=12, Column:=3).Range.Text = "X"
                    End If
                    rgTable.Cell(Row:=12, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    rgTable.Cell(Row:=12, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                Case 11
                    If rsWork_AllergenePF("YesNo").Value Then
                        rgTable.Cell(Row:=13, Column:=2).Range.Text = "X"
                    Else
                        rgTable.Cell(Row:=13, Column:=3).Range.Text = "X"
                    End If
                    rgTable.Cell(Row:=13, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    rgTable.Cell(Row:=13, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                Case 12
                    If rsWork_AllergenePF("YesNo").Value Then
                        rgTable.Cell(Row:=14, Column:=2).Range.Text = "X"
                    Else
                        rgTable.Cell(Row:=14, Column:=3).Range.Text = "X"
                    End If
                    rgTable.Cell(Row:=14, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    rgTable.Cell(Row:=14, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                Case 13
                    If rsWork_AllergenePF("YesNo").Value Then
                        rgTable.Cell(Row:=15, Column:=2).Range.Text = "X"
                    Else
                        rgTable.Cell(Row:=15, Column:=3).Range.Text = "X"
                    End If
                    rgTable.Cell(Row:=15, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    rgTable.Cell(Row:=15, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                Case 14
                    If rsWork_AllergenePF("YesNo").Value Then
                        rgTable.Cell(Row:=16, Column:=2).Range.Text = "X"
                    Else
                        rgTable.Cell(Row:=16, Column:=3).Range.Text = "X"
                    End If
                    rgTable.Cell(Row:=16, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    rgTable.Cell(Row:=16, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
            End Select

            rsWork_AllergenePF.MoveNext()
        Loop
        rsWork_AllergenePF.Close()

        'MsgBox("cmdCrea_FT_Click-7C")
        'HL-16/08/24 - Pour autres que MARYK ajouter 10 unités dans les n° Allergènes -> remettre comme AVANT
        If Not fynIdMP_Numeric Then
            gstrSql = "UPDATE tblWork_AllergenePF SET idAllergene = [idAllergene]+10"
            gcnnADODB.Execute(gstrSql, ADODB.ExecuteOptionEnum.adExecuteNoRecords)
        End If

        'ValNut  **************************************************************************
        'MsgBox("cmdCrea_FT_Click-8")
        selWord.GoTo(What:=wdGoToBookmark, Name:="Val_Nut")

        selWord.Tables(1).Select()
        rgTable = selWord.Tables(1)

        gstrSql = "select * from tblWork_ValNut_PF order by idValNut"
        rsWork_ValNut_PF = New ADODB.Recordset
        rsWork_ValNut_PF.Open(gstrSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)

        'HL-23/04/24
        strValNut = ""
        If fynIdMP_Numeric Then
            Do While Not rsWork_ValNut_PF.EOF
                Select Case rsWork_ValNut_PF("idValNut").Value
                    Case 2
                        rgTable.Cell(Row:=2, Column:=1).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=1).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 10
                        rgTable.Cell(Row:=2, Column:=2).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 11
                        rgTable.Cell(Row:=2, Column:=3).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 13
                        rgTable.Cell(Row:=2, Column:=4).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=4).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 20
                        rgTable.Cell(Row:=2, Column:=5).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=5).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 21
                        rgTable.Cell(Row:=2, Column:=6).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=6).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 30
                        rgTable.Cell(Row:=2, Column:=7).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=7).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 40
                        rgTable.Cell(Row:=2, Column:=8).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=8).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 50
                        rgTable.Cell(Row:=2, Column:=9).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=9).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                End Select

                If rsWork_ValNut_PF("idValNut").Value > 1 Then
                    strValNut &= rsWork_ValNut_PF("ValNut").Value & ": " & rsWork_ValNut_PF("Valeur_Calc").Value & "; "
                End If

                rsWork_ValNut_PF.MoveNext()
            Loop
        Else    'Autres que MARYK
            Do While Not rsWork_ValNut_PF.EOF
                Select Case rsWork_ValNut_PF("idValNut").Value
                    Case 20
                        rgTable.Cell(Row:=2, Column:=1).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=1).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 21
                        rgTable.Cell(Row:=2, Column:=2).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 22
                        rgTable.Cell(Row:=2, Column:=3).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=3).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 24
                        rgTable.Cell(Row:=2, Column:=4).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=4).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 40
                        rgTable.Cell(Row:=2, Column:=5).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=5).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 41
                        rgTable.Cell(Row:=2, Column:=6).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=6).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 50
                        rgTable.Cell(Row:=2, Column:=7).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=7).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 58
                        rgTable.Cell(Row:=2, Column:=8).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=8).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                    Case 60
                        rgTable.Cell(Row:=2, Column:=9).Range.Text = rsWork_ValNut_PF("Valeur_Calc").Value
                        rgTable.Cell(Row:=2, Column:=9).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite
                End Select

                If rsWork_ValNut_PF("idValNut").Value > 1 Then
                    strValNut &= rsWork_ValNut_PF("ValNut").Value & ": " & rsWork_ValNut_PF("Valeur_Calc").Value & "; "
                End If

                rsWork_ValNut_PF.MoveNext()
            Loop
        End If
        'MsgBox("cmdCrea_FT_Click-9")

        strValNut = VB.Left(strValNut, Len(strValNut) - 2)   'Drop last 2 char
        'HL-23/04/24
        strFile = gstrNetwork_Path & "Document\Label\AT_ERP_FT\" & gstrIdPF & "_ValNut_FT.txt"
        'FileOpen(1, strFile, OpenMode.Output)
        'PrintLine(1, strValNut)
        'FileClose(1)
        write = New IO.StreamWriter(strFile)
        write.Write(strValNut)
        write.Close()

        MsgBox("Création de 3 fichiers préparatoires à l'mpression des étiquettes (" & gstrNetwork_Path & "Document\Label\AT_ERP_FT\... )", MsgBoxStyle.Information, "Info")

        'Nutri_Score  **************************************************************************
Nutri_Score_lab:
        selWord.GoTo(What:=wdGoToBookmark, Name:="Nutri_Score")

        selWord.Tables(1).Select()
        rgTable = selWord.Tables(1)

        objWord.Selection.Delete()  'Enlever l'image existante

        strPath_Img = gstrNetwork_Path & "Image\NutriScore\Color_" & gstrNS_Classe & ".jpg"

        rgTable.Cell(Row:=1, Column:=1).Range.InlineShapes.AddPicture(strPath_Img)

        'Opel (Opérations élémentaires) ***********************************************************************
Opel_lab:
        'MsgBox("cmdCrea_FT_Click-10")
        'Remplacement Opel par ValNut_emploi
        selWord.GoTo(What:=wdGoToBookmark, Name:="Opel")

        selWord.Tables(1).Select()
        rgTable = selWord.Tables(1)

        'gstrSql = "select * from tblRecette_Opel Where idRecette='" & gstrIdPF & "' order by Seq"
        'rsRecette_Opel = New ADODB.Recordset
        'rsRecette_Opel.Open(gstrSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)

        'strOpel = ""
        'Do While Not rsRecette_Opel.EOF
        '    strOpel &= rsRecette_Opel("Seq").Value & " " & rsRecette_Opel("Descr").Value & Chr(10)

        '    rsRecette_Opel.MoveNext()
        'Loop
        'rsRecette_Opel.Close()

        'If Len(strOpel) > 0 Then
        '    strOpel = VB.Left(strOpel, Len(strOpel) - 1)     'Drop last char.
        'End If

        strOpel = fGet_ValNut_emploi(gstrIdPF)

        rgTable.Cell(Row:=1, Column:=2).Range.Text = strOpel
        rgTable.Cell(Row:=1, Column:=2).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite

        'Fin_Date  **************************************************************************
        selWord.GoTo(What:=wdGoToBookmark, Name:="Fin_Date")

        selWord.Tables(1).Select()
        rgTable = selWord.Tables(1)

        strRec = "Bruxelles - Brussel, " & VB.Format(Now, "dd/MM/yyyy")
        rgTable.Cell(Row:=1, Column:=1).Range.Text = strRec
        rgTable.Cell(Row:=1, Column:=1).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite

        '****************************************************
        'Header (Gestion du Header à la fin car je ne sais pas comment fermer l'ouverture du HEADER
        '****************************************************
        'MsgBox("cmdCrea_FT_Click-11")
        objWord.ActiveDocument.Bookmarks("Entete").Select()
        selWord.Tables(1).Select()
        rgTable = selWord.Tables(1)

        strRec = "Version : 1"
        rgTable.Cell(Row:=3, Column:=1).Range.Text = strRec
        rgTable.Cell(Row:=3, Column:=1).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite

        strRec = "Mise à jour : " & VB.Format(Now, "dd/MM/yyyy")
        rgTable.Cell(Row:=4, Column:=1).Range.Text = strRec
        rgTable.Cell(Row:=4, Column:=1).Range.Shading.BackgroundPatternColor = Word.WdColor.wdColorWhite

        docWord.Save()

        'HL-05/06/24
        'strFT_Local_PDF = "c:\temp\AT_ERP_FT.pdf"
        If Len(fstrWin_UserName) = 0 Then
            strFT_Local_PDF = "c:\temp\AT_ERP_FT.pdf"
        Else        'CLOUD
            strFT_Local_PDF = "c:\temp_" & fstrWin_UserName & "\AT_ERP_FT.pdf"
        End If

        strDir = Dir(strFT_Local_PDF)
        If Len(strDir) > 0 Then
            Kill(strFT_Local_PDF)
        End If

        'HL-19/04/19
        objWord.ActiveDocument.ExportAsFixedFormat(OutputFileName:=strFT_Local_PDF, _
ExportFormat:=Microsoft.Office.Interop.Word.WdExportFormat.wdExportFormatPDF, OpenAfterExport:=False, OptimizeFor:= _
Microsoft.Office.Interop.Word.WdExportOptimizeFor.wdExportOptimizeForPrint, Range:=Microsoft.Office.Interop.Word.WdExportRange.wdExportAllDocument, From:=1, To:=1, _
Item:=Microsoft.Office.Interop.Word.WdExportItem.wdExportDocumentContent, IncludeDocProps:=True, KeepIRM:=True, _
CreateBookmarks:=Microsoft.Office.Interop.Word.WdExportCreateBookmarks.wdExportCreateNoBookmarks, DocStructureTags:=True, _
BitmapMissingFonts:=True, UseISO19005_1:=False)

        Sleep(3000)
        'MsgBox("cmdCrea_FT_Click-12")

        docWord.Close()
        'MsgBox("FT1")

        objWord.Quit() 'Close WORD
        selWord = Nothing
        docWord = Nothing
        'MsgBox("FT2")

        '*************************************************
        ' COPY DOCX -> NETWORK (Pour éventuellement une modification ultérieure)
        '*************************************************
        strNewFile_DOCX = gstrNetwork_Path & "Document\FicheTech\AT_ERP_FT\" & gstrIdPF & ".docx"

        strDir = Dir(strNewFile_DOCX)
        'MsgBox("FT3")
        If Len(strDir) > 0 Then
            Kill(strNewFile_DOCX)
        End If

        FileCopy(strFT_Local_DOCX, strNewFile_DOCX)
        System.Windows.Forms.Cursor.Current = System.Windows.Forms.Cursors.Default

        '*************************************************
        ' COPY PDF -> NETWORK
        '*************************************************
        strNewFile_FT = gstrNetwork_Path & "Document\FicheTech\AT_ERP_FT\" & gstrIdPF & ".pdf"

        strDir = Dir(strNewFile_FT)
        'MsgBox("FT3")
        If Len(strDir) > 0 Then
            Kill(strNewFile_FT)
        End If

        FileCopy(strFT_Local_PDF, strNewFile_FT)
        'MsgBox("FT5")
        System.Windows.Forms.Cursor.Current = System.Windows.Forms.Cursors.Default

        '*************************************************
        'OUVRIR PDF
        '*************************************************
        pShell(strFT_Local_PDF)
        'MsgBox("FT6")

        'MsgBox("FIN")
        End
        Close()
        'MsgBox("cmdCrea_FT_Click-13")

        Exit Sub

cmdCrea_FT_Click_Err:
        If Err.Number = 3219 Then       'ADODB L'opération n'est pas autorisée dans ce contexte
            Resume Next
        End If

        'msgbox err & " - " & err.Description
        If Err.Number = 91 Then 'Object variable or With block variable not set
            Exit Sub
        End If

        If Err.Number = 429 Or Err.Number = 462 Then 'ActiveX component can't create object / The remote server machine does not exist or is unavailable
            ynGetObjectOK = False
            Resume Next
        End If

        System.Windows.Forms.Cursor.Current = System.Windows.Forms.Cursors.Default
        MsgBox(Me.Name & " - cmdCrea_FT_Click - Err=" & Err.Number & " - " & Err.Description, True)
        Exit Sub
        Resume Next

    End Sub

    Public Sub pKill_WinWord()
        On Error GoTo pKill_WinWord_Err

        Dim intTaskMgr As Short

        Do While True
            intTaskMgr = fTaskMgr("WINWORD", True)
            If intTaskMgr = 0 Then
                Exit Do
            Else
                'MsgBox("intTaskMgr=" & intTaskMgr)
                KillProcess("WINWORD.EXE")
                Sleep(3000)
            End If
        Loop

        Exit Sub

pKill_WinWord_Err:
        If Err.Number = 5 Then
            MsgBox(Me.Name & " - pKill_WinWord - Err=" & Err.Number & " - " & Err.Description, False)
        Else
            MsgBox(Me.Name & " - pKill_WinWord - Err=" & Err.Number & " - " & Err.Description, True)
        End If
        Exit Sub
        Resume Next

    End Sub

    Public Sub pKill_Acrobat()
        On Error GoTo pKill_Acrobat_Err

        Dim intTaskMgr As Short

        Do While True
            intTaskMgr = fTaskMgr("ACROBAT", True)
            If intTaskMgr = 0 Then
                Exit Do
            Else
                'MsgBox("intTaskMgr=" & intTaskMgr)
                KillProcess("ACROBAT.EXE")
                Sleep(3000)
            End If
        Loop

        Exit Sub

pKill_Acrobat_Err:
        If Err.Number = 5 Then
            MsgBox(Me.Name & " - pKill_Acrobat - Err=" & Err.Number & " - " & Err.Description, False)
        Else
            MsgBox(Me.Name & " - pKill_Acrobat - Err=" & Err.Number & " - " & Err.Description, True)
        End If
        Exit Sub
        Resume Next

    End Sub

    Public Function fTaskMgr(ByRef pProcess As String, ByRef pDisplayMsgBox As Boolean) As Short
        'Supprimer une tache si elle existe
        '
        'Return 0 = WinWord n'est pas ouvert
        '       1 = Winword est ouvert et on accepte de le fermer
        '       2 = Winword est ouvert et on refuser de le fermer
        Dim strMsg As String
        Dim ret

        For Each p As Process In Process.GetProcesses
            'MsgBox(p.ProcessName.ToString)
            If p.ProcessName.ToString = UCase(pProcess) Then   'La tâche existe dans la liste des tâches
                If pDisplayMsgBox Then
                    strMsg = pProcess & " est déjà ouvert - Fermeture automatique avec récupération des documents ouverts ?"
                    ret = MsgBox(strMsg, MsgBoxStyle.YesNo, "Votre choix")
                    If ret = MsgBoxResult.Yes Then
                        p.Kill()
                        Return 1
                    Else
                        Return 2
                    End If
                Else
                    Return 1
                End If
            End If
        Next

        Return 0

    End Function

    Public Sub KillProcess(ByRef pProcess As String)
        'Supprimer la tache
        '
        For Each p As Process In Process.GetProcesses
            'MsgBox(p.ProcessName.ToString)
            If UCase(p.ProcessName.ToString) = UCase(pProcess) Then   'La tâche existe dans la liste des tâches
                p.Kill()
                Exit For
            End If
        Next

    End Sub

    Public Function fGet_MP(pIdMP As String, pLang As String) As String
        'Recherche libellé MP (FR/NL)
        On Error GoTo fGet_MP_Err

        Dim strSql, strReturn As String

        Dim rsCatalogueMP_Four_Descr, rsRecette_Label As ADODB.Recordset

        'Recherche MP
        'HL-29/07/24
        'HL-02/10/24 ' Prendre d'abord la description dans tblRecette_Label 
        '   Si rien prendre dans tblCatalogueMP_Four_Descr
        strSql = "select * from tblRecette_Label Where idRecette='" & gstrIdPF & "' and idMP='" & pIdMP & "'"
        'strSql = "SELECT * FROM tblRecette_Label WHERE idRecette='MARI KK' AND idMP='144'"
        'MsgBox("strSql=" & strSql)

        rsRecette_Label = New ADODB.Recordset
        rsRecette_Label.Open(strSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)
        If rsRecette_Label.EOF Then
            If fynIdMP_Numeric Then
                strSql = "select * from tblCatalogueMP_Four_Descr Where idMP=" & pIdMP & " and Lang='" & pLang & "'"
            Else                                'FSF (idMP alphanuméric)
                strSql = "select * from tblCatalogueMP_Four_Descr Where idMP='" & pIdMP & "' and Lang='" & pLang & "'"
            End If
            'MsgBox("strSql=" & strSql)

            rsCatalogueMP_Four_Descr = New ADODB.Recordset
            rsCatalogueMP_Four_Descr.Open(strSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)

            If rsCatalogueMP_Four_Descr.EOF Then
                strReturn = ""
            Else
                strReturn = rsCatalogueMP_Four_Descr("MP_Four").Value
            End If
            rsCatalogueMP_Four_Descr.Close()
        Else
            'MsgBox("Trouvé")
            If pLang = "FR" Then
                strReturn = rsRecette_Label("Label_Name_FR").Value
            Else    'NL
                strReturn = rsRecette_Label("Label_Name_NL").Value
            End If
        End If
        rsRecette_Label.Close()

        Return strReturn

fGet_MP_Err:
        MsgBox(Me.Name & " - fGet_MP - Err=" & Err.Number & " - " & Err.Description, False)
        Return ""
        Resume Next


    End Function

    'HL-15/08/24
    Public Function fGet_All(pIdMP As String, pLang As String) As String
        'Recherche Allergènes
        On Error GoTo fGet_All_Err

        Dim strSql, strAll, strReturn As String

        Dim rsCatalogueMP_Four_All As ADODB.Recordset

        strAll = ""
        'HL-15/08/24
        If fynIdMP_Numeric Then
            strSql = "select * from tblCatalogueMP_Four_Al Where idMP=" & pIdMP
        Else                                'FSF (idMP alphanuméric)
            strSql = "select * from tblCatalogueMP_Four_Al Where idMP='" & pIdMP & "'"
        End If
        rsCatalogueMP_Four_All = New ADODB.Recordset
        rsCatalogueMP_Four_All.Open(strSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)

        Do While Not rsCatalogueMP_Four_All.EOF
            strAll &= fGetAll_Libel(rsCatalogueMP_Four_All("idAllergene").Value, pLang)     ' & ","

            rsCatalogueMP_Four_All.MoveNext()
        Loop
        rsCatalogueMP_Four_All.Close()

        'If Len(strAll) > 0 Then
        '    strAll = VB.Left(strAll, Len(strAll) - 1)     'Drop last char.
        'End If

        strReturn = strAll

        Return strReturn

fGet_All_Err:
        MsgBox(Me.Name & " - fGet_All - Err=" & Err.Number & " - " & Err.Description, False)
        Return ""
        Resume Next

    End Function

    Public Function fGet_ValNut_emploi(pIdPF As String) As String
        'Recherche fGet_ValNut_emploi
        On Error GoTo fGet_ValNut_emploi_Err

        Dim strSql, strReturn As String

        Dim rsCataloguePF As ADODB.Recordset

        strSql = "select * from tblCataloguePF Where idPF='" & pIdPF & "'"
        rsCataloguePF = New ADODB.Recordset
        rsCataloguePF.Open(strSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)

        If rsCataloguePF.EOF Then
            strReturn = ""
        Else
            'HL-21/03/24
            'strReturn = rsCataloguePF("ValNut_emploi").Value
            strReturn = IIf(IsDBNull(rsCataloguePF("ValNut_emploi").Value), "", rsCataloguePF("ValNut_emploi").Value)
        End If
        rsCataloguePF.Close()

        strReturn = strReturn

        Return strReturn

fGet_ValNut_emploi_Err:
        MsgBox(Me.Name & " - fGet_ValNut_emploi - Err=" & Err.Number & " - " & Err.Description, False)
        Return ""
        Resume Next

    End Function

    Public Function fGetAll_Libel(pIdAll As Integer, pLang As String) As String
        'Recherche libellé Allergène
        On Error GoTo fGetAll_Libel_Err

        Dim strSql, strReturn As String

        Dim rsAllergene, rsAllergene_Descr As ADODB.Recordset

        If pLang = "FR" Then
            strSql = "select * from tblAllergene Where idAllergene=" & pIdAll
            rsAllergene = New ADODB.Recordset
            rsAllergene.Open(strSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)

            If rsAllergene.EOF Then
                strReturn = ""
            Else
                strReturn = " " & rsAllergene("Allergene").Value
            End If
            rsAllergene.Close()
        Else        'NL
            strSql = "select * from tblAllergene_Descr Where idAllergene=" & pIdAll
            rsAllergene_Descr = New ADODB.Recordset
            rsAllergene_Descr.Open(strSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)

            If rsAllergene_Descr.EOF Then
                strReturn = ""
            Else
                strReturn = " " & rsAllergene_Descr("Allergene").Value
            End If
            rsAllergene_Descr.Close()
        End If

        Return strReturn

fGetAll_Libel_Err:
        MsgBox(Me.Name & " - fGetAll_Libel - Err=" & Err.Number & " - " & Err.Description, False)
        Return ""
        Resume Next

    End Function

    Public Function fGet_Cond(pSeqCond As Integer) As String
        'Recherche Cond
        On Error GoTo fGet_Cond_Err

        Dim strSql, strReturn As String

        Dim rsCondi As ADODB.Recordset

        strSql = "select * from tblCondi Where SeqCond=" & pSeqCond
        rsCondi = New ADODB.Recordset
        rsCondi.Open(strSql, gcnnADODB, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic)

        If rsCondi.EOF Then
            strReturn = ""
        Else
            strReturn = rsCondi("Cond").Value
        End If
        rsCondi.Close()

        Return strReturn

fGet_Cond_Err:
        MsgBox(Me.Name & " - fGet_Cond - Err=" & Err.Number & " - " & Err.Description, False)
        Return ""
        Resume Next

    End Function

    Public Sub pShell(pPath As String)
        'Start process
        On Error GoTo pShell_Err

        Dim myProcess As System.Diagnostics.Process = New System.Diagnostics.Process()

        myProcess.StartInfo.FileName = pPath
        myProcess.StartInfo.WindowStyle = System.Diagnostics.ProcessWindowStyle.Normal
        myProcess.Start()

        Exit Sub

pShell_Err:
        MsgBox(Me.Name & " - pShell - Err=" & Err.Number & " - " & Err.Description, True)
        Exit Sub
        Resume Next

    End Sub

End Class
