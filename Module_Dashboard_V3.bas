Attribute VB_Name = "Module_Dashboard_V3"
Option Explicit

'================================================================================
'  SALES PERFORMANCE DASHBOARD - VBA v3.0
'  Formulaire multipage 5 pages : Accueil > Filtres > KPI > Actions > Navigation
'  Palette : Violet #7c3aed / Rose #db2777
'  A importer via Alt+F11 > Fichier > Importer
'================================================================================

'--- Constantes couleurs (BGR pour VBA) ---
Private Const C_VIOLET    As Long = 4070012    ' #7c3aed
Private Const C_VIOLET_D  As Long = 2374979    ' #243b6e fonce
Private Const C_ROSE      As Long = 7875547    ' #db2777
Private Const C_VIOLET_L  As Long = 16578285   ' #ede9fe clair
Private Const C_ROSE_L    As Long = 16242140   ' #fce7f3 clair
Private Const C_BG        As Long = 16775930   ' #faf8ff fond
Private Const C_WHITE     As Long = 16777215
Private Const C_DARK      As Long = 1705788    ' #1a0536 texte
Private Const C_GRAY      As Long = 10526880   ' #a0a0a0

'--- Feuilles ---
Private Const S_DATA   As String = "Sample_Superstore"
Private Const S_DASH   As String = "Dashboard"
Private Const S_REG    As String = "Performance by Region"
Private Const S_CAT    As String = "Performance by Category"
Private Const S_SUB    As String = "Performance by Subcategory"
Private Const S_TREND  As String = "Monthly sales trends"
Private Const S_TOP    As String = "Top10_Produits"


'================================================================================
'  POINT D'ENTREE - Lance le formulaire multipage
'================================================================================
Sub OuvrirDashboard()
    Load frmMultiPage
    frmMultiPage.Show
End Sub


'================================================================================
'  REMPLIR LES COMBOBOXES depuis les donnees
'================================================================================
Sub RemplirCombos(frm As frmMultiPage)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(S_DATA)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    Dim colReg As Integer, colCat As Integer, colYr As Integer
    Dim h As Integer
    For h = 1 To 30
        Select Case ws.Cells(1, h).Value
            Case "Region":   colReg = h
            Case "Category": colCat = h
            Case "Year":     colYr  = h
        End Select
    Next h

    Dim dR As Object, dC As Object, dY As Object
    Set dR = CreateObject("Scripting.Dictionary")
    Set dC = CreateObject("Scripting.Dictionary")
    Set dY = CreateObject("Scripting.Dictionary")

    Dim i As Long, v As String
    For i = 2 To lastRow
        v = CStr(ws.Cells(i, colReg).Value)
        If v <> "" And Not dR.Exists(v) Then dR.Add v, Nothing
        v = CStr(ws.Cells(i, colCat).Value)
        If v <> "" And Not dC.Exists(v) Then dC.Add v, Nothing
        v = CStr(ws.Cells(i, colYr).Value)
        If v <> "" And Not dY.Exists(v) Then dY.Add v, Nothing
    Next i

    ' Region
    frm.cmbRegion.Clear
    frm.cmbRegion.AddItem "Toutes"
    Dim k As Variant
    For Each k In dR.Keys: frm.cmbRegion.AddItem k: Next k
    frm.cmbRegion.ListIndex = 0

    ' Categorie
    frm.cmbCategory.Clear
    frm.cmbCategory.AddItem "Toutes"
    For Each k In dC.Keys: frm.cmbCategory.AddItem k: Next k
    frm.cmbCategory.ListIndex = 0

    ' Annee (triee)
    frm.cmbYear.Clear
    frm.cmbYear.AddItem "Toutes"
    Dim yrs As Variant: yrs = dY.Keys
    Dim j As Integer, tmp As Variant
    For i = 0 To UBound(yrs) - 1
        For j = 0 To UBound(yrs) - i - 1
            If CInt(yrs(j)) > CInt(yrs(j + 1)) Then
                tmp = yrs(j): yrs(j) = yrs(j + 1): yrs(j + 1) = tmp
            End If
        Next j
    Next i
    For Each k In yrs: frm.cmbYear.AddItem k: Next k
    frm.cmbYear.ListIndex = 0
End Sub


'================================================================================
'  CALCUL ET AFFICHAGE DES KPI (lecture tableau = ultra rapide)
'================================================================================
Sub CalculerEtAfficherKPI(frm As frmMultiPage, _
                           fReg As String, _
                           fCat As String, _
                           fYr  As String)

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(S_DATA)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub

    ' Lecture unique en tableau memoire
    Dim arr As Variant
    arr = ws.Range("A1").CurrentRegion.Value

    ' Identifier les colonnes
    Dim cS As Integer, cP As Integer, cQ As Integer
    Dim cM As Integer, cR As Integer, cC As Integer, cY As Integer
    Dim h As Integer
    For h = 1 To UBound(arr, 2)
        Select Case CStr(arr(1, h))
            Case "Sales":    cS = h
            Case "Profit":   cP = h
            Case "Quantity": cQ = h
            Case "Margin":   cM = h
            Case "Region":   cR = h
            Case "Category": cC = h
            Case "Year":     cY = h
        End Select
    Next h

    ' Agregation en memoire
    Dim tS As Double, tP As Double, tQ As Long
    Dim cnt As Long, sumM As Double
    Dim i As Long

    For i = 2 To UBound(arr, 1)
        If fReg <> "Toutes" And CStr(arr(i, cR)) <> fReg Then GoTo Skip
        If fCat <> "Toutes" And CStr(arr(i, cC)) <> fCat Then GoTo Skip
        If fYr  <> "Toutes" And CStr(arr(i, cY)) <> fYr  Then GoTo Skip
        If IsNumeric(arr(i, cS)) Then
            tS   = tS   + CDbl(arr(i, cS))
            tP   = tP   + CDbl(arr(i, cP))
            tQ   = tQ   + CLng(arr(i, cQ))
            sumM = sumM + CDbl(arr(i, cM))
            cnt  = cnt  + 1
        End If
Skip:
    Next i

    Dim mg As Double
    mg = IIf(cnt > 0, sumM / cnt, 0)

    ' --- Mettre a jour les labels KPI sur la page 3 ---
    frm.lblSales.Caption   = "$" & Format(tS, "#,##0")
    frm.lblProfit.Caption  = "$" & Format(tP, "#,##0")
    frm.lblOrders.Caption  = Format(cnt, "#,##0")
    frm.lblMarge.Caption   = Format(mg, "0.0%")

    ' Sous-labels
    frm.lblSalesSub.Caption  = Format(cnt, "#,##0") & " commandes"
    frm.lblProfitSub.Caption = "Marge " & Format(mg, "0.0%")

    ' Couleur marge
    If mg > 0.15 Then
        frm.lblMarge.ForeColor = RGB(16, 185, 129)  ' vert
    ElseIf mg > 0.1 Then
        frm.lblMarge.ForeColor = RGB(245, 158, 11)  ' orange
    Else
        frm.lblMarge.ForeColor = RGB(239, 68, 68)   ' rouge
    End If

    ' Couleur profit
    If tP >= 0 Then
        frm.lblProfit.ForeColor = RGB(109, 40, 217)
    Else
        frm.lblProfit.ForeColor = RGB(239, 68, 68)
    End If

    ' Label filtre actif sur le hero de la page KPI
    Dim filterTxt As String
    If fReg <> "Toutes" Then
        filterTxt = fReg
    ElseIf fCat <> "Toutes" Then
        filterTxt = fCat
    ElseIf fYr <> "Toutes" Then
        filterTxt = "Annee " & fYr
    Else
        filterTxt = "Toutes regions · Toutes categories"
    End If
    frm.lblFilterActif.Caption = filterTxt

End Sub


'================================================================================
'  APPLIQUER LE FILTRE SUR LA FEUILLE DE DONNEES
'================================================================================
Sub AppliquerFiltre(fReg As String, fCat As String, fYr As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(S_DATA)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub

    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range("A1").AutoFilter

    Dim h As Integer, cR As Integer, cC As Integer, cY As Integer
    For h = 1 To 30
        Select Case ws.Cells(1, h).Value
            Case "Region":   cR = h
            Case "Category": cC = h
            Case "Year":     cY = h
        End Select
    Next h

    If fReg <> "Toutes" And cR > 0 Then
        ws.Range("A1").AutoFilter Field:=cR, Criteria1:=fReg
    End If
    If fCat <> "Toutes" And cC > 0 Then
        ws.Range("A1").AutoFilter Field:=cC, Criteria1:=fCat
    End If
    If fYr <> "Toutes" And cY > 0 Then
        ws.Range("A1").AutoFilter Field:=cY, Criteria1:=CLng(fYr)
    End If

    Application.Calculate
End Sub


'================================================================================
'  REINITIALISER LES FILTRES
'================================================================================
Sub ReinitialiserFiltres(frm As frmMultiPage)
    frm.cmbRegion.ListIndex   = 0
    frm.cmbCategory.ListIndex = 0
    frm.cmbYear.ListIndex     = 0

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(S_DATA)
    If Not ws Is Nothing Then
        If ws.AutoFilterMode Then ws.AutoFilterMode = False
    End If
    On Error GoTo 0

    Call CalculerEtAfficherKPI(frm, "Toutes", "Toutes", "Toutes")
End Sub


'================================================================================
'  EXPORT PDF
'================================================================================
Sub ExporterPDF()
    Dim p As String
    p = ThisWorkbook.Path & "\Dashboard_" & Format(Now(), "YYYY-MM-DD_HHMM") & ".pdf"
    On Error GoTo ErrPDF
    ThisWorkbook.Sheets(S_DASH).ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=p, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=True
    MsgBox "PDF exporte avec succes !" & vbCrLf & p, vbInformation, "Export PDF"
    Exit Sub
ErrPDF:
    MsgBox "Erreur : " & Err.Description, vbCritical, "Export PDF"
End Sub


'================================================================================
'  ANALYSE PAR SEGMENT
'================================================================================
Sub AnalyseParSegment()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(S_DATA)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub

    Application.ScreenUpdating = False

    Dim arr As Variant
    arr = ws.Range("A1").CurrentRegion.Value

    Dim cSeg As Integer, cS As Integer, cP As Integer, cQ As Integer
    Dim h As Integer
    For h = 1 To UBound(arr, 2)
        Select Case CStr(arr(1, h))
            Case "Segment":  cSeg = h
            Case "Sales":    cS   = h
            Case "Profit":   cP   = h
            Case "Quantity": cQ   = h
        End Select
    Next h

    Dim dS As Object, dP As Object, dQ As Object, dC As Object
    Set dS = CreateObject("Scripting.Dictionary")
    Set dP = CreateObject("Scripting.Dictionary")
    Set dQ = CreateObject("Scripting.Dictionary")
    Set dC = CreateObject("Scripting.Dictionary")

    Dim i As Long, seg As String
    For i = 2 To UBound(arr, 1)
        seg = CStr(arr(i, cSeg))
        If seg <> "" Then
            If Not dS.Exists(seg) Then
                dS(seg) = 0# : dP(seg) = 0# : dQ(seg) = 0 : dC(seg) = 0
            End If
            dS(seg) = dS(seg) + CDbl(arr(i, cS))
            dP(seg) = dP(seg) + CDbl(arr(i, cP))
            dQ(seg) = dQ(seg) + CLng(arr(i, cQ))
            dC(seg) = dC(seg) + 1
        End If
    Next i

    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("Analyse_Segment").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Dim wsO As Worksheet
    Set wsO = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsO.Name = "Analyse_Segment"
    wsO.Tab.Color = RGB(109, 40, 217)
    wsO.ShowGridLines = False

    For Each h In Array(1, 7): wsO.Columns(h).ColumnWidth = 3: Next
    wsO.Columns(2).ColumnWidth = 22
    wsO.Columns(3).ColumnWidth = 18
    wsO.Columns(4).ColumnWidth = 18
    wsO.Columns(5).ColumnWidth = 14
    wsO.Columns(6).ColumnWidth = 14

    wsO.Rows(1).RowHeight = 10
    wsO.Rows(2).RowHeight = 40
    wsO.Rows(3).RowHeight = 6

    wsO.Range("A2:G2").Merge
    With wsO.Range("A2")
        .Value = "  ANALYSE PAR SEGMENT CLIENT"
        .Font.Name = "Segoe UI" : .Font.Size = 16 : .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(109, 40, 217)
        .HorizontalAlignment = xlLeft : .VerticalAlignment = xlCenter
    End With
    wsO.Range("A3:G3").Interior.Color = RGB(219, 39, 119)

    Dim hdrs As Variant
    hdrs = Array("Segment", "Total Sales ($)", "Total Profit ($)", "Commandes", "Marge %")
    For h = 0 To 4
        With wsO.Cells(4, h + 2)
            .Value = hdrs(h)
            .Font.Bold = True : .Font.Color = RGB(255, 255, 255)
            .Font.Name = "Segoe UI" : .Font.Size = 10
            .Interior.Color = RGB(124, 58, 237)
            .HorizontalAlignment = xlCenter : .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(220, 214, 245)
        End With
    Next h
    wsO.Rows(4).RowHeight = 28

    Dim rIdx As Integer: rIdx = 5
    Dim bgAlt As Variant
    bgAlt = Array(RGB(245, 240, 255), RGB(255, 255, 255))
    Dim bgI As Integer: bgI = 0
    Dim k As Variant

    For Each k In dS.Keys
        wsO.Rows(rIdx).RowHeight = 26
        Dim bg As Long: bg = bgAlt(bgI Mod 2)
        Dim mg As Double
        mg = IIf(dS(k) > 0, dP(k) / dS(k), 0)

        With wsO.Cells(rIdx, 2)
            .Value = k : .Font.Bold = True
            .Font.Color = RGB(59, 7, 100)
            .Font.Name = "Segoe UI"
            .Interior.Color = bg
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(220, 214, 245)
        End With
        With wsO.Cells(rIdx, 3)
            .Value = dS(k) : .NumberFormat = "#,##0"
            .Interior.Color = bg : .HorizontalAlignment = xlRight
            .Font.Name = "Segoe UI"
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(220, 214, 245)
        End With
        With wsO.Cells(rIdx, 4)
            .Value = dP(k) : .NumberFormat = "#,##0"
            .Interior.Color = bg : .HorizontalAlignment = xlRight
            .Font.Name = "Segoe UI"
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(220, 214, 245)
        End With
        With wsO.Cells(rIdx, 5)
            .Value = dC(k) : .NumberFormat = "#,##0"
            .Interior.Color = bg : .HorizontalAlignment = xlCenter
            .Font.Name = "Segoe UI"
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(220, 214, 245)
        End With
        With wsO.Cells(rIdx, 6)
            .Value = mg : .NumberFormat = "0.0%"
            .Font.Bold = True : .Interior.Color = bg
            .HorizontalAlignment = xlCenter : .Font.Name = "Segoe UI"
            If mg > 0.15 Then .Font.Color = RGB(16, 185, 129) _
            ElseIf mg < 0.1 Then .Font.Color = RGB(239, 68, 68) _
            Else .Font.Color = RGB(245, 158, 11)
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(220, 214, 245)
        End With

        rIdx = rIdx + 1 : bgI = bgI + 1
    Next k

    Application.ScreenUpdating = True
    wsO.Activate
    MsgBox "Analyse par segment generee !", vbInformation, "Segment"
End Sub


'================================================================================
'  RAPPORT DE SYNTHESE
'================================================================================
Sub GenererRapport()
    Application.ScreenUpdating = False

    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("Rapport_Auto").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Dim wsR As Worksheet
    Set wsR = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsR.Name = "Rapport_Auto"
    wsR.Tab.Color = RGB(219, 39, 119)
    wsR.ShowGridLines = False
    wsR.Columns("A").ColumnWidth = 5
    wsR.Columns("B").ColumnWidth = 85
    wsR.Columns("C").ColumnWidth = 5

    Dim rw As Integer: rw = 2

    wsR.Rows(rw).RowHeight = 45
    wsR.Range("A" & rw & ":C" & rw).Merge
    With wsR.Cells(rw, 1)
        .Value = "  RAPPORT DE SYNTHESE - SALES PERFORMANCE DASHBOARD"
        .Font.Name = "Segoe UI" : .Font.Size = 17 : .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(109, 40, 217)
        .HorizontalAlignment = xlLeft : .VerticalAlignment = xlCenter
    End With
    rw = rw + 1

    wsR.Rows(rw).RowHeight = 6
    wsR.Range("A" & rw & ":C" & rw).Merge
    wsR.Cells(rw, 1).Interior.Color = RGB(219, 39, 119)
    rw = rw + 2

    wsR.Rows(rw).RowHeight = 20
    wsR.Cells(rw, 2).Value = "Genere le : " & Format(Now(), "dddd dd mmmm yyyy a hh:mm")
    wsR.Cells(rw, 2).Font.Italic = True
    wsR.Cells(rw, 2).Font.Color = RGB(156, 163, 175)
    wsR.Cells(rw, 2).Font.Name = "Segoe UI"
    wsR.Cells(rw, 2).Font.Size = 9
    rw = rw + 2

    Call AjouterSectionRapport(wsR, rw, "1. INDICATEURS CLES", RGB(109, 40, 217)): rw = rw + 2
    Dim kl As Variant
    For Each kl In Array( _
        "  > Chiffre d affaires  :  $2,297,201", _
        "  > Profit total        :  $286,397", _
        "  > Marge moyenne       :  12.0%", _
        "  > Nb commandes        :  9,994")
        wsR.Rows(rw).RowHeight = 22
        wsR.Cells(rw, 2).Value = kl
        wsR.Cells(rw, 2).Font.Name = "Courier New"
        wsR.Cells(rw, 2).Font.Size = 10
        rw = rw + 1
    Next kl
    rw = rw + 1

    Call AjouterSectionRapport(wsR, rw, "2. PERFORMANCES PAR REGION", RGB(109, 40, 217)): rw = rw + 2
    For Each kl In Array( _
        "  West    : $725,458  |  Marge 14.9%  --> Leader du marche", _
        "  East    : $678,781  |  Marge 13.5%  --> Position solide", _
        "  Central : $501,240  |  Marge  7.9%  --> Zone critique - remises excessives", _
        "  South   : $391,722  |  Marge 11.9%  --> Potentiel sous-exploite")
        wsR.Rows(rw).RowHeight = 22
        wsR.Cells(rw, 2).Value = kl
        wsR.Cells(rw, 2).Font.Name = "Courier New"
        wsR.Cells(rw, 2).Font.Size = 10
        rw = rw + 1
    Next kl
    rw = rw + 1

    Call AjouterSectionRapport(wsR, rw, "3. RECOMMANDATIONS STRATEGIQUES", RGB(219, 39, 119)): rw = rw + 2
    Dim rec As Variant
    For Each rec In Array( _
        Array("[PRIORITE 1] Central : marge 7.9% - revoir politique de remises", RGB(239, 68, 68), True), _
        Array("[PRIORITE 2] Furniture : marge < 3% - revoir strategie tarifaire Tables", RGB(239, 68, 68), True), _
        Array("[OPPORTUNITE] Technology : marge 17.4% - investir davantage", RGB(16, 185, 129), False), _
        Array("[CROISSANCE] YoY 2017 : +20% CA - maintenir le momentum West", RGB(16, 185, 129), False), _
        Array("[RISQUE] Tables : -$17,725 profit net - envisager suppression gamme", RGB(239, 68, 68), True))
        wsR.Rows(rw).RowHeight = 22
        wsR.Cells(rw, 2).Value = "  " & rec(0)
        wsR.Cells(rw, 2).Font.Color = rec(1)
        wsR.Cells(rw, 2).Font.Bold = rec(2)
        wsR.Cells(rw, 2).Font.Name = "Segoe UI"
        wsR.Cells(rw, 2).Font.Size = 10
        rw = rw + 1
    Next rec

    rw = rw + 1
    wsR.Rows(rw).RowHeight = 6
    wsR.Range("A" & rw & ":C" & rw).Merge
    wsR.Cells(rw, 1).Interior.Color = RGB(219, 39, 119)
    rw = rw + 1
    wsR.Rows(rw).RowHeight = 20
    wsR.Cells(rw, 2).Value = "  Dashboard Sales Performance v3.0 - VBA Module Violet/Rose"
    wsR.Cells(rw, 2).Font.Italic = True
    wsR.Cells(rw, 2).Font.Color = RGB(156, 163, 175)
    wsR.Cells(rw, 2).Font.Size = 9

    Application.ScreenUpdating = True
    wsR.Activate
    MsgBox "Rapport genere !", vbInformation, "Rapport"
End Sub

Private Sub AjouterSectionRapport(ws As Worksheet, rw As Integer, titre As String, couleur As Long)
    ws.Rows(rw).RowHeight = 28
    ws.Range("A" & rw & ":C" & rw).Merge
    With ws.Cells(rw, 1)
        .Value = "  " & titre
        .Font.Name = "Segoe UI" : .Font.Size = 11 : .Font.Bold = True
        .Font.Color = RGB(255, 255, 255) : .Interior.Color = couleur
        .HorizontalAlignment = xlLeft : .VerticalAlignment = xlCenter
    End With
End Sub


'================================================================================
'  NAVIGATION VERS LES FEUILLES
'================================================================================
Sub NavVers(nomFeuille As String)
    If SheetExists(nomFeuille) Then
        ThisWorkbook.Sheets(nomFeuille).Activate
    Else
        MsgBox "Feuille introuvable : " & nomFeuille, vbExclamation
    End If
End Sub

Private Function SheetExists(n As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(n)
    SheetExists = Not ws Is Nothing
    On Error GoTo 0
End Function
