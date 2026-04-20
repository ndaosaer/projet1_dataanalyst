'================================================================================
'  CODE DU USERFORM : frmMultiPage
'
'  ETAPE 1 - CREER LE USERFORM dans VBE :
'    Alt+F11 > Insertion > UserForm
'    Renommer : (Name) = frmMultiPage
'    Caption   = "Sales Performance Dashboard"
'    Width     = 450, Height = 600
'    BackColor = &H00FFF8FA (blanc rose)
'
'  ETAPE 2 - CREER LES CONTROLES (dans l'ordre) :
'
'  === FRAME IMAGE (cadre en haut, present sur toutes les pages via MultiPage) ===
'  Image         : Name=imgHero, L=0 T=0 W=448 H=170, PictureSizeMode=1
'
'  === MULTIPAGE (contenu des 5 pages) ===
'  MultiPage     : Name=mpg, L=0 T=170 W=448 H=340
'                  Pages : "Accueil" "Filtres" "KPI" "Actions" "Navigation"
'
'  --- PAGE 0 : ACCUEIL ---
'  Label  : Name=lblWelcomeTitle, Caption="Bienvenue", Font 15 Bold, ForeColor=#3b0764
'  Label  : Name=lblWelcomeSub,   Caption="Tableau de bord interactif des ventes", Font 10, ForeColor=#9ca3af
'  Frame  : Name=frmStat1, Caption="", L=10 T=60 W=200 H=55, BorderColor=#f0ebff
'    Label  : Name=lblS1Val,  Caption="$2,297,201", Font 14 Bold, ForeColor=#7c3aed
'    Label  : Name=lblS1Lbl,  Caption="Chiffre d affaires total", Font 8, ForeColor=#9ca3af
'  Frame  : Name=frmStat2, Caption="", L=220 T=60 W=200 H=55, BorderColor=#f0ebff
'    Label  : Name=lblS2Val,  Caption="9,994 commandes", Font 12 Bold, ForeColor=#db2777
'    Label  : Name=lblS2Lbl,  Caption="4 ans . 4 regions . 3 categories", Font 8, ForeColor=#9ca3af
'  Frame  : Name=frmStat3, Caption="", L=10 T=125 W=410 H=55, BorderColor=#f0ebff
'    Label  : Name=lblS3Val,  Caption="12.0% marge moy.  |  Best region : West 14.9%", Font 10 Bold, ForeColor=#7c3aed
'    Label  : Name=lblS3Lbl,  Caption="Donnees 2014-2017 - Sample Superstore Dataset", Font 8, ForeColor=#9ca3af
'
'  --- PAGE 1 : FILTRES ---
'  Label    : Name=lblFTitle,    Caption="Configurer les filtres", Font 12 Bold, ForeColor=#3b0764
'  Label    : Name=lblFSub,      Caption="Les KPI se mettent a jour automatiquement", Font 9, ForeColor=#9ca3af
'  Label    : Name=lblFReg,      Caption="Region", Font 9 Bold, ForeColor=#7c3aed
'  ComboBox : Name=cmbRegion,    L=10 T=90 W=200 H=22
'  Label    : Name=lblFCat,      Caption="Categorie", Font 9 Bold, ForeColor=#7c3aed
'  ComboBox : Name=cmbCategory,  L=10 T=135 W=200 H=22
'  Label    : Name=lblFYr,       Caption="Annee", Font 9 Bold, ForeColor=#7c3aed
'  ComboBox : Name=cmbYear,      L=10 T=180 W=120 H=22
'  CommandButton : Name=btnAppliquer, Caption="Appliquer", L=10 T=220 W=130 H=28
'                  BackColor=#7c3aed, ForeColor=#fff, Font 9 Bold
'  CommandButton : Name=btnReset,     Caption="Reinitialiser", L=155 T=220 W=130 H=28
'                  BackColor=#9ca3af, ForeColor=#fff, Font 9 Bold
'
'  --- PAGE 2 : KPI ---
'  Label : Name=lblFilterActif,  Caption="Toutes regions", Font 9 Italic, ForeColor=#db2777
'  Frame : Name=frmKPI1, L=10 T=30 W=195 H=70, BackColor=#7c3aed, BorderStyle=0
'    Label : Name=lblKLbl1,  Caption="TOTAL SALES", Font 8 Bold, ForeColor=#ede9fe
'    Label : Name=lblSales,  Caption="$2,297,201", Font 18 Bold, ForeColor=#fff
'    Label : Name=lblSalesSub, Caption="9,994 commandes", Font 8, ForeColor=#ede9fe
'  Frame : Name=frmKPI2, L=220 T=30 W=195 H=70, BackColor=#db2777, BorderStyle=0
'    Label : Name=lblKLbl2,  Caption="TOTAL PROFIT", Font 8 Bold, ForeColor=#fce7f3
'    Label : Name=lblProfit, Caption="$286,397", Font 18 Bold, ForeColor=#fff
'    Label : Name=lblProfitSub, Caption="Marge 12.0%", Font 8, ForeColor=#fce7f3
'  Frame : Name=frmKPI3, L=10 T=115 W=195 H=70, BackColor=#6d28d9, BorderStyle=0
'    Label : Name=lblKLbl3,  Caption="MARGE MOY.", Font 8 Bold, ForeColor=#ede9fe
'    Label : Name=lblMarge,  Caption="12.0%", Font 18 Bold, ForeColor=#fff
'    Label : Name=lblMargeSub, Caption="Indicateur de rentabilite", Font 8, ForeColor=#ede9fe
'  Frame : Name=frmKPI4, L=220 T=115 W=195 H=70, BackColor=#be185d, BorderStyle=0
'    Label : Name=lblKLbl4,  Caption="COMMANDES", Font 8 Bold, ForeColor=#fdf2f8
'    Label : Name=lblOrders, Caption="9,994", Font 18 Bold, ForeColor=#fff
'    Label : Name=lblOrdersSub, Caption="4 annees . 4 regions", Font 8, ForeColor=#fdf2f8
'
'  --- PAGE 3 : ACTIONS ---
'  Label : Name=lblATitle, Caption="Actions disponibles", Font 12 Bold, ForeColor=#3b0764
'  Label : Name=lblASub,   Caption="Cliquez pour executer une action", Font 9, ForeColor=#9ca3af
'  CommandButton : Name=btnMaj,    Caption="Mettre a jour les KPI", L=10 T=65 W=200 H=38
'                  BackColor=#7c3aed, ForeColor=#fff, Font 10 Bold
'  CommandButton : Name=btnPDF,    Caption="Exporter en PDF", L=220 T=65 W=200 H=38
'                  BackColor=#db2777, ForeColor=#fff, Font 10 Bold
'  CommandButton : Name=btnSeg,    Caption="Analyse par segment", L=10 T=115 W=200 H=38
'                  BackColor=#6d28d9, ForeColor=#fff, Font 10 Bold
'  CommandButton : Name=btnRap,    Caption="Rapport de synthese", L=220 T=115 W=200 H=38
'                  BackColor=#be185d, ForeColor=#fff, Font 10 Bold
'
'  --- PAGE 4 : NAVIGATION ---
'  Label : Name=lblNTitle, Caption="Acces rapide aux feuilles", Font 12 Bold, ForeColor=#3b0764
'  CommandButton : Name=btnNavDash, Caption="Dashboard",        L=10  T=50 W=130 H=36, BackColor=#7c3aed, ForeColor=#fff
'  CommandButton : Name=btnNavReg,  Caption="By Region",        L=155 T=50 W=130 H=36, BackColor=#6d28d9, ForeColor=#fff
'  CommandButton : Name=btnNavCat,  Caption="By Category",      L=300 T=50 W=130 H=36, BackColor=#db2777, ForeColor=#fff
'  CommandButton : Name=btnNavSub,  Caption="By Sub-Category",  L=10  T=98 W=130 H=36, BackColor=#be185d, ForeColor=#fff
'  CommandButton : Name=btnNavTrend,Caption="Trends",           L=155 T=98 W=130 H=36, BackColor=#7c3aed, ForeColor=#fff
'  CommandButton : Name=btnNavTop,  Caption="Top 10",           L=300 T=98 W=130 H=36, BackColor=#6d28d9, ForeColor=#fff
'  Label : Name=lblNSub, Caption="Superstore Dataset . VBA Dashboard v3.0", Font 8 Italic, ForeColor=#c4b5fd
'
'  === CONTROLES HORS MULTIPAGE (toujours visibles) ===
'  Label : Name=lblPage,     Caption="1 / 5", L=190 T=520 W=60 H=16, Font 9, ForeColor=#c4b5fd, TextAlign=2
'  CommandButton : Name=btnPrev, Caption="< Precedent", L=10  T=515 W=110 H=28, BackColor=#f5f0ff, ForeColor=#7c3aed
'  CommandButton : Name=btnNext, Caption="Suivant >",   L=320 T=515 W=110 H=28, BackColor=#7c3aed, ForeColor=#fff
'  CommandButton : Name=btnFermer, Caption="Fermer", L=195 T=555 W=60 H=20, BackColor=#db2777, ForeColor=#fff, Font 8
'
'================================================================================
Option Explicit

Private curPage As Integer

Private Sub UserForm_Initialize()
    curPage = 0
    mpg.Value = 0

    ' Charger les combos depuis les donnees
    Module_Dashboard_V3.RemplirCombos Me

    ' Afficher les KPI globaux au demarrage
    Module_Dashboard_V3.CalculerEtAfficherKPI Me, "Toutes", "Toutes", "Toutes"

    ' Etat initial des boutons de navigation
    Call MettreAJourNavigation
End Sub


'--- Navigation entre pages ---
Private Sub btnNext_Click()
    If curPage < 4 Then
        curPage = curPage + 1
        mpg.Value = curPage
        Call MettreAJourNavigation
    Else
        Unload Me
    End If
End Sub

Private Sub btnPrev_Click()
    If curPage > 0 Then
        curPage = curPage - 1
        mpg.Value = curPage
        Call MettreAJourNavigation
    End If
End Sub

Private Sub MettreAJourNavigation()
    lblPage.Caption = (curPage + 1) & " / 5"
    btnPrev.Visible = (curPage > 0)
    If curPage = 4 Then
        btnNext.Caption = "Fermer"
        btnNext.BackColor = RGB(219, 39, 119)
    Else
        btnNext.Caption = "Suivant >"
        btnNext.BackColor = RGB(124, 58, 237)
    End If
End Sub


'--- PAGE 1 : FILTRES ---
Private Sub btnAppliquer_Click()
    Dim r As String, c As String, y As String
    r = cmbRegion.Value
    c = cmbCategory.Value
    y = cmbYear.Value
    Module_Dashboard_V3.CalculerEtAfficherKPI Me, r, c, y
    Module_Dashboard_V3.AppliquerFiltre r, c, y
    MsgBox "Filtre applique !" & vbCrLf & _
           "Region : " & r & vbCrLf & _
           "Categorie : " & c & vbCrLf & _
           "Annee : " & y, vbInformation, "Filtre actif"
End Sub

Private Sub btnReset_Click()
    Module_Dashboard_V3.ReinitialiserFiltres Me
End Sub

' Recalcul en temps reel quand on change un filtre
Private Sub cmbRegion_Change()
    Module_Dashboard_V3.CalculerEtAfficherKPI Me, _
        cmbRegion.Value, cmbCategory.Value, cmbYear.Value
End Sub

Private Sub cmbCategory_Change()
    Module_Dashboard_V3.CalculerEtAfficherKPI Me, _
        cmbRegion.Value, cmbCategory.Value, cmbYear.Value
End Sub

Private Sub cmbYear_Change()
    Module_Dashboard_V3.CalculerEtAfficherKPI Me, _
        cmbRegion.Value, cmbCategory.Value, cmbYear.Value
End Sub


'--- PAGE 3 : ACTIONS ---
Private Sub btnMaj_Click()
    Module_Dashboard_V3.CalculerEtAfficherKPI Me, _
        cmbRegion.Value, cmbCategory.Value, cmbYear.Value
    MsgBox "KPI mis a jour !", vbInformation, "Dashboard"
End Sub

Private Sub btnPDF_Click()
    Module_Dashboard_V3.ExporterPDF
End Sub

Private Sub btnSeg_Click()
    Module_Dashboard_V3.AnalyseParSegment
End Sub

Private Sub btnRap_Click()
    Module_Dashboard_V3.GenererRapport
End Sub


'--- PAGE 4 : NAVIGATION ---
Private Sub btnNavDash_Click()
    Module_Dashboard_V3.NavVers "Dashboard"
End Sub

Private Sub btnNavReg_Click()
    Module_Dashboard_V3.NavVers "Performance by Region"
End Sub

Private Sub btnNavCat_Click()
    Module_Dashboard_V3.NavVers "Performance by Category"
End Sub

Private Sub btnNavSub_Click()
    Module_Dashboard_V3.NavVers "Performance by Subcategory"
End Sub

Private Sub btnNavTrend_Click()
    Module_Dashboard_V3.NavVers "Monthly sales trends"
End Sub

Private Sub btnNavTop_Click()
    Module_Dashboard_V3.NavVers "Top10_Produits"
End Sub


'--- FERMER ---
Private Sub btnFermer_Click()
    Unload Me
End Sub
