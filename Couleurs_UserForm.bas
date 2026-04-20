'================================================================================
'  BLOC COULEURS - A coller dans UserForm_Initialize
'  Juste apres la ligne : Call MettreAJourNavigation
'================================================================================

Private Sub AppliquerCouleurs()

    ' ---- USERFORM PRINCIPAL ----
    Me.BackColor = RGB(250, 248, 255)

    ' ---- MULTIPAGE ----
    mpg.BackColor = RGB(245, 240, 255)

    ' ================================================================
    ' PAGE 0 - ACCUEIL
    ' ================================================================
    lblWelcomeTitle.BackColor = RGB(250, 248, 255)
    lblWelcomeTitle.ForeColor = RGB(59, 7, 100)

    lblWelcomeSub.BackColor = RGB(250, 248, 255)
    lblWelcomeSub.ForeColor = RGB(156, 163, 175)

    ' Cadres stats
    frmStat1.BackColor = RGB(245, 240, 255)
    frmStat1.BorderColor = RGB(196, 181, 253)
    lblS1Val.BackColor = RGB(245, 240, 255)
    lblS1Val.ForeColor = RGB(109, 40, 217)
    lblS1Lbl.BackColor = RGB(245, 240, 255)
    lblS1Lbl.ForeColor = RGB(156, 163, 175)

    frmStat2.BackColor = RGB(245, 240, 255)
    frmStat2.BorderColor = RGB(196, 181, 253)
    lblS2Val.BackColor = RGB(245, 240, 255)
    lblS2Val.ForeColor = RGB(219, 39, 119)
    lblS2Lbl.BackColor = RGB(245, 240, 255)
    lblS2Lbl.ForeColor = RGB(156, 163, 175)

    frmStat3.BackColor = RGB(245, 240, 255)
    frmStat3.BorderColor = RGB(196, 181, 253)
    lblS3Val.BackColor = RGB(245, 240, 255)
    lblS3Val.ForeColor = RGB(109, 40, 217)
    lblS3Lbl.BackColor = RGB(245, 240, 255)
    lblS3Lbl.ForeColor = RGB(156, 163, 175)

    ' ================================================================
    ' PAGE 1 - FILTRES
    ' ================================================================
    lblFTitle.BackColor = RGB(245, 240, 255)
    lblFTitle.ForeColor = RGB(59, 7, 100)

    lblFSub.BackColor = RGB(245, 240, 255)
    lblFSub.ForeColor = RGB(156, 163, 175)

    lblFReg.BackColor = RGB(245, 240, 255)
    lblFReg.ForeColor = RGB(109, 40, 217)

    lblFCat.BackColor = RGB(245, 240, 255)
    lblFCat.ForeColor = RGB(109, 40, 217)

    lblFYr.BackColor = RGB(245, 240, 255)
    lblFYr.ForeColor = RGB(109, 40, 217)

    ' ComboBoxes
    cmbRegion.BackColor   = RGB(255, 255, 255)
    cmbRegion.ForeColor   = RGB(59, 7, 100)

    cmbCategory.BackColor = RGB(255, 255, 255)
    cmbCategory.ForeColor = RGB(59, 7, 100)

    cmbYear.BackColor     = RGB(255, 255, 255)
    cmbYear.ForeColor     = RGB(59, 7, 100)

    ' Boutons filtres
    btnAppliquer.BackColor = RGB(109, 40, 217)
    btnAppliquer.ForeColor = RGB(255, 255, 255)

    btnReset.BackColor = RGB(156, 163, 175)
    btnReset.ForeColor = RGB(255, 255, 255)

    ' ================================================================
    ' PAGE 2 - KPI
    ' ================================================================
    lblFilterActif.BackColor = RGB(245, 240, 255)
    lblFilterActif.ForeColor = RGB(219, 39, 119)

    ' Carte KPI 1 - Sales (violet)
    frmKPI1.BackColor = RGB(109, 40, 217)
    lblKLbl1.BackColor = RGB(109, 40, 217)
    lblKLbl1.ForeColor = RGB(237, 233, 254)
    lblSales.BackColor = RGB(109, 40, 217)
    lblSales.ForeColor = RGB(255, 255, 255)
    lblSalesSub.BackColor = RGB(109, 40, 217)
    lblSalesSub.ForeColor = RGB(237, 233, 254)

    ' Carte KPI 2 - Profit (rose)
    frmKPI2.BackColor = RGB(219, 39, 119)
    lblKLbl2.BackColor = RGB(219, 39, 119)
    lblKLbl2.ForeColor = RGB(252, 231, 243)
    lblProfit.BackColor = RGB(219, 39, 119)
    lblProfit.ForeColor = RGB(255, 255, 255)
    lblProfitSub.BackColor = RGB(219, 39, 119)
    lblProfitSub.ForeColor = RGB(252, 231, 243)

    ' Carte KPI 3 - Marge (violet fonce)
    frmKPI3.BackColor = RGB(124, 58, 237)
    lblKLbl3.BackColor = RGB(124, 58, 237)
    lblKLbl3.ForeColor = RGB(237, 233, 254)
    lblMarge.BackColor = RGB(124, 58, 237)
    lblMarge.ForeColor = RGB(255, 255, 255)
    lblMargeSub.BackColor = RGB(124, 58, 237)
    lblMargeSub.ForeColor = RGB(237, 233, 254)

    ' Carte KPI 4 - Commandes (rose fonce)
    frmKPI4.BackColor = RGB(190, 24, 93)
    lblKLbl4.BackColor = RGB(190, 24, 93)
    lblKLbl4.ForeColor = RGB(253, 242, 248)
    lblOrders.BackColor = RGB(190, 24, 93)
    lblOrders.ForeColor = RGB(255, 255, 255)
    lblOrdersSub.BackColor = RGB(190, 24, 93)
    lblOrdersSub.ForeColor = RGB(253, 242, 248)

    ' ================================================================
    ' PAGE 3 - ACTIONS
    ' ================================================================
    lblATitle.BackColor = RGB(245, 240, 255)
    lblATitle.ForeColor = RGB(59, 7, 100)

    lblASub.BackColor = RGB(245, 240, 255)
    lblASub.ForeColor = RGB(156, 163, 175)

    btnMaj.BackColor = RGB(109, 40, 217)
    btnMaj.ForeColor = RGB(255, 255, 255)

    btnPDF.BackColor = RGB(219, 39, 119)
    btnPDF.ForeColor = RGB(255, 255, 255)

    btnSeg.BackColor = RGB(124, 58, 237)
    btnSeg.ForeColor = RGB(255, 255, 255)

    btnRap.BackColor = RGB(190, 24, 93)
    btnRap.ForeColor = RGB(255, 255, 255)

    ' ================================================================
    ' PAGE 4 - NAVIGATION
    ' ================================================================
    lblNTitle.BackColor = RGB(245, 240, 255)
    lblNTitle.ForeColor = RGB(59, 7, 100)

    lblNSub.BackColor = RGB(245, 240, 255)
    lblNSub.ForeColor = RGB(196, 181, 253)

    btnNavDash.BackColor  = RGB(109, 40, 217)
    btnNavDash.ForeColor  = RGB(255, 255, 255)

    btnNavReg.BackColor   = RGB(124, 58, 237)
    btnNavReg.ForeColor   = RGB(255, 255, 255)

    btnNavCat.BackColor   = RGB(219, 39, 119)
    btnNavCat.ForeColor   = RGB(255, 255, 255)

    btnNavSub.BackColor   = RGB(190, 24, 93)
    btnNavSub.ForeColor   = RGB(255, 255, 255)

    btnNavTrend.BackColor = RGB(109, 40, 217)
    btnNavTrend.ForeColor = RGB(255, 255, 255)

    btnNavTop.BackColor   = RGB(124, 58, 237)
    btnNavTop.ForeColor   = RGB(255, 255, 255)

    ' ================================================================
    ' CONTROLES PERMANENTS (Precedent / Suivant / Fermer / Page)
    ' ================================================================
    btnPrev.BackColor = RGB(245, 240, 255)
    btnPrev.ForeColor = RGB(109, 40, 217)

    btnNext.BackColor = RGB(109, 40, 217)
    btnNext.ForeColor = RGB(255, 255, 255)

    btnFermer.BackColor = RGB(219, 39, 119)
    btnFermer.ForeColor = RGB(255, 255, 255)

    lblPage.BackColor = RGB(250, 248, 255)
    lblPage.ForeColor = RGB(196, 181, 253)

End Sub
