Attribute VB_Name = "Module4"
Option Explicit

' Nom général de la feuille catalogue
Private Const FEUILLE_ACTIFS As String = "Base_Actifs"
Private Const FEUILLE_COURS As String = "Base_Cours"

Private mTickerForce As String
Private mNomForce As String

'"CHARGER DONNÉES"
 Sub ImporterReferentielExterne()
    Dim cheminFichier As Variant
    Dim wbExterne As Workbook
    Dim wsCours As Worksheet, wsActifs As Worksheet
    Dim wsSrc As Worksheet
    Dim ligneEntete As Long
    Dim aImporteCours As Boolean, aImporteActifs As Boolean
    cheminFichier = Application.GetOpenFilename( _
        "Fichiers Excel ou CSV (*.xlsx; *.xlsm; *.xls; *.csv), *.xlsx; *.xlsm; *.xls; *.csv", , _
        "Sélectionner la base de données boursières")
    If cheminFichier = False Then Exit Sub
    On Error GoTo GestionErreur
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    ' Récupérer les onglets cibles
    Set wsCours = ObtenirOuCreerFeuille(FEUILLE_COURS)
    Set wsActifs = ObtenirOuCreerFeuille(FEUILLE_ACTIFS)
    Set wbExterne = Workbooks.Open(Filename:=cheminFichier, ReadOnly:=True)
    ' Parcourir tous les onglets
    For Each wsSrc In wbExterne.Worksheets
        ligneEntete = TrouverLigneEntete(wsSrc)
        If ligneEntete > 0 Then
            If EstFeuilleCours(wsSrc, ligneEntete) Then
                Call ImporterFeuilleCours(wsSrc, wsCours, ligneEntete, Not aImporteCours)
                aImporteCours = True
            ElseIf EstFeuilleActifs(wsSrc, ligneEntete) Then
                Call ImporterFeuilleActifs(wsSrc, wsActifs, ligneEntete, Not aImporteActifs)
                aImporteActifs = True
            End If
        End If
    Next wsSrc
    wbExterne.Close SaveChanges:=False
    If Not aImporteCours And Not aImporteActifs Then
        MsgBox "Aucune table reconnue (Ticker / Date / Close ou Ticker / Nom / Nature / Secteur) dans ce fichier.", _
               vbExclamation, "Format non reconnu"
        GoTo FinPropre
    End If
    ' Compléter Base_Actifs si des tickers de Base_Cours
    If aImporteCours Then
        Call SynchroniserNouveauxTickersVersActifs(wsCours, wsActifs)
    End If
    ' Actualiser le TCD caché et les 3 segments
    Call ActualiserTCDEtSegments(wsActifs)
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Call ActualiserDashboardAccueil
    Application.ScreenUpdating = True
    MsgBox "Base de données importée dans '" & FEUILLE_ACTIFS & "' et '" & FEUILLE_COURS & "', TCD et segments mis à jour !", _
           vbInformation, "Importation réussie"
    Exit Sub
GestionErreur:
    If Not wbExterne Is Nothing Then wbExterne.Close SaveChanges:=False
    MsgBox "Erreur lors de l'importation (" & Err.Number & ") : " & Err.Description, _
           vbCritical, "Erreur d'importation"
FinPropre:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

'SECURITE QUI CREE LES FEUILLES BASE_ACTIFS ET BASE_COURS
Private Function ObtenirOuCreerFeuille(ByVal nomFeuille As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(nomFeuille)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = nomFeuille
        ws.Visible = xlSheetHidden
    End If
    Set ObtenirOuCreerFeuille = ws
End Function

'DÉTECTION ET IMPORT DES DONNÉES
Private Function TrouverLigneEntete(ByVal ws As Worksheet) As Long
    Dim r As Long, c As Long, lastCol As Long
    Dim valCell As String
    For r = 1 To 10
        lastCol = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
        For c = 1 To Application.WorksheetFunction.Min(lastCol, 20)
            valCell = LCase(Trim(CStr(ws.Cells(r, c).Value)))
            If valCell = "ticker" Or valCell = "symbol" Or valCell = "symbole" Then
                TrouverLigneEntete = r
                Exit Function
            End If
        Next c
    Next r
    TrouverLigneEntete = 0
End Function

Private Function EstFeuilleCours(ByVal ws As Worksheet, ByVal ligneEntete As Long) As Boolean
    Dim c As Long, lastCol As Long, txt As String
    Dim aDate As Boolean, aClose As Boolean
    lastCol = ws.Cells(ligneEntete, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        txt = LCase(Trim(CStr(ws.Cells(ligneEntete, c).Value)))
        If txt = "date" Then aDate = True
        If txt = "close" Or txt = "cloture" Or txt = "clôture" Then aClose = True
    Next c
    EstFeuilleCours = (aDate And aClose) And (ws.Cells(ws.Rows.Count, 1).End(xlUp).Row > ligneEntete)
End Function

Private Function EstFeuilleActifs(ByVal ws As Worksheet, ByVal ligneEntete As Long) As Boolean
    Dim c As Long, lastCol As Long, txt As String
    Dim aInfo As Boolean, aClose As Boolean
    lastCol = ws.Cells(ligneEntete, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        txt = LCase(Trim(CStr(ws.Cells(ligneEntete, c).Value)))
        If txt = "nom" Or txt = "name" Or txt = "secteur" Or txt = "sector" Or txt = "nature" Then aInfo = True
        If txt = "close" Or txt = "cloture" Or txt = "clôture" Then aClose = True
    Next c
    EstFeuilleActifs = aInfo And (Not aClose) And (ws.Cells(ws.Rows.Count, 1).End(xlUp).Row > ligneEntete)
End Function

Private Sub ImporterFeuilleCours(ByVal wsSrc As Worksheet, ByVal wsDest As Worksheet, _
                                 ByVal ligneEntete As Long, ByVal remplacer As Boolean)
    Dim colTicker As Long, colDate As Long, colOpen As Long, colHigh As Long
    Dim colLow As Long, colClose As Long, colVol As Long
    Dim lastCol As Long, lastRow As Long, c As Long, r As Long, nbLignes As Long
    Dim ligneDepart As Long, txt As String
    Dim arrSrc As Variant, arrDest() As Variant
    lastCol = wsSrc.Cells(ligneEntete, wsSrc.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        txt = LCase(Trim(CStr(wsSrc.Cells(ligneEntete, c).Value)))
        Select Case txt
            Case "ticker", "symbol", "symbole": colTicker = c
            Case "date": colDate = c
            Case "open", "ouverture": colOpen = c
            Case "high", "haut": colHigh = c
            Case "low", "bas": colLow = c
            Case "close", "cloture", "clôture": colClose = c
            Case "volume", "vol": colVol = c
        End Select
    Next c
    If colTicker = 0 Then colTicker = 1
    If colDate = 0 Then colDate = 2
    If colOpen = 0 Then colOpen = 3
    If colHigh = 0 Then colHigh = 4
    If colLow = 0 Then colLow = 5
    If colClose = 0 Then colClose = 6
    If colVol = 0 Then colVol = 7
    lastRow = wsSrc.Cells(wsSrc.Rows.Count, colTicker).End(xlUp).Row
    If remplacer Then
        wsDest.Cells.ClearContents
        wsDest.Range("A1:G1").Value = Array("Ticker", "Date", "Open", "High", "Low", "Close", "Volume")
        ligneDepart = 2
    Else
        ligneDepart = wsDest.Cells(wsDest.Rows.Count, 1).End(xlUp).Row + 1
    End If
    nbLignes = lastRow - ligneEntete
    If nbLignes <= 0 Then Exit Sub
    arrSrc = wsSrc.Range(wsSrc.Cells(ligneEntete + 1, 1), wsSrc.Cells(lastRow, lastCol)).Value
    ReDim arrDest(1 To nbLignes, 1 To 7)
    For r = 1 To nbLignes
        arrDest(r, 1) = Trim(CStr(arrSrc(r, colTicker)))
        arrDest(r, 2) = arrSrc(r, colDate)
        If colOpen <= lastCol Then arrDest(r, 3) = arrSrc(r, colOpen)
        If colHigh <= lastCol Then arrDest(r, 4) = arrSrc(r, colHigh)
        If colLow <= lastCol Then arrDest(r, 5) = arrSrc(r, colLow)
        If colClose <= lastCol Then arrDest(r, 6) = arrSrc(r, colClose)
        If colVol <= lastCol Then arrDest(r, 7) = arrSrc(r, colVol)
    Next r
    wsDest.Range("A" & ligneDepart).Resize(nbLignes, 7).Value = arrDest
End Sub

Private Sub ImporterFeuilleActifs(ByVal wsSrc As Worksheet, ByVal wsDest As Worksheet, _
                                  ByVal ligneEntete As Long, ByVal remplacer As Boolean)
    Dim colTicker As Long, colNom As Long, colNature As Long, colSecteur As Long
    Dim lastCol As Long, lastRow As Long, c As Long, r As Long, nbLignes As Long
    Dim ligneDepart As Long, txt As String, natureDefaut As String
    Dim arrSrc As Variant, arrDest() As Variant
    'Nature par défaut "Indice"
    If LCase(wsSrc.Name) Like "*indice*" Then
        natureDefaut = "Indice"
    Else
        natureDefaut = "Action"
    End If
    lastCol = wsSrc.Cells(ligneEntete, wsSrc.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        txt = LCase(Trim(CStr(wsSrc.Cells(ligneEntete, c).Value)))
        Select Case txt
            Case "ticker", "symbol", "symbole": colTicker = c
            Case "nom", "name", "entreprise", "company", "indice": colNom = c
            Case "nature", "type", "categorie", "catégorie": colNature = c
            Case "secteur", "sector": colSecteur = c
        End Select
    Next c
    If colTicker = 0 Then colTicker = 1
    If colNom = 0 Then colNom = 2
    If colNature = 0 Then colNature = 3
    If colSecteur = 0 Then colSecteur = 4
    lastRow = wsSrc.Cells(wsSrc.Rows.Count, colTicker).End(xlUp).Row
    If remplacer Then
        If wsDest.ListObjects.Count > 0 Then
            If Not wsDest.ListObjects(1).DataBodyRange Is Nothing Then
                wsDest.ListObjects(1).DataBodyRange.ClearContents
            End If
        Else
            wsDest.Cells.ClearContents
        End If
        wsDest.Range("A1:D1").Value = Array("Ticker", "Nom", "Nature", "Secteur")
        ligneDepart = 2
    Else
        ligneDepart = wsDest.Cells(wsDest.Rows.Count, 1).End(xlUp).Row + 1
    End If
    nbLignes = lastRow - ligneEntete
    If nbLignes <= 0 Then Exit Sub
    arrSrc = wsSrc.Range(wsSrc.Cells(ligneEntete + 1, 1), wsSrc.Cells(lastRow, lastCol)).Value
    ReDim arrDest(1 To nbLignes, 1 To 4)
    For r = 1 To nbLignes
        arrDest(r, 1) = Trim(CStr(arrSrc(r, colTicker)))
        arrDest(r, 2) = IIf(colNom <= lastCol And Trim(CStr(arrSrc(r, colNom))) <> "", Trim(CStr(arrSrc(r, colNom))), arrDest(r, 1))
        If colNature <= lastCol And Trim(CStr(arrSrc(r, colNature))) <> "" Then
            arrDest(r, 3) = Trim(CStr(arrSrc(r, colNature)))
        ElseIf Left(arrDest(r, 1), 1) = "^" Then
            arrDest(r, 3) = "Indice"
        Else
            arrDest(r, 3) = natureDefaut
        End If
        arrDest(r, 4) = IIf(colSecteur <= lastCol And Trim(CStr(arrSrc(r, colSecteur))) <> "", Trim(CStr(arrSrc(r, colSecteur))), IIf(arrDest(r, 3) = "Indice", "Indice", "Non classé"))
    Next r
    wsDest.Range("A" & ligneDepart).Resize(nbLignes, 4).Value = arrDest
End Sub

Private Sub SynchroniserNouveauxTickersVersActifs(ByVal wsCours As Worksheet, ByVal wsActifs As Worksheet)
    Dim dictExistants As Object
    Dim derniereAct As Long, derniereCours As Long, i As Long
    Dim tkr As String, nat As String
    Set dictExistants = CreateObject("Scripting.Dictionary")
    derniereAct = wsActifs.Cells(wsActifs.Rows.Count, 1).End(xlUp).Row
    If derniereAct < 1 Or Trim(CStr(wsActifs.Range("A1").Value)) = "" Then
        wsActifs.Range("A1:D1").Value = Array("Ticker", "Nom", "Nature", "Secteur")
        derniereAct = 1
    End If
    For i = 2 To derniereAct
        tkr = Trim(CStr(wsActifs.Cells(i, 1).Value))
        If tkr <> "" And Not dictExistants.Exists(tkr) Then dictExistants.Add tkr, True
    Next i
    derniereCours = wsCours.Cells(wsCours.Rows.Count, 1).End(xlUp).Row
    For i = 2 To derniereCours
        tkr = Trim(CStr(wsCours.Cells(i, 1).Value))
        If tkr <> "" And Not dictExistants.Exists(tkr) Then
            dictExistants.Add tkr, True
            derniereAct = derniereAct + 1
            nat = IIf(Left(tkr, 1) = "^", "Indice", "Action")
            wsActifs.Cells(derniereAct, 1).Value = tkr
            wsActifs.Cells(derniereAct, 2).Value = tkr
            wsActifs.Cells(derniereAct, 3).Value = nat
            wsActifs.Cells(derniereAct, 4).Value = IIf(nat = "Indice", "Indice", "Non classé")
        End If
    Next i
End Sub

'MISE À JOUR AUTOMATIQUE DU TCD ET DES SEGMENTS

 Sub ActualiserTCDEtSegments(ByVal wsActifs As Worksheet)
    Dim wsTCD As Worksheet
    Dim pt As PivotTable
    Dim sc As SlicerCache
    Dim derniereLigne As Long
    derniereLigne = wsActifs.Cells(wsActifs.Rows.Count, 1).End(xlUp).Row
    If derniereLigne < 2 Then derniereLigne = 2
    If wsActifs.ListObjects.Count > 0 Then
        wsActifs.ListObjects(1).Resize wsActifs.Range("A1:D" & derniereLigne)
    End If
    Set wsTCD = ThisWorkbook.Sheets("TCD_Filtres")
    If wsTCD.PivotTables.Count > 0 Then
        Set pt = wsTCD.PivotTables(1)
        If wsActifs.ListObjects.Count > 0 Then
            pt.SourceData = wsActifs.ListObjects(1).Name
        Else
            pt.SourceData = "'" & wsActifs.Name & "'!R1C1:R" & derniereLigne & "C4"
        End If
        For Each sc In ThisWorkbook.SlicerCaches
            sc.ClearManualFilter
        Next sc
        pt.PivotCache.Refresh
        pt.RefreshTable
    End If
End Sub

'NAVIGATION, RÉINITIALISATION ET DASHBOARD ACCUEIL
 Sub ReinitialiserFiltres()
    Dim sc As SlicerCache
    mTickerForce = ""
    mNomForce = ""
    Application.EnableEvents = False
    For Each sc In ThisWorkbook.SlicerCaches
        sc.ClearManualFilter
    Next sc
    ThisWorkbook.Sheets("TCD_Filtres").PivotTables(1).RefreshTable
    Application.EnableEvents = True
    Call ActualiserDashboardAccueil
End Sub

 Sub RetourAccueil()
    Dim ws2 As Worksheet
    Dim ligneAct As Long
    mTickerForce = ""
    mNomForce = ""
    If ActiveSheet.Name = "Feuil2" Then
        Set ws2 = ThisWorkbook.Sheets("Feuil2")
        ligneAct = ActiveCell.Row
        If ligneAct >= 5 And ligneAct <= 100 And Trim(CStr(ws2.Cells(ligneAct, 5).Value)) <> "" Then
            mTickerForce = Trim(CStr(ws2.Cells(ligneAct, 5).Value))
            mNomForce = Trim(CStr(ws2.Cells(ligneAct, 6).Value))
        End If
    End If
    ThisWorkbook.Sheets("Acceuil").Activate
    ThisWorkbook.Sheets("Acceuil").Range("A1").Select
    Call ActualiserDashboardAccueil
End Sub

 Sub ActualiserDashboardAccueil()
    Dim wsAcc As Worksheet, wsTCD As Worksheet, wsCours As Worksheet, wsActifs As Worksheet, wsCalc As Worksheet
    Dim derniereTCD As Long, derniereCours As Long, i As Long
    Dim tickerChoisi As String, nomChoisi As String
    Dim tkrCandidat As String
    Dim datesArr() As Date, prixArr() As Double
    Dim nbPts As Long, prixVal As Double
    Set wsAcc = ThisWorkbook.Sheets("Acceuil")
    Set wsTCD = ThisWorkbook.Sheets("TCD_Filtres")
    Set wsCours = ThisWorkbook.Sheets(FEUILLE_COURS)
    Set wsActifs = ObtenirOuCreerFeuille(FEUILLE_ACTIFS)
    On Error Resume Next
    Set wsCalc = ThisWorkbook.Sheets("Calc_Graph")
    On Error GoTo 0
    If wsCalc Is Nothing Then
        Set wsCalc = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsCalc.Name = "Calc_Graph"
    End If
    wsCalc.Visible = xlSheetVeryHidden
    tickerChoisi = ""
    If mTickerForce <> "" Then
        If TickerExisteDansBaseCours(wsCours, mTickerForce) Then
            tickerChoisi = mTickerForce
            nomChoisi = IIf(mNomForce <> "", mNomForce, NomDeTickerAccueil(wsActifs, tickerChoisi))
        End If
        mTickerForce = ""
        mNomForce = ""
    End If
    If tickerChoisi = "" Then
        derniereTCD = wsTCD.Cells(wsTCD.Rows.Count, 1).End(xlUp).Row
        For i = 1 To derniereTCD
            tkrCandidat = Trim(CStr(wsTCD.Cells(i, 1).Value))
            If tkrCandidat <> "" And tkrCandidat <> "Ticker" And _
               tkrCandidat <> "Étiquettes de lignes" And tkrCandidat <> "(vide)" And _
               tkrCandidat <> "Total général" Then
                If TickerExisteDansBaseCours(wsCours, tkrCandidat) Then
                    tickerChoisi = tkrCandidat
                    nomChoisi = NomDeTickerAccueil(wsActifs, tkrCandidat)
                    Exit For
                End If
            End If
        Next i
    End If
    If tickerChoisi = "" Then
        wsAcc.Range("H18:J34").Clear
        Do While wsAcc.ChartObjects.Count > 0
            wsAcc.ChartObjects(1).Delete
        Loop
        Exit Sub
    End If
    derniereCours = wsCours.Cells(wsCours.Rows.Count, 1).End(xlUp).Row
    ReDim datesArr(1 To derniereCours)
    ReDim prixArr(1 To derniereCours)
    nbPts = 0
    For i = 2 To derniereCours
        If Trim(CStr(wsCours.Cells(i, 1).Value)) = tickerChoisi And IsDate(wsCours.Cells(i, 2).Value) Then
            prixVal = ConvertirEnNombreAccueil(wsCours.Cells(i, 6).Value)
            If prixVal > 0 Then
                nbPts = nbPts + 1
                datesArr(nbPts) = CDate(wsCours.Cells(i, 2).Value)
                prixArr(nbPts) = prixVal
            End If
        End If
    Next i
    If nbPts = 0 Then Exit Sub
    ReDim Preserve datesArr(1 To nbPts)
    ReDim Preserve prixArr(1 To nbPts)
    Call TrierHistoriqueAccueil(datesArr, prixArr, nbPts)
    Dim prixMax As Double, prixMin As Double
    Dim dateMax As Date, dateMin As Date
    Dim premierPrix As Double, dernierPrix As Double, perfTotale As Double
    Dim rsiActuel As Variant
    prixMax = prixArr(1): dateMax = datesArr(1)
    prixMin = prixArr(1): dateMin = datesArr(1)
    For i = 2 To nbPts
        If prixArr(i) > prixMax Then
            prixMax = prixArr(i)
            dateMax = datesArr(i)
        End If
        If prixArr(i) < prixMin Then
            prixMin = prixArr(i)
            dateMin = datesArr(i)
        End If
    Next i
    premierPrix = prixArr(1)
    dernierPrix = prixArr(nbPts)
    perfTotale = (dernierPrix - premierPrix) / premierPrix
    If nbPts > 14 Then
        rsiActuel = CalculerRSIAccueil(prixArr, nbPts, 14)
    Else
        rsiActuel = "N/A"
    End If
    Call MettreEnFormeCartesAccueil(wsAcc, prixMax, dateMax, prixMin, dateMin, dernierPrix, perfTotale, rsiActuel)
    Dim tabSeries() As Variant
    ReDim tabSeries(1 To nbPts, 1 To 4)
    For i = 1 To nbPts
        tabSeries(i, 1) = datesArr(i)
        tabSeries(i, 2) = prixArr(i)
        tabSeries(i, 3) = prixMax
        tabSeries(i, 4) = prixMin
    Next i
    wsCalc.Range("L1:O5000").ClearContents
    wsCalc.Range("L1:O1").Value = Array("Date", "Cours", "Plus haut", "Plus bas")
    wsCalc.Range("L2").Resize(nbPts, 4).Value = tabSeries
    wsCalc.Range("L2:L" & nbPts + 1).NumberFormat = "dd/mm/yyyy"
    Call DessinerGraphiqueAccueil(wsAcc, wsCalc, nomChoisi, tickerChoisi, nbPts)
End Sub

Private Sub MettreEnFormeCartesAccueil(ByVal wsAcc As Worksheet, _
                                       ByVal prixMax As Double, ByVal dateMax As Date, _
                                       ByVal prixMin As Double, ByVal dateMin As Date, _
                                       ByVal dernierPrix As Double, ByVal perfTotale As Double, _
                                       ByVal rsiActuel As Variant)
    wsAcc.Range("H18:J34").UnMerge
    wsAcc.Range("H18:J34").ClearContents
    With wsAcc.Range("H18:J18")
        .Merge
        .Value = "VALEUR UP (Plus haut)"
        .Interior.Color = RGB(17, 59, 45)
        .Font.Color = RGB(16, 185, 129)
        .Font.Bold = True
        .Font.Size = 10
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    With wsAcc.Range("H19:J19")
        .Merge
        .Value = Format(prixMax, "#,##0.00") & " $"
        .Interior.Color = RGB(21, 30, 50)
        .Font.Color = RGB(16, 185, 129)
        .Font.Bold = True
        .Font.Size = 13
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    With wsAcc.Range("H20:J20")
        .Merge
        .Value = "Atteint le " & Format(dateMax, "dd/mm/yyyy")
        .Interior.Color = RGB(21, 30, 50)
        .Font.Color = RGB(148, 163, 184)
        .Font.Italic = True
        .Font.Size = 9
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    wsAcc.Range("H18:J20").BorderAround LineStyle:=xlContinuous, Weight:=xlThin, Color:=RGB(42, 56, 86)
    With wsAcc.Range("H22:J22")
        .Merge
        .Value = "VALEUR DOWN (Plus bas)"
        .Interior.Color = RGB(76, 29, 41)
        .Font.Color = RGB(244, 63, 94)
        .Font.Bold = True
        .Font.Size = 10
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    With wsAcc.Range("H23:J23")
        .Merge
        .Value = Format(prixMin, "#,##0.00") & " $"
        .Interior.Color = RGB(21, 30, 50)
        .Font.Color = RGB(244, 63, 94)
        .Font.Bold = True
        .Font.Size = 13
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    With wsAcc.Range("H24:J24")
        .Merge
        .Value = "Atteint le " & Format(dateMin, "dd/mm/yyyy")
        .Interior.Color = RGB(21, 30, 50)
        .Font.Color = RGB(148, 163, 184)
        .Font.Italic = True
        .Font.Size = 9
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    wsAcc.Range("H22:J24").BorderAround LineStyle:=xlContinuous, Weight:=xlThin, Color:=RGB(42, 56, 86)
    With wsAcc.Range("H26:J26")
        .Merge
        .Value = "INDICATEURS CLÉS (KPI)"
        .Interior.Color = RGB(30, 41, 69)
        .Font.Color = RGB(56, 189, 248)
        .Font.Bold = True
        .Font.Size = 10
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    wsAcc.Range("H27:J30").Interior.Color = RGB(21, 30, 50)
    wsAcc.Range("H27").Value = "Dernier cours"
    wsAcc.Range("I27").Value = "Performance"
    wsAcc.Range("J27").Value = "RSI (14j)"
    With wsAcc.Range("H27:J27")
        .Font.Color = RGB(148, 163, 184)
        .Font.Bold = True
        .Font.Size = 9
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    With wsAcc.Range("H28:H29")
        .Merge
        .Value = Format(dernierPrix, "#,##0.00") & " $"
        .Font.Color = RGB(241, 245, 249)
        .Font.Bold = True
        .Font.Size = 11
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    wsAcc.Range("H30").Value = "Clôture"
    With wsAcc.Range("I28:I29")
        .Merge
        .Value = Format(perfTotale, "+0.00%;-0.00%;0.00%")
        .Font.Bold = True
        .Font.Size = 11
        .Font.Color = IIf(perfTotale >= 0, RGB(16, 185, 129), RGB(244, 63, 94))
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    wsAcc.Range("I30").Value = "Sur période"
    With wsAcc.Range("J28:J29")
        .Merge
        If IsNumeric(rsiActuel) Then
            .Value = Format(rsiActuel, "0.0")
            If rsiActuel > 70 Then
                .Font.Color = RGB(244, 63, 94)
                wsAcc.Range("J30").Value = "Surachat"
            ElseIf rsiActuel < 30 Then
                .Font.Color = RGB(16, 185, 129)
                wsAcc.Range("J30").Value = "Survente"
            Else
                .Font.Color = RGB(56, 189, 248)
                wsAcc.Range("J30").Value = "Neutre"
            End If
        Else
            .Value = "N/A"
            .Font.Color = RGB(148, 163, 184)
            wsAcc.Range("J30").Value = "-"
        End If
        .Font.Bold = True
        .Font.Size = 11
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    With wsAcc.Range("H30:J30")
        .Font.Size = 8
        .Font.Italic = True
        .Font.Color = RGB(148, 163, 184)
        .HorizontalAlignment = xlCenter
    End With
    wsAcc.Range("H26:J30").Borders.LineStyle = xlContinuous
    wsAcc.Range("H26:J30").Borders.Color = RGB(42, 56, 86)
End Sub

Private Sub DessinerGraphiqueAccueil(ByVal wsAcc As Worksheet, ByVal wsCalc As Worksheet, _
                                     ByVal nomChoisi As String, ByVal tickerChoisi As String, _
                                     ByVal nbPts As Long)
    Dim objGraph As ChartObject
    Do While wsAcc.ChartObjects.Count > 0
        wsAcc.ChartObjects(1).Delete
    Loop
    Set objGraph = wsAcc.ChartObjects.Add( _
        Left:=wsAcc.Range("B18").Left, _
        Top:=wsAcc.Range("B18").Top, _
        Width:=wsAcc.Range("B18:F18").Width, _
        Height:=wsAcc.Range("B18:B32").Height)
    With objGraph.Chart
        .ChartType = xlLine
        .PlotVisibleOnly = False
        .SetSourceData Source:=wsCalc.Range("L1:O" & nbPts + 1)
        .HasTitle = True
        .ChartTitle.Text = "Évolution du cours - " & nomChoisi & " (" & tickerChoisi & ")"
        .ChartTitle.Font.Size = 11
        .ChartTitle.Font.Bold = True
        .HasLegend = True
        .Legend.Position = xlLegendPositionBottom
        If .SeriesCollection.Count >= 1 Then
            With .SeriesCollection(1).Format.Line
                .ForeColor.RGB = RGB(31, 78, 120)
                .Weight = 2.25
            End With
        End If
        If .SeriesCollection.Count >= 2 Then
            With .SeriesCollection(2).Format.Line
                .ForeColor.RGB = RGB(40, 167, 69)
                .DashStyle = msoLineDash
                .Weight = 1.25
            End With
        End If
        If .SeriesCollection.Count >= 3 Then
            With .SeriesCollection(3).Format.Line
                .ForeColor.RGB = RGB(220, 53, 69)
                .DashStyle = msoLineDash
                .Weight = 1.25
            End With
        End If
        .Axes(xlValue).TickLabels.NumberFormat = "#,##0.00 $"
        .Axes(xlCategory).TickLabelPosition = xlTickLabelPositionNone
    End With
    Call AjusterEchelleOrdonnees(objGraph.Chart, wsCalc.Range("M2:O" & nbPts + 1))
End Sub

Private Function TickerExisteDansBaseCours(ByVal wsCours As Worksheet, ByVal ticker As String) As Boolean
    Dim derniere As Long, i As Long
    derniere = wsCours.Cells(wsCours.Rows.Count, 1).End(xlUp).Row
    For i = 2 To derniere
        If Trim(CStr(wsCours.Cells(i, 1).Value)) = ticker Then
            TickerExisteDansBaseCours = True
            Exit Function
        End If
    Next i
    TickerExisteDansBaseCours = False
End Function

Private Function NomDeTickerAccueil(ByVal wsActifs As Worksheet, ByVal ticker As String) As String
    Dim derniere As Long, i As Long
    derniere = wsActifs.Cells(wsActifs.Rows.Count, 1).End(xlUp).Row
    For i = 2 To derniere
        If Trim(CStr(wsActifs.Cells(i, 1).Value)) = ticker Then
            If Trim(CStr(wsActifs.Cells(i, 2).Value)) <> "" Then
                NomDeTickerAccueil = Trim(CStr(wsActifs.Cells(i, 2).Value))
                Exit Function
            End If
        End If
    Next i
    NomDeTickerAccueil = ticker
End Function

Private Function ConvertirEnNombreAccueil(ByVal valCell As Variant) As Double
    Dim txt As String
    If IsNumeric(valCell) Then
        ConvertirEnNombreAccueil = CDbl(valCell)
    Else
        txt = Replace(Replace(Replace(Replace(CStr(valCell), "$", ""), "€", ""), " ", ""), Chr(160), "")
        If IsNumeric(txt) Then ConvertirEnNombreAccueil = CDbl(txt) Else ConvertirEnNombreAccueil = 0
    End If
End Function

Private Sub TrierHistoriqueAccueil(ByRef d() As Date, ByRef p() As Double, ByVal n As Long)
    Dim i As Long, j As Long
    Dim tmpD As Date, tmpP As Double
    For i = 1 To n - 1
        For j = i + 1 To n
            If d(j) < d(i) Then
                tmpD = d(i): d(i) = d(j): d(j) = tmpD
                tmpP = p(i): p(i) = p(j): p(j) = tmpP
            End If
        Next j
    Next i
End Sub

Private Function CalculerRSIAccueil(ByRef prix() As Double, ByVal idx As Long, ByVal periode As Long) As Double
    Dim k As Long, diff As Double, gains As Double, pertes As Double, rs As Double
    For k = idx - periode + 1 To idx
        diff = prix(k) - prix(k - 1)
        If diff > 0 Then gains = gains + diff Else pertes = pertes + Abs(diff)
    Next k
    If pertes = 0 Then
        CalculerRSIAccueil = 100
    Else
        rs = (gains / periode) / (pertes / periode)
        CalculerRSIAccueil = 100 - (100 / (1 + rs))
    End If
End Function

