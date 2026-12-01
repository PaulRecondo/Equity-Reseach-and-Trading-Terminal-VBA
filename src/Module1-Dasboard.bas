Attribute VB_Name = "Module1"
' ==== Macro Feuil2 et vers Feuil3 ====

' BOUTON "ANALYSER" DE FEUIL2 -> LANCE L'ANALYSE SUR FEUIL3
 Sub LancerAnalyseFeuil3()
    Dim ws2 As Worksheet, ws3 As Worksheet
    Dim ligneActive As Long
    Dim tickerChoisi As String, nomChoisi As String
    Dim valDebut As String, valFin As String
    Dim dDebut As Date, dFin As Date
    Dim mmCourte As Long, mmLongue As Long, periodeRSI As Long
    Set ws2 = ThisWorkbook.Sheets("Feuil2")
    Set ws3 = ThisWorkbook.Sheets("Feuil3")
    ligneActive = ActiveCell.Row
    'Vérifier qu'une entreprise est sélectionnée dans le tableau central
    If ligneActive >= 5 And ligneActive <= 24 And Trim(CStr(ws2.Cells(ligneActive, 5).Value)) <> "" Then
        tickerChoisi = Trim(CStr(ws2.Cells(ligneActive, 5).Value))
        nomChoisi = Trim(CStr(ws2.Cells(ligneActive, 6).Value))
    Else
        MsgBox "Clique d'abord sur une entreprise dans le tableau central de la Feuil2.", vbInformation, "Sélection requise"
        Exit Sub
    End If
    'Vérifier les dates de période
    valDebut = Trim(CStr(ws2.Range("C8").Value))
    valFin = Trim(CStr(ws2.Range("C9").Value))
    If Not IsDate(valDebut) Or Not IsDate(valFin) Then
        MsgBox "Veuillez saisir des dates valides en C8 (Date début) et C9 (Date fin) sur Feuil2.", vbExclamation, "Dates invalides"
        Exit Sub
    End If
    dDebut = CDate(valDebut)
    dFin = CDate(valFin)
    If dDebut >= dFin Then
        MsgBox "La date de début (C8) doit être antérieure à la date de fin (C9).", vbExclamation, "Période incohérente"
        Exit Sub
    End If
    'Lire les critères (MM courte, MM longue et RSI)
    mmCourte = IIf(IsNumeric(ws2.Range("C12").Value) And ws2.Range("C12").Value > 0, CLng(ws2.Range("C12").Value), 20)
    mmLongue = IIf(IsNumeric(ws2.Range("C13").Value) And ws2.Range("C13").Value > 0, CLng(ws2.Range("C13").Value), 50)
    periodeRSI = IIf(IsNumeric(ws2.Range("C14").Value) And ws2.Range("C14").Value > 0, CLng(ws2.Range("C14").Value), 14)
    'Remplir l'en-tête de Feuil3 et exécuter l'analyse complète
    ws3.Activate
    ws3.Range("B2").Value = nomChoisi
    ws3.Range("D2").Value = tickerChoisi
    ws3.Range("F2").Value = dDebut
    ws3.Range("F2").NumberFormat = "dd/mm/yyyy"
    ws3.Range("H2").Value = dFin
    ws3.Range("H2").NumberFormat = "dd/mm/yyyy"
    Call ExecuterAnalyseCompleteFeuil3(tickerChoisi, dDebut, dFin, mmCourte, mmLongue, periodeRSI)
End Sub

' MOTEUR D'ANALYSE : CALCULS, GESTION DE POSITION (ACHAT/VENTE) ET KPIs
 Sub ExecuterAnalyseCompleteFeuil3(ByVal ticker As String, ByVal dDebut As Date, ByVal dFin As Date, _
                                         ByVal mmC As Long, ByVal mmL As Long, ByVal pRSI As Long)
    Dim wsCours As Worksheet, ws3 As Worksheet, wsCalc As Worksheet
    Dim derniereLigne As Long, i As Long, j As Long, nbTotal As Long
    Dim datesAll() As Date, prixAll() As Double
    Dim mmC_All() As Variant, mmL_All() As Variant, rsiAll() As Variant
    Dim prixVal As Double
    On Error Resume Next
    Set wsCours = ThisWorkbook.Sheets("Base_Cours")
    On Error GoTo 0
    If wsCours Is Nothing Then
        MsgBox "L'onglet 'Base_Cours' est introuvable.", vbCritical
        Exit Sub
    End If
    Set ws3 = ThisWorkbook.Sheets("Feuil3")
    ' Peindre l'intégralité de la feuille
    ws3.Cells.Interior.Color = RGB(11, 17, 32)
    ws3.Cells.Font.Name = "Segoe UI"
    ws3.Range("K1:Z2000").Clear
    ' Onglet caché pour stocker les séries du graphique sans encombrer Feuil3
    On Error Resume Next
    Set wsCalc = ThisWorkbook.Sheets("Calc_Graph")
    On Error GoTo 0
    If wsCalc Is Nothing Then
        Set wsCalc = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsCalc.Name = "Calc_Graph"
    End If
    wsCalc.Visible = xlSheetVeryHidden
    derniereLigne = wsCours.Cells(wsCours.Rows.Count, 1).End(xlUp).Row
    'Charger et valider l'historique du Ticker
    ReDim datesAll(1 To derniereLigne)
    ReDim prixAll(1 To derniereLigne)
    nbTotal = 0
    For i = 2 To derniereLigne
        If Trim(CStr(wsCours.Cells(i, 1).Value)) = ticker And IsDate(wsCours.Cells(i, 2).Value) Then
            prixVal = ConvertirEnNombre(wsCours.Cells(i, 6).Value)
            If prixVal > 0 Then
                nbTotal = nbTotal + 1
                datesAll(nbTotal) = CDate(wsCours.Cells(i, 2).Value)
                prixAll(nbTotal) = prixVal
            End If
        End If
    Next i
    If nbTotal = 0 Then
        MsgBox "Aucune donnée valide trouvée dans Base_Cours pour " & ticker & ".", vbExclamation
        Exit Sub
    End If
    ReDim Preserve datesAll(1 To nbTotal)
    ReDim Preserve prixAll(1 To nbTotal)
    Call TrierHistoriqueParDate(datesAll, prixAll, nbTotal)
    'Calculer MM courte, MM longue et RSI sur tout l'historique
    ReDim mmC_All(1 To nbTotal)
    ReDim mmL_All(1 To nbTotal)
    ReDim rsiAll(1 To nbTotal)
    For i = 1 To nbTotal
        If i >= mmC Then mmC_All(i) = CalculerMoyenneMobile(prixAll, i, mmC) Else mmC_All(i) = CVErr(xlErrNA)
        If i >= mmL Then mmL_All(i) = CalculerMoyenneMobile(prixAll, i, mmL) Else mmL_All(i) = CVErr(xlErrNA)
        If i > pRSI Then rsiAll(i) = CalculerRSI(prixAll, i, pRSI) Else rsiAll(i) = CVErr(xlErrNA)
    Next i
    'Filtrer sur [dDebut ; dFin] avec alternance Achat/Vente
    Dim tabGraph() As Variant, tabSignaux() As Variant
    Dim nbGraph As Long, nbSignaux As Long
    Dim signalJour As String, raisonJour As String
    Dim enPosition As Boolean
    Dim dernierPrix As Double, dernierRSI As Variant, derniereMMC As Variant, derniereMML As Variant
    ReDim tabGraph(1 To nbTotal, 1 To 7)
    ReDim tabSignaux(1 To nbTotal, 1 To 4)
    nbGraph = 0
    nbSignaux = 0
    enPosition = False
    For i = 1 To nbTotal
        If datesAll(i) >= dDebut And datesAll(i) <= dFin Then
            nbGraph = nbGraph + 1
            tabGraph(nbGraph, 1) = datesAll(i)
            tabGraph(nbGraph, 2) = prixAll(i)
            tabGraph(nbGraph, 3) = mmC_All(i)
            tabGraph(nbGraph, 4) = mmL_All(i)
            tabGraph(nbGraph, 5) = rsiAll(i)
            tabGraph(nbGraph, 6) = CVErr(xlErrNA)
            tabGraph(nbGraph, 7) = CVErr(xlErrNA)
            signalJour = ""
            raisonJour = ""
            If i > 1 Then
                'Pas encore en position -> On cherche un ACHAT
                If Not enPosition Then
                    'Croisement haussier MM courte > MM longue (filtré par RSI<70)
                    If Not IsError(mmC_All(i)) And Not IsError(mmL_All(i)) And Not IsError(mmC_All(i - 1)) And Not IsError(mmL_All(i - 1)) Then
                        If mmC_All(i - 1) <= mmL_All(i - 1) And mmC_All(i) > mmL_All(i) Then
                            If IsError(rsiAll(i)) Or rsiAll(i) < 70 Then
                                signalJour = "Achat"
                                raisonJour = "MM" & mmC & " > MM" & mmL & ", RSI < 70"
                            End If
                        End If
                    End If
                    'Sortie de zone de survente RSI (<30)
                    If signalJour = "" And Not IsError(rsiAll(i)) And Not IsError(rsiAll(i - 1)) Then
                        If rsiAll(i - 1) >= 30 And rsiAll(i) < 30 Then
                            signalJour = "Achat"
                            raisonJour = "RSI < 30 (Survente)"
                        End If
                    End If
                    If signalJour = "Achat" Then enPosition = True
                'En position -> On cherche une VENTE
                Else
                    'Croisement baissier MM courte < MM longue
                    If Not IsError(mmC_All(i)) And Not IsError(mmL_All(i)) And Not IsError(mmC_All(i - 1)) And Not IsError(mmL_All(i - 1)) Then
                        If mmC_All(i - 1) >= mmL_All(i - 1) And mmC_All(i) < mmL_All(i) Then
                            signalJour = "Vente"
                            raisonJour = "MM" & mmC & " < MM" & mmL
                        End If
                    End If
                    'Entrée en zone de surachat RSI (>70)
                    If signalJour = "" And Not IsError(rsiAll(i)) And Not IsError(rsiAll(i - 1)) Then
                        If rsiAll(i - 1) <= 70 And rsiAll(i) > 70 Then
                            signalJour = "Vente"
                            raisonJour = "RSI > 70 (Surachat)"
                        End If
                    End If
                    If signalJour = "Vente" Then enPosition = False
                End If
            End If
            If signalJour <> "" Then
                nbSignaux = nbSignaux + 1
                tabSignaux(nbSignaux, 1) = datesAll(i)
                tabSignaux(nbSignaux, 2) = signalJour
                tabSignaux(nbSignaux, 3) = prixAll(i)
                tabSignaux(nbSignaux, 4) = raisonJour
                If signalJour = "Achat" Then tabGraph(nbGraph, 6) = prixAll(i)
                If signalJour = "Vente" Then tabGraph(nbGraph, 7) = prixAll(i)
            End If
            dernierPrix = prixAll(i)
            dernierRSI = rsiAll(i)
            derniereMMC = mmC_All(i)
            derniereMML = mmL_All(i)
        End If
    Next i
    If nbGraph = 0 Then
        MsgBox "Aucun cours disponible entre le " & dDebut & " et le " & dFin & ".", vbInformation
        Exit Sub
    End If
    ' Afficher les indicateurs à droite du graphique + Dernière clôture
    ws3.Range("I2").Value = "Dernière clôture :"
    ws3.Range("I2").Font.Bold = True
    ws3.Range("J2").Value = dernierPrix
    ws3.Range("J2").NumberFormat = "$ #,##0.00"
    ws3.Range("J2").Font.Bold = True
    ws3.Range("I4:J10").ClearContents
    With ws3.Range("I4:J10")
        .Interior.Color = RGB(21, 30, 50)
        .Font.Color = RGB(241, 245, 249)
    End With
    ws3.Range("I4").Value = "RSI (" & pRSI & "j) :"
    ws3.Range("I5").Value = "État RSI :"
    ws3.Range("I7").Value = "MM" & mmC & " (courte) :"
    ws3.Range("I8").Value = "MM" & mmL & " (longue) :"
    ws3.Range("I10").Value = "Croisement MM :"
    ws3.Range("I4:I10").Font.Bold = True
    ws3.Range("I4:I10").Font.Color = RGB(148, 163, 184)
    If Not IsError(dernierRSI) Then
        ws3.Range("J4").Value = Round(dernierRSI, 1)
        ws3.Range("J4").NumberFormat = "0.0"
        If dernierRSI > 70 Then
            ws3.Range("J5").Value = "Surachat (> 70)"
            ws3.Range("J5").Interior.Color = RGB(76, 29, 41)
            ws3.Range("J5").Font.Color = RGB(244, 63, 94)
        ElseIf dernierRSI < 30 Then
            ws3.Range("J5").Value = "Survente (< 30)"
            ws3.Range("J5").Interior.Color = RGB(17, 59, 45)
            ws3.Range("J5").Font.Color = RGB(16, 185, 129)
        Else
            ws3.Range("J5").Value = "Neutre (30 - 70)"
            ws3.Range("J5").Interior.Color = RGB(30, 41, 69)
            ws3.Range("J5").Font.Color = RGB(56, 189, 248)
        End If
    Else
        ws3.Range("J4").Value = "N/A (< " & pRSI & "j)"
        ws3.Range("J5").Value = "Historique court"
    End If
    
    If Not IsError(derniereMMC) Then
        ws3.Range("J7").Value = derniereMMC
        ws3.Range("J7").NumberFormat = "$ #,##0.00"
    Else
        ws3.Range("J7").Value = "N/A (< " & mmC & "j)"
    End If
    
    If Not IsError(derniereMML) Then
        ws3.Range("J8").Value = derniereMML
        ws3.Range("J8").NumberFormat = "$ #,##0.00"
    Else
        ws3.Range("J8").Value = "N/A (< " & mmL & "j)"
    End If
    
    If Not IsError(derniereMMC) And Not IsError(derniereMML) Then
        If derniereMMC > derniereMML Then
            ws3.Range("J10").Value = "Haussier"
            ws3.Range("J10").Interior.Color = RGB(17, 59, 45)
            ws3.Range("J10").Font.Color = RGB(16, 185, 129)
        Else
            ws3.Range("J10").Value = "Baissier"
            ws3.Range("J10").Interior.Color = RGB(76, 29, 41)
            ws3.Range("J10").Font.Color = RGB(244, 63, 94)
        End If
    Else
        ws3.Range("J10").Value = "En attente"
        ws3.Range("J10").Interior.Color = RGB(30, 41, 69)
        ws3.Range("J10").Font.Color = RGB(148, 163, 184)
    End If
    
    With ws3.Range("I4:J10")
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(42, 56, 86)
        .VerticalAlignment = xlCenter
    End With
    ws3.Range("J4:J10").HorizontalAlignment = xlCenter
    ws3.Range("J4:J10").Font.Bold = True
    ' Nettoyer les anciens tableaux s'ils sont encore affichés
    ws3.Range("A4:E22").UnMerge
    ws3.Range("A4:E22").ClearContents
    ws3.Range("A4:E22").Interior.Color = RGB(11, 17, 32)
    ws3.Range("A4:E22").Borders.LineStyle = xlNone
    ws3.Range("B20:G32").UnMerge
    ws3.Range("B20:G32").ClearContents
    ws3.Range("B20:G32").Interior.Color = RGB(11, 17, 32)
    ws3.Range("B20:G32").Borders.LineStyle = xlNone
    ' Écrire le tableau Historique
    ws3.Range("L4:O18").UnMerge
    ws3.Range("L4:O18").ClearContents
    With ws3.Range("L6:O18")
        .Interior.Color = RGB(21, 30, 50)
        .Font.Color = RGB(241, 245, 249)
    End With
    With ws3.Range("L4:O4")
        .Merge
        .Value = "HISTORIQUE DES SIGNAUX"
        .Interior.Color = RGB(30, 41, 69)
        .Font.Color = RGB(56, 189, 248)
        .Font.Bold = True
        .Font.Size = 11
        .VerticalAlignment = xlCenter
    End With
    ws3.Range("L5:O5").Value = Array("Date", "Signal", "Prix", "Raison")
    With ws3.Range("L5:O5")
        .Interior.Color = RGB(21, 30, 50)
        .Font.Color = RGB(148, 163, 184)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(42, 56, 86)
    End With
    If nbSignaux > 0 Then
        Dim maxLignesAffichables As Long
        maxLignesAffichables = IIf(nbSignaux > 13, 13, nbSignaux)
        ws3.Range("L6").Resize(maxLignesAffichables, 4).Value = tabSignaux
        ws3.Range("L6:L" & 5 + maxLignesAffichables).NumberFormat = "dd/mm/yyyy"
        ws3.Range("L6:M" & 5 + maxLignesAffichables).HorizontalAlignment = xlCenter
        ws3.Range("N6:N" & 5 + maxLignesAffichables).NumberFormat = "$ #,##0.00"
        ws3.Range("N6:N" & 5 + maxLignesAffichables).HorizontalAlignment = xlRight
        For j = 1 To maxLignesAffichables
            If tabSignaux(j, 2) = "Achat" Then
                ws3.Cells(5 + j, 13).Interior.Color = RGB(17, 59, 45)
                ws3.Cells(5 + j, 13).Font.Color = RGB(16, 185, 129)
                ws3.Cells(5 + j, 13).Font.Bold = True
            Else
                ws3.Cells(5 + j, 13).Interior.Color = RGB(76, 29, 41)
                ws3.Cells(5 + j, 13).Font.Color = RGB(244, 63, 94)
                ws3.Cells(5 + j, 13).Font.Bold = True
            End If
        Next j
        With ws3.Range("L5:O18")
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(42, 56, 86)
            .VerticalAlignment = xlCenter
        End With
    Else
        ws3.Range("L6:O6").Merge
        ws3.Range("L6").Value = "Aucun signal détecté sur cette période."
        ws3.Range("L6:O6").Interior.Color = RGB(21, 30, 50)
        ws3.Range("L6").Font.Color = RGB(148, 163, 184)
        ws3.Range("L6").HorizontalAlignment = xlCenter
        ws3.Range("L6").Font.Italic = True
        ws3.Range("L5:O18").Borders.LineStyle = xlContinuous
        ws3.Range("L5:O18").Borders.Color = RGB(42, 56, 86)
    End If
    'Écrire les séries dans l'onglet caché Calc_Graph et tracer le graphique
    wsCalc.Cells.ClearContents
    wsCalc.Range("A1:G1").Value = Array("Date", "Prix", "MM" & mmC, "MM" & mmL, "RSI", "Achat", "Vente")
    wsCalc.Range("A2").Resize(nbGraph, 7).Value = tabGraph
    wsCalc.Range("A2:A" & nbGraph + 1).NumberFormat = "dd/mm/yyyy"
    Call DessinerGraphiqueAnalyse(ws3, wsCalc, ticker, nbGraph)
    Call CorrigerDesignFeuil3
End Sub

' GRAPHIQUE ÉPURÉ
Private Sub DessinerGraphiqueAnalyse(ByVal ws3 As Worksheet, ByVal wsCalc As Worksheet, _
                                     ByVal ticker As String, ByVal nbPoints As Long)
    Dim objGraph As ChartObject
    Dim ch As Chart
    Dim derniereRow As Long
    derniereRow = nbPoints + 1
    'Supprimer l'ancien graphique s'il existe
    Do While ws3.ChartObjects.Count > 0
        ws3.ChartObjects(1).Delete
    Loop
    Dim posGauche As Double, posDroite As Double
    Dim posHaut As Double, posBas As Double
    posGauche = ws3.Range("A4").Left + (ws3.Range("A4").Width / 2)
    posHaut = ws3.Range("A4").Top + (ws3.Range("A4").Height / 2)
    posDroite = ws3.Range("H18").Left + (ws3.Range("H18").Width / 2)
    posBas = ws3.Range("H18").Top + (ws3.Range("H18").Height / 2)
    Set objGraph = ws3.ChartObjects.Add(Left:=posGauche, Top:=posHaut, _
                                        Width:=posDroite - posGauche, Height:=posBas - posHaut)
    Set ch = objGraph.Chart
    ch.ChartType = xlLine
    ch.HasTitle = True
    ch.ChartTitle.Text = "Courbe d'actif et signaux - " & ticker
    ch.ChartTitle.Font.Size = 12
    ch.HasLegend = True
    ch.Legend.Position = xlLegendPositionBottom
    ch.Legend.Font.Size = 9
    With ch.Axes(xlCategory)
        .TickLabelPosition = xlTickLabelPositionNone
        .MajorTickMark = xlTickMarkNone
        .MinorTickMark = xlTickMarkNone
    End With
    With ch.Axes(xlValue)
        .TickLabels.NumberFormat = "$ #,##0"
        .MajorGridlines.Format.Line.ForeColor.RGB = RGB(230, 230, 230)
    End With
    'Prix de clôture
    With ch.SeriesCollection.NewSeries
        .Name = "Prix"
        .XValues = wsCalc.Range("A2:A" & derniereRow)
        .Values = wsCalc.Range("B2:B" & derniereRow)
        .MarkerStyle = xlMarkerStyleNone
        .Format.Line.ForeColor.RGB = RGB(30, 60, 140)
        .Format.Line.Weight = 2
    End With
    'MM Courte
    With ch.SeriesCollection.NewSeries
        .Name = wsCalc.Range("C1").Value
        .XValues = wsCalc.Range("A2:A" & derniereRow)
        .Values = wsCalc.Range("C2:C" & derniereRow)
        .MarkerStyle = xlMarkerStyleNone
        With .Format.Line
            .ForeColor.RGB = RGB(0, 176, 80)
            .DashStyle = msoLineDash
            .Weight = 1.75
        End With
    End With
    'MM Longue
    With ch.SeriesCollection.NewSeries
        .Name = wsCalc.Range("D1").Value
        .XValues = wsCalc.Range("A2:A" & derniereRow)
        .Values = wsCalc.Range("D2:D" & derniereRow)
        .MarkerStyle = xlMarkerStyleNone
        With .Format.Line
            .ForeColor.RGB = RGB(142, 68, 173)
            .DashStyle = msoLineDash
            .Weight = 1.75
        End With
    End With
    'Points d'Achat
    With ch.SeriesCollection.NewSeries
        .Name = "Achat"
        .XValues = wsCalc.Range("A2:A" & derniereRow)
        .Values = wsCalc.Range("F2:F" & derniereRow)
        .MarkerStyle = xlMarkerStyleCircle
        .MarkerSize = 9
        .MarkerBackgroundColor = RGB(0, 180, 80)
        .MarkerForegroundColor = RGB(0, 100, 40)
        .Format.Line.Visible = msoFalse
    End With
    'Points de Vente
    With ch.SeriesCollection.NewSeries
        .Name = "Vente"
        .XValues = wsCalc.Range("A2:A" & derniereRow)
        .Values = wsCalc.Range("G2:G" & derniereRow)
        .MarkerStyle = xlMarkerStyleCircle
        .MarkerSize = 9
        .MarkerBackgroundColor = RGB(220, 30, 30)
        .MarkerForegroundColor = RGB(130, 0, 0)
        .Format.Line.Visible = msoFalse
    End With
    Call AjusterEchelleOrdonnees(ch, wsCalc.Range("B2:D" & derniereRow))
End Sub

'BOUTONS DE NAVIGATION DE FEUIL3
 Sub RetourVersFeuil2()
    ThisWorkbook.Sheets("Feuil2").Activate
End Sub

 Sub ExporterAnalyse()
    Dim cheminPDF As String
    Dim ticker As String
    ticker = ThisWorkbook.Sheets("Feuil3").Range("D2").Value
    cheminPDF = ThisWorkbook.Path & "\Analyse_" & ticker & "_" & Format(Date, "yyyymmdd") & ".pdf"
    ThisWorkbook.Sheets("Feuil3").ExportAsFixedFormat Type:=xlTypePDF, Filename:=cheminPDF, OpenAfterPublish:=True
End Sub

 Sub AllerVersBacktest()
    ThisWorkbook.Sheets("Feuil4").Activate
End Sub

'FONCTIONS MATHÉMATIQUES ET UTILITAIRES
Private Function CalculerMoyenneMobile(ByRef prix() As Double, ByVal idx As Long, ByVal fenetre As Long) As Double
    Dim k As Long, somme As Double
    somme = 0
    For k = idx - fenetre + 1 To idx
        somme = somme + prix(k)
    Next k
    CalculerMoyenneMobile = somme / fenetre
End Function

Private Function CalculerRSI(ByRef prix() As Double, ByVal idx As Long, ByVal periode As Long) As Double
    Dim k As Long, diff As Double
    Dim gains As Double, pertes As Double, rs As Double
    For k = idx - periode + 1 To idx
        diff = prix(k) - prix(k - 1)
        If diff > 0 Then
            gains = gains + diff
        Else
            pertes = pertes + Abs(diff)
        End If
    Next k
    If pertes = 0 Then
        CalculerRSI = 100
    Else
        rs = (gains / periode) / (pertes / periode)
        CalculerRSI = 100 - (100 / (1 + rs))
    End If
End Function

Private Sub TrierHistoriqueParDate(ByRef d() As Date, ByRef p() As Double, ByVal n As Long)
    Dim i As Long, j As Long
    Dim tmpDate As Date, tmpPrix As Double
    For i = 1 To n - 1
        For j = i + 1 To n
            If d(j) < d(i) Then
                tmpDate = d(i): d(i) = d(j): d(j) = tmpDate
                tmpPrix = p(i): p(i) = p(j): p(j) = tmpPrix
            End If
        Next j
    Next i
End Sub

Private Function ConvertirEnNombre(ByVal valeurCellule As Variant) As Double
    Dim txt As String
    If IsNumeric(valeurCellule) Then
        ConvertirEnNombre = CDbl(valeurCellule)
    Else
        txt = Replace(Replace(Replace(Replace(CStr(valeurCellule), "$", ""), "€", ""), " ", ""), Chr(160), "")
        If IsNumeric(txt) Then ConvertirEnNombre = CDbl(txt) Else ConvertirEnNombre = 0
    End If
End Function

 Sub CorrigerDesignFeuil3()
    Dim ws3 As Worksheet
    Dim r As Long
    Set ws3 = ThisWorkbook.Sheets("Feuil3")
    Application.ScreenUpdating = False
    'Peindre toute la feuille en bleu nuit
    ws3.Cells.Interior.Color = RGB(11, 17, 32)
    ws3.Cells.Font.Name = "Segoe UI"
    'Marge propre à gauche
    ws3.Columns("A").ColumnWidth = 15
    ws3.Rows(2).RowHeight = 28
    'Bandeau du titre sur toute la largeur
    ws3.Range("A2").Value = "Entreprise :"
    ws3.Range("C2").Value = "Ticker :"
    ws3.Range("E2").Value = "Du :"
    ws3.Range("G2").Value = "Au :"
    ws3.Range("I2").Value = "Dernière clôture :"
    With ws3.Range("A2:O2")
        .Interior.Color = RGB(21, 30, 50)
        .VerticalAlignment = xlCenter
        .Font.Size = 10
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Color = RGB(42, 56, 86)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Color = RGB(42, 56, 86)
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).Color = RGB(42, 56, 86)
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeRight).Color = RGB(42, 56, 86)
    End With
    ws3.Range("A2").HorizontalAlignment = xlLeft
    ws3.Range("A2").IndentLevel = 1
    ws3.Range("A2,C2,E2,G2,I2").Font.Color = RGB(148, 163, 184)
    ws3.Range("C2,E2,G2,I2").HorizontalAlignment = xlRight
    ws3.Range("B2,D2,J2").Font.Color = RGB(56, 189, 248)
    ws3.Range("B2,D2,F2,H2,J2").Font.Bold = True
    ws3.Range("F2,H2").Font.Color = RGB(241, 245, 249)
    ws3.Range("B2,D2,F2,H2").HorizontalAlignment = xlLeft
    ws3.Range("J2").HorizontalAlignment = xlCenter
    'Restituer les couleurs du bloc Indicateurs
    With ws3.Range("I4:J5,I7:J8,I10:J10")
        .Interior.Color = RGB(21, 30, 50)
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(42, 56, 86)
        .VerticalAlignment = xlCenter
    End With
    ws3.Range("I4:I10").Font.Color = RGB(148, 163, 184)
    ws3.Range("J4:J10").Font.Color = RGB(241, 245, 249)
    ws3.Range("J4:J10").Font.Bold = True
    ws3.Range("J4:J10").HorizontalAlignment = xlCenter
    If ws3.Range("J10").Value = "Haussier" Then
        ws3.Range("J10").Interior.Color = RGB(17, 59, 45)
        ws3.Range("J10").Font.Color = RGB(16, 185, 129)
    ElseIf ws3.Range("J10").Value = "Baissier" Then
        ws3.Range("J10").Interior.Color = RGB(76, 29, 41)
        ws3.Range("J10").Font.Color = RGB(244, 63, 94)
    End If
    'Restituer les couleurs du tableau Historique des signaux
    ws3.Range("L4:O4").Interior.Color = RGB(30, 41, 69)
    ws3.Range("L4:O4").Font.Color = RGB(56, 189, 248)
    ws3.Range("L4:O4").Font.Bold = True
    With ws3.Range("L5:O18")
        .Interior.Color = RGB(21, 30, 50)
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(42, 56, 86)
        .VerticalAlignment = xlCenter
    End With
    ws3.Range("L5:O5").Font.Color = RGB(148, 163, 184)
    ws3.Range("L5:O5").Font.Bold = True
    ws3.Range("L6:O18").Font.Color = RGB(241, 245, 249)
    For r = 6 To 18
        If ws3.Cells(r, 13).Value = "Achat" Then
            ws3.Cells(r, 13).Interior.Color = RGB(17, 59, 45)
            ws3.Cells(r, 13).Font.Color = RGB(16, 185, 129)
            ws3.Cells(r, 13).Font.Bold = True
        ElseIf ws3.Cells(r, 13).Value = "Vente" Then
            ws3.Cells(r, 13).Interior.Color = RGB(76, 29, 41)
            ws3.Cells(r, 13).Font.Color = RGB(244, 63, 94)
            ws3.Cells(r, 13).Font.Bold = True
        End If
    Next r
    'Mode Normal et zone d'export PDF complète
    ws3.Activate
    ActiveWindow.View = xlNormalView
    ActiveWindow.DisplayGridlines = False
    With ws3.PageSetup
        .PrintArea = "$A$1:$O$20"
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With
    Application.ScreenUpdating = True
End Sub

' AJUSTE L'AXE AU PLUS PRÈS DES COURBES
 Sub AjusterEchelleOrdonnees(ByVal ch As Chart, ByVal plageDonnees As Range)
    Dim c As Range
    Dim vMin As Double, vMax As Double
    Dim ecart As Double, marge As Double
    Dim trouve As Boolean
    trouve = False
    ' Parcour des valeurs affichées
    For Each c In plageDonnees.Cells
        If Not IsError(c.Value) And IsNumeric(c.Value) And Not IsEmpty(c.Value) Then
            If Not trouve Then
                vMin = CDbl(c.Value)
                vMax = CDbl(c.Value)
                trouve = True
            Else
                If CDbl(c.Value) < vMin Then vMin = CDbl(c.Value)
                If CDbl(c.Value) > vMax Then vMax = CDbl(c.Value)
            End If
        End If
    Next c
    If Not trouve Then Exit Sub
    ecart = vMax - vMin
    If ecart <= 0 Then ecart = vMax * 0.05
    If ecart <= 0 Then ecart = 1
    marge = ecart * 0.05 ' 5 % en haut et en bas
    With ch.Axes(xlValue)
        .MinimumScaleIsAuto = False
        .MaximumScaleIsAuto = False
        If vMin - marge > 0 Then
            .MinimumScale = vMin - marge
        Else
            .MinimumScale = 0
        End If
        .MaximumScale = vMax + marge
    End With
End Sub
