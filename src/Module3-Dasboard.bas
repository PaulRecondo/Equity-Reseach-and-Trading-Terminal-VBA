Attribute VB_Name = "Module3"
Option Explicit
' CONSTANTES DU MOTEUR DE BACKTEST (FEUIL4), SI E8 EST VIDE OU INVALIDE
Private Const CAPITAL_DEFAUT As Double = 10000#

'==== Macro Feuil3 et vers Feuil4 ====
'MACRO PRINCIPALE DU BOUTON "LANCER BACKTEST
 Sub LancerBacktest()
    Dim ws3 As Worksheet, ws4 As Worksheet, wsCalc As Worksheet
    Dim derniereLigne As Long, i As Long
    Dim nomActif As String, tickerActif As String
    Dim dateDebut As String, dateFin As String
    'Variables de simulation
    Dim capitalInit As Double, capital As Double, capitalValorise As Double
    Dim premierCours As Double, dernierCours As Double
    Dim prixEntree As Double, prixSortie As Double, gainTrade As Double
    Dim dateEntree As Date, dateSortie As Date
    Dim enPosition As Boolean
    Dim nbTrades As Long, nbGagnants As Long
    Dim rendementStrat As Double, rendementBH As Double, tauxReussite As Double
    'Tableaux dynamiques en mémoire
    Dim tabCapital() As Variant
    Dim tabTrades() As Variant
    Dim idxCap As Long
    Set ws3 = ThisWorkbook.Sheets("Feuil3")
    Set ws4 = ThisWorkbook.Sheets("Feuil4")
    'Vérifier que l'analyse graphique a bien été lancée
    On Error Resume Next
    Set wsCalc = ThisWorkbook.Sheets("Calc_Graph")
    On Error GoTo 0
    If wsCalc Is Nothing Then
        MsgBox "Veuillez d'abord lancer l'analyse d'un actif sur la Feuil3.", vbExclamation, "Données manquantes"
        Exit Sub
    End If
    derniereLigne = wsCalc.Cells(wsCalc.Rows.Count, 1).End(xlUp).Row
    If derniereLigne < 3 Then
        MsgBox "Historique insuffisant pour exécuter un backtest sur cette période.", vbExclamation, "Historique vide"
        Exit Sub
    End If
    'Récupération des informations d'en-tête depuis Feuil3
    nomActif = ws3.Range("B2").Value
    tickerActif = ws3.Range("D2").Value
    dateDebut = Format(ws3.Range("F2").Value, "dd/mm/yyyy")
    dateFin = Format(ws3.Range("H2").Value, "dd/mm/yyyy")
    'Initialisation des variables de backtest
    If IsNumeric(ws4.Range("E8").Value) And Val(ws4.Range("E8").Value) > 0 Then
        capitalInit = CDbl(ws4.Range("E8").Value)
    Else
        capitalInit = CAPITAL_DEFAUT
    End If
    capital = capitalInit
    enPosition = False
    nbTrades = 0
    nbGagnants = 0
    premierCours = CDbl(wsCalc.Cells(2, 2).Value)
    dernierCours = CDbl(wsCalc.Cells(derniereLigne, 2).Value)
    ReDim tabCapital(1 To derniereLigne - 1, 1 To 2)
    ReDim tabTrades(1 To derniereLigne, 1 To 3)
    idxCap = 0
    'Boucle chronologique sur chaque séance de la période
    For i = 2 To derniereLigne
        Dim dateJour As Date
        Dim coursJour As Double
        Dim signalAchat As Boolean, signalVente As Boolean
        dateJour = CDate(wsCalc.Cells(i, 1).Value)
        coursJour = CDbl(wsCalc.Cells(i, 2).Value)
        'Détection sécurisée des marqueurs Achat et Vente
        signalAchat = False
        signalVente = False
        If Not IsError(wsCalc.Cells(i, 6).Value) Then
            If IsNumeric(wsCalc.Cells(i, 6).Value) And wsCalc.Cells(i, 6).Value > 0 Then signalAchat = True
        End If
        If Not IsError(wsCalc.Cells(i, 7).Value) Then
            If IsNumeric(wsCalc.Cells(i, 7).Value) And wsCalc.Cells(i, 7).Value > 0 Then signalVente = True
        End If
        'Signal d'ACHAT et aucune position ouverte -> Entrée
        If signalAchat And Not enPosition Then
            enPosition = True
            prixEntree = coursJour
            dateEntree = dateJour
        'Signal de VENTE et position ouverte -> Sortie et calcul du gain
        ElseIf signalVente And enPosition Then
            enPosition = False
            prixSortie = coursJour
            dateSortie = dateJour
            gainTrade = (prixSortie - prixEntree) / prixEntree
            capital = capital * (1 + gainTrade)
            nbTrades = nbTrades + 1
            If gainTrade > 0 Then nbGagnants = nbGagnants + 1
            tabTrades(nbTrades, 1) = Format(dateEntree, "dd/mm/yy") & " (" & Format(prixEntree, "0.00") & ")"
            tabTrades(nbTrades, 2) = Format(dateSortie, "dd/mm/yy") & " (" & Format(prixSortie, "0.00") & ")"
            tabTrades(nbTrades, 3) = gainTrade
        End If
        'Valorisation quotidienne du capital
        If enPosition Then
            capitalValorise = capital * (coursJour / prixEntree)
        Else
            capitalValorise = capital
        End If
        idxCap = idxCap + 1
        tabCapital(idxCap, 1) = dateJour
        tabCapital(idxCap, 2) = capitalValorise
    Next i
    'Clôture automatique si une position est toujours ouverte au dernier jour
    If enPosition Then
        prixSortie = dernierCours
        dateSortie = CDate(wsCalc.Cells(derniereLigne, 1).Value)
        gainTrade = (prixSortie - prixEntree) / prixEntree
        capital = capital * (1 + gainTrade)
        nbTrades = nbTrades + 1
        If gainTrade > 0 Then nbGagnants = nbGagnants + 1
        tabTrades(nbTrades, 1) = Format(dateEntree, "dd/mm/yy") & " (" & Format(prixEntree, "0.00") & ")"
        tabTrades(nbTrades, 2) = Format(dateSortie, "dd/mm/yy") & " (Fin)"
        tabTrades(nbTrades, 3) = gainTrade
    End If
    'Calcul des KPIs globaux
    rendementStrat = (capital - capitalInit) / capitalInit
    If premierCours > 0 Then
        rendementBH = (dernierCours - premierCours) / premierCours
    Else
        rendementBH = 0
    End If
    If nbTrades > 0 Then
        tauxReussite = nbGagnants / nbTrades
    Else
        tauxReussite = 0
    End If
    'Stockage de la courbe du Capital dans Calc_Graph
    wsCalc.Range("I1:J2000").ClearContents
    wsCalc.Range("I1:J1").Value = Array("Date", "Capital")
    wsCalc.Range("I2").Resize(idxCap, 2).Value = tabCapital
    ' Mise à jour visuelle complète de la Feuil4
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    ws4.Activate
    ws4.Range("B2").Value = "BACKTEST ET BILAN"
    ws4.Range("B3").Value = "Actif : " & nomActif & " (" & tickerActif & ")"
    ws4.Range("F3").Value = "Période : " & dateDebut & " au " & dateFin
    ws4.Range("B5").Value = "Rendement stratégie"
    ws4.Range("B6").Value = rendementStrat
    ws4.Range("B6").NumberFormat = "+0.00%;-0.00%;0.00%"
    ws4.Range("B6").Font.Color = IIf(rendementStrat >= 0, RGB(0, 128, 0), RGB(192, 0, 0))
    ws4.Range("E5").Value = "Rendement ""acheter et garder"""
    ws4.Range("E6").Value = rendementBH
    ws4.Range("E6").NumberFormat = "+0.00%;-0.00%;0.00%"
    ws4.Range("E6").Font.Color = IIf(rendementBH >= 0, RGB(0, 128, 0), RGB(192, 0, 0))
    ws4.Range("H5").Value = "Taux réussite"
    ws4.Range("H6").Value = tauxReussite
    ws4.Range("H6").NumberFormat = "0.0%"
    ws4.Range("B7").Value = "Nb Trades"
    ws4.Range("B8").Value = nbTrades
    ws4.Range("B8").NumberFormat = "0"
    ws4.Range("E7").Value = "Capital initial"
    ws4.Range("E8").Value = capitalInit
    ws4.Range("E8").NumberFormat = "#,##0.00 €"
    ws4.Range("H7").Value = "Capital final"
    ws4.Range("H8").Value = capital
    ws4.Range("H8").NumberFormat = "#,##0.00 €"
    ' Remplissage du tableau "Liste des trades"
    ws4.Range("G10:I10").UnMerge
    With ws4.Range("G10:I10")
        .Merge
        .Value = "Liste des trades"
        .Interior.Color = RGB(30, 41, 69)
        .Font.Color = RGB(56, 189, 248)
        .Font.Bold = True
        .VerticalAlignment = xlCenter
    End With
    ws4.Range("G11:I11").Value = Array("Entrée", "Sortie", "Gain")
    With ws4.Range("G11:I11")
        .Interior.Color = RGB(21, 30, 50)
        .Font.Color = RGB(241, 245, 249)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(42, 56, 86)
    End With
    'Nettoyer et remettre le fond bleu nuit
    With ws4.Range("G12:I100")
        .UnMerge
        .ClearContents
        .Interior.Color = RGB(11, 17, 32)
        .Borders.LineStyle = xlNone
    End With
    'Colorer en blanc avec texte foncé lisible UNIQUEMENT jusqu'au dernier trade
    If nbTrades > 0 Then
        Dim r As Long
        For r = 1 To nbTrades
            ws4.Cells(11 + r, 7).Value = tabTrades(r, 1)
            ws4.Cells(11 + r, 8).Value = tabTrades(r, 2)
            ws4.Cells(11 + r, 9).Value = tabTrades(r, 3)
            ws4.Cells(11 + r, 9).NumberFormat = "+0.00%;-0.00%;0.00%"
            If tabTrades(r, 3) >= 0 Then
                ws4.Cells(11 + r, 9).Font.Color = RGB(16, 163, 74)
            Else
                ws4.Cells(11 + r, 9).Font.Color = RGB(220, 38, 38)
            End If
        Next r
        With ws4.Range("G12:I" & 11 + nbTrades)
            .Interior.Color = RGB(255, 255, 255)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(203, 213, 225)
        End With
        With ws4.Range("G12:H" & 11 + nbTrades)
            .Font.Color = RGB(15, 23, 42)
            .Font.Bold = False
        End With
        ws4.Range("I12:I" & 11 + nbTrades).Font.Bold = True
    Else
        With ws4.Range("G12:I12")
            .Merge
            .Value = "Aucun trade sur la période"
            .Interior.Color = RGB(255, 255, 255)
            .Font.Color = RGB(100, 116, 139)
            .Font.Italic = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(203, 213, 225)
        End With
    End If
    Call TracerGraphiqueCapital(ws4, wsCalc, idxCap)
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

'SOUS-PROCÉDURE : Crée et met à jour le graphique "Capital" sur Feuil4
Private Sub TracerGraphiqueCapital(ByVal ws4 As Worksheet, ByVal wsCalc As Worksheet, ByVal nbPoints As Long)
    Dim objChart As ChartObject
    Dim plageSource As Range
    Set plageSource = wsCalc.Range("I1:J" & nbPoints + 1)
    If ws4.ChartObjects.Count = 0 Then
        Set objChart = ws4.ChartObjects.Add( _
            Left:=ws4.Range("B10").Left, _
            Top:=ws4.Range("B10").Top, _
            Width:=ws4.Range("B10:F28").Width, _
            Height:=ws4.Range("B10:B24").Height)
    Else
        Set objChart = ws4.ChartObjects(1)
        objChart.Left = ws4.Range("B10").Left
        objChart.Top = ws4.Range("B10").Top
        objChart.Width = ws4.Range("B10:F10").Width - 12
        objChart.Height = ws4.Range("B10:B24").Height
    End If
    With objChart.Chart
        .ChartType = xlLine
        .SetSourceData Source:=plageSource
        .HasTitle = True
        .ChartTitle.Text = "Évolution du Capital (€)"
        .HasLegend = False
        With .SeriesCollection(1)
            .Format.Line.ForeColor.RGB = RGB(31, 78, 120)
            .Format.Line.Weight = 2.25
        End With
        .Axes(xlValue).TickLabels.NumberFormat = "#,##0 €"
    End With
    Call AjusterEchelleOrdonnees(objChart.Chart, wsCalc.Range("J2:J" & nbPoints + 1))
End Sub

'BOUTON DE RETOUR DEPUIS FEUIL4 VERS FEUIL3
 Sub RetourVersAnalyse()
    ThisWorkbook.Sheets("Feuil3").Activate
    ThisWorkbook.Sheets("Feuil3").Range("A1").Select
End Sub

