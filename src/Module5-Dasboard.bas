Attribute VB_Name = "Module5"
Option Explicit

'Module_Design interface
Const POLICE_PRO As String = "Segoe UI"
' Palette Dark Mode
Const COUL_FOND As Long = 2101515
Const COUL_CARTE As Long = 3284501
Const COUL_ENTETE As Long = 4532254
Const COUL_BORDURE As Long = 5650474
Const COUL_TEXTE As Long = 15986161
Const COUL_SOUSTEXTE As Long = 12100500
Const COUL_BLANC As Long = 16777215
' Accents financiers
Const COUL_CYAN As Long = 16301368
Const COUL_BLEU_GRAPH As Long = 13075458
Const COUL_VERT As Long = 8499472
Const COUL_VERT_FOND As Long = 2964241
Const COUL_ROUGE As Long = 6176756
Const COUL_ROUGE_FOND As Long = 2694732
Const COUL_OR As Long = 423641
Const COUL_VIOLET As Long = 15547004

'MACRO PRINCIPALE
 Sub Appliquer_Design()
    Application.ScreenUpdating = False
    Refonte_Acceuil
    Refonte_Feuil2
    Refonte_Feuil3
    Refonte_Feuil4
    Styliser_Segments_Dark
    Colorer_Onglets_Pro
    Sheets("Acceuil").Activate
    Range("A1").Select
    Application.ScreenUpdating = True
End Sub

'Acceuil
Private Sub Refonte_Acceuil()
    Dim ws As Worksheet
    Dim shp As Shape
    Dim txt As String
    Dim leftBtn As Double, largBtn As Double
    Set ws = Sheets("Acceuil")
    ws.Activate
    Preparer_Fond_Sombre ws
    ws.Columns("A:G").ColumnWidth = 15
    ws.Columns("H:J").ColumnWidth = 17
    ws.Columns("K:K").ColumnWidth = 4
    ws.Rows("1:1").RowHeight = 36
    ws.Rows("2:16").RowHeight = 16
    ws.Rows("17:34").RowHeight = 20
    If ws.Range("A1").Value = "" Then
        ws.Range("A1").Value = "  EQUITY RESEARCH & TRADING TERMINAL"
    End If
    With ws.Range("A1:J1")
        .Interior.Color = COUL_ENTETE
        .Font.Color = COUL_CYAN
        .Font.Size = 14
        .Font.Bold = True
        .VerticalAlignment = xlCenter
    End With
    ' Repositionnement des 3 segments et des 3 boutons
    leftBtn = ws.Range("H3").Left + 6
    largBtn = ws.Range("H3:J3").Width - 12
    For Each shp In ws.Shapes
        If shp.Type = 25 Then
            Select Case True
                Case LCase(shp.Name) Like "*nature*"
                    Positionner_Objet shp, ws.Range("B3").Left, ws.Range("B3").Top, _
                                      ws.Range("B3:C3").Width - 8, ws.Range("B3:B15").Height
                Case LCase(shp.Name) Like "*secteur*"
                    Positionner_Objet shp, ws.Range("D3").Left, ws.Range("D3").Top, _
                                      ws.Range("D3:E3").Width - 8, ws.Range("D3:D15").Height
                Case LCase(shp.Name) Like "*nom*"
                    Positionner_Objet shp, ws.Range("F3").Left, ws.Range("F3").Top, _
                                      ws.Range("F3:G3").Width - 8, ws.Range("F3:F15").Height
            End Select
        ElseIf shp.Type <> 3 Then
            txt = LCase(Recuperer_Texte_Forme(shp))
            If txt Like "*charger*" Then
                Styliser_Bouton shp, leftBtn, ws.Range("H3").Top + 4, largBtn, 42, _
                                COUL_ENTETE, COUL_TEXTE, COUL_CYAN
            ElseIf txt Like "*analyser*" Then
                Styliser_Bouton shp, leftBtn, ws.Range("H3").Top + 58, largBtn, 48, _
                                COUL_CYAN, COUL_FOND, COUL_CYAN
            ElseIf txt Like "*tous*" Or txt Like "*initialiser*" Then
                Styliser_Bouton shp, leftBtn, ws.Range("H3").Top + 118, largBtn, 38, _
                                COUL_CARTE, COUL_SOUSTEXTE, COUL_BORDURE
            End If
        End If
    Next shp
    ' Cartes KPI
    Styliser_Carte_KPI_Dark ws, "H18:J18", "H19:J19", "H20:J20", COUL_VERT_FOND, COUL_VERT
    Styliser_Carte_KPI_Dark ws, "H22:J22", "H23:J23", "H24:J24", COUL_ROUGE_FOND, COUL_ROUGE
    With ws.Range("H26:J26")
        .Interior.Color = COUL_ENTETE
        .Font.Color = COUL_CYAN
        .Font.Bold = True
        .Font.Size = 10
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    With ws.Range("H27:J30")
        .Interior.Color = COUL_CARTE
        .Borders.Color = COUL_BORDURE
        .Borders.Weight = 2
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    ws.Range("H27:J27").Font.Color = COUL_SOUSTEXTE
    ws.Range("H27:J27").Font.Size = 9
    ws.Range("H27:J27").Font.Bold = True
    ws.Range("H28:J29").Font.Color = COUL_TEXTE
    ws.Range("H28:J29").Font.Size = 14
    ws.Range("H28:J29").Font.Bold = True
    ws.Range("H30:J30").Font.Color = COUL_SOUSTEXTE
    ws.Range("H30:J30").Font.Size = 8
    ws.Range("H30:J30").Font.Italic = True
    If CStr(ws.Range("I28").Value) Like "+*" Then
        ws.Range("I28").Font.Color = COUL_VERT
    ElseIf CStr(ws.Range("I28").Value) Like "-*" Then
        ws.Range("I28").Font.Color = COUL_ROUGE
    End If
    Agrandir_Et_Styliser_Graphique ws, 1, ws.Range("B18").Left, ws.Range("B18").Top, _
                                   ws.Range("B18:F18").Width, ws.Range("B18:B32").Height, "ACCUEIL"
End Sub

'Feuil2
Private Sub Refonte_Feuil2()
    Dim ws As Worksheet
    Dim shp As Shape
    Dim txt As String
    Dim i As Integer
    Set ws = Sheets("Feuil2")
    ws.Activate
    Preparer_Fond_Sombre ws
    ws.Columns("A:A").ColumnWidth = 3
    ws.Columns("B:C").ColumnWidth = 20
    ws.Columns("D:D").ColumnWidth = 4
    ws.Columns("E:E").ColumnWidth = 14
    ws.Columns("F:F").ColumnWidth = 26
    ws.Columns("G:H").ColumnWidth = 28
    ws.Columns("I:I").ColumnWidth = 4
    ws.Rows("2:2").RowHeight = 36
    With ws.Range("B2:I2")
        .Interior.Color = COUL_ENTETE
        .Font.Color = COUL_CYAN
        .Font.Size = 14
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    ' Tableau Screener fixe sur 20 lignes
    With ws.Range("E4:H4")
        .Interior.Color = COUL_ENTETE
        .Font.Color = COUL_CYAN
        .Font.Bold = True
        .Font.Size = 10
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    ws.Rows(4).RowHeight = 26
    For i = 5 To 24
        ws.Rows(i).RowHeight = 22
        With ws.Range("E" & i & ":H" & i)
            If i Mod 2 = 0 Then
                .Interior.Color = COUL_CARTE
            Else
                .Interior.Color = RGB(16, 24, 41)
            End If
            .Font.Color = COUL_TEXTE
            .Font.Size = 10
            .Borders.Color = COUL_BORDURE
            .Borders.Weight = 2
            .VerticalAlignment = xlCenter
        End With
        ws.Cells(i, 5).Font.Bold = True
        ws.Cells(i, 5).Font.Color = COUL_CYAN
    Next i
    'Paramètres
    Styliser_Bloc_Parametres_Dark ws, "B7:C7", "B8:C9"
    Styliser_Bloc_Parametres_Dark ws, "B11:C11", "B12:C14"
    ' Positiont des segments, boutons et de la barre de défilement
    For Each shp In ws.Shapes
        If shp.Type = 25 Then
            Select Case True
                Case LCase(shp.Name) Like "*nature*"
                    Positionner_Objet shp, ws.Range("B4").Left, ws.Range("B4").Top, _
                                      ws.Range("B4:C4").Width, 72
                Case LCase(shp.Name) Like "*secteur*"
                    Positionner_Objet shp, ws.Range("B4").Left, ws.Range("B4").Top + 80, _
                                      ws.Range("B4:C4").Width, 72
                Case LCase(shp.Name) Like "*nom*"
                    Positionner_Objet shp, ws.Range("B4").Left, ws.Range("B4").Top + 160, _
                                      ws.Range("B4:C4").Width, 82
            End Select
        ElseIf shp.Type = 8 Then ' Barre de défilement
            Positionner_Objet shp, ws.Range("I5").Left + 2, ws.Range("E5").Top, _
                              16, ws.Range("E5:E24").Height
        Else
            txt = LCase(Recuperer_Texte_Forme(shp))
            If txt Like "*retour*" Then
                Styliser_Bouton shp, ws.Range("E26").Left, ws.Range("E26").Top, _
                                140, 36, COUL_CARTE, COUL_SOUSTEXTE, COUL_BORDURE
            ElseIf txt Like "*analyser*" Then
                Styliser_Bouton shp, ws.Range("G26").Left, ws.Range("G26").Top, _
                                180, 36, COUL_CYAN, COUL_FOND, COUL_CYAN
            End If
        End If
    Next shp
End Sub

'Feuil3
Private Sub Refonte_Feuil3()
    Dim ws As Worksheet
    Dim shp As Shape
    Dim txt As String
    Dim i As Integer
    Dim leftBtn As Double, largBtn As Double
    Set ws = Sheets("Feuil3")
    ws.Activate
    Preparer_Fond_Sombre ws
    ' Largeurs calibrées sur toute la largeur
    ws.Columns("A:A").ColumnWidth = 12
    ws.Columns("B:B").ColumnWidth = 16
    ws.Columns("C:C").ColumnWidth = 9
    ws.Columns("D:D").ColumnWidth = 10
    ws.Columns("E:E").ColumnWidth = 6
    ws.Columns("F:F").ColumnWidth = 12
    ws.Columns("G:G").ColumnWidth = 6
    ws.Columns("H:H").ColumnWidth = 12
    ws.Columns("I:I").ColumnWidth = 18
    ws.Columns("J:J").ColumnWidth = 16
    ws.Columns("K:K").ColumnWidth = 3
    ws.Columns("L:L").ColumnWidth = 12
    ws.Columns("M:M").ColumnWidth = 11
    ws.Columns("N:N").ColumnWidth = 12
    ws.Columns("O:O").ColumnWidth = 24
    ws.Columns("P:P").ColumnWidth = 3
    ws.Rows("2:2").RowHeight = 34
    ws.Rows("4:18").RowHeight = 22
    ' Bandeau synthétique actif
    With ws.Range("A2:O2")
        .Interior.Color = COUL_ENTETE
        .Font.Color = COUL_TEXTE
        .Font.Bold = True
        .Font.Size = 10
        .VerticalAlignment = xlCenter
    End With
    ws.Range("B2, D2, J2").Font.Color = COUL_CYAN
    ws.Range("B2, D2, J2").Font.Size = 11
    'Graphique
    Agrandir_Et_Styliser_Graphique ws, 1, ws.Range("B4").Left, ws.Range("B4").Top, _
                                   ws.Range("B4:G4").Width, ws.Range("B4:B18").Height, "ANALYSE"
    'Indicateurs techniques
    With ws.Range("I4:J10")
        .Interior.Color = COUL_CARTE
        .Borders.Color = COUL_BORDURE
        .Borders.Weight = 2
        .Font.Size = 10
        .VerticalAlignment = xlCenter
    End With
    ws.Range("I4:I10").Font.Color = COUL_SOUSTEXTE
    ws.Range("I4:I10").Font.Bold = True
    ws.Range("J4:J10").Font.Color = COUL_TEXTE
    ws.Range("J4:J10").Font.Bold = True
    ws.Range("J4:J10").HorizontalAlignment = xlCenter
    If ws.Range("J10").Value = "Haussier" Then
        ws.Range("J10").Interior.Color = COUL_VERT_FOND
        ws.Range("J10").Font.Color = COUL_VERT
    ElseIf ws.Range("J10").Value = "Baissier" Then
        ws.Range("J10").Interior.Color = COUL_ROUGE_FOND
        ws.Range("J10").Font.Color = COUL_ROUGE
    End If
    '3 boutons sous les KPIs
    leftBtn = ws.Range("I12").Left
    largBtn = ws.Range("I12:J12").Width
    For Each shp In ws.Shapes
        If shp.Type <> 3 Then
            txt = LCase(Recuperer_Texte_Forme(shp))
            If txt Like "*backtest*" Then
                Styliser_Bouton shp, leftBtn, ws.Range("I12").Top + 2, largBtn, 44, _
                                COUL_VERT, COUL_FOND, COUL_VERT
            ElseIf txt Like "*exporter*" Then
                Styliser_Bouton shp, leftBtn, ws.Range("I12").Top + 54, largBtn, 44, _
                                COUL_ENTETE, COUL_TEXTE, COUL_CYAN
            ElseIf txt Like "*retour*" Then
                Styliser_Bouton shp, leftBtn, ws.Range("I12").Top + 106, largBtn, 44, _
                                COUL_CARTE, COUL_SOUSTEXTE, COUL_BORDURE
            End If
        End If
    Next shp
    'HISTORIQUE DES SIGNAUX
    ws.Range("L4:O18").UnMerge
    With ws.Range("L4:O4")
        .Merge
        .Interior.Color = COUL_ENTETE
        .Font.Color = COUL_CYAN
        .Font.Bold = True
        .Font.Size = 11
        .VerticalAlignment = xlCenter
    End With
    With ws.Range("L5:O5")
        .Interior.Color = COUL_CARTE
        .Font.Color = COUL_SOUSTEXTE
        .Font.Bold = True
        .Font.Size = 9
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.Color = COUL_BORDURE
        .Borders.Weight = 2
    End With
    For i = 6 To 18
        With ws.Range("L" & i & ":O" & i)
            .Interior.Color = COUL_CARTE
            .Font.Color = COUL_TEXTE
            .Font.Size = 10
            .Borders.Color = COUL_BORDURE
            .Borders.Weight = 2
            .VerticalAlignment = xlCenter
        End With
        If ws.Cells(i, 13).Value = "Achat" Then
            ws.Cells(i, 13).Interior.Color = COUL_VERT_FOND
            ws.Cells(i, 13).Font.Color = COUL_VERT
            ws.Cells(i, 13).Font.Bold = True
            ws.Cells(i, 13).HorizontalAlignment = xlCenter
        ElseIf ws.Cells(i, 13).Value = "Vente" Then
            ws.Cells(i, 13).Interior.Color = COUL_ROUGE_FOND
            ws.Cells(i, 13).Font.Color = COUL_ROUGE
            ws.Cells(i, 13).Font.Bold = True
            ws.Cells(i, 13).HorizontalAlignment = xlCenter
        End If
    Next i
End Sub

'Feuil4
Private Sub Refonte_Feuil4()
    Dim ws As Worksheet
    Dim shp As Shape
    Dim txt As String
    Dim derniere_ligne As Integer, i As Integer
    Set ws = Sheets("Feuil4")
    ws.Activate
    Preparer_Fond_Sombre ws
    ws.Columns("A:A").ColumnWidth = 3
    ws.Columns("B:B").ColumnWidth = 24
    ws.Columns("C:D").ColumnWidth = 10
    ws.Columns("E:E").ColumnWidth = 26
    ws.Columns("F:F").ColumnWidth = 10
    ws.Columns("G:H").ColumnWidth = 22
    ws.Columns("I:I").ColumnWidth = 14
    ws.Rows("2:2").RowHeight = 36
    ws.Rows("3:3").RowHeight = 24
    ws.Rows("5:8").RowHeight = 25
    ws.Rows("10:28").RowHeight = 20
    With ws.Range("B2:I2")
        .Interior.Color = COUL_ENTETE
        .Font.Color = COUL_CYAN
        .Font.Size = 15
        .Font.Bold = True
        .VerticalAlignment = xlCenter
    End With
    With ws.Range("B3:I3")
        .Interior.Color = COUL_CARTE
        .Font.Color = COUL_SOUSTEXTE
        .Font.Bold = True
        .Font.Size = 10
        .VerticalAlignment = xlCenter
    End With
    With ws.Range("B5:B6, E5:E6, H5:H6, B7:B8, E7:E8, H7:H8")
        .Interior.Color = COUL_CARTE
        .Borders.Color = COUL_BORDURE
        .Borders.Weight = 2
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    ws.Range("B5, E5, H5, B7, E7, H7").Font.Color = COUL_SOUSTEXTE
    ws.Range("B5, E5, H5, B7, E7, H7").Font.Size = 9
    ws.Range("B5, E5, H5, B7, E7, H7").Font.Bold = True
    ws.Range("B6, E6, H6, B8, E8, H8").Font.Color = COUL_TEXTE
    ws.Range("B6, E6, H6, B8, E8, H8").Font.Size = 14
    ws.Range("B6, E6, H6, B8, E8, H8").Font.Bold = True
    If IsNumeric(ws.Range("B6").Value) Then
        If ws.Range("B6").Value >= 0 Then
            ws.Range("B6").Font.Color = COUL_VERT
        Else
            ws.Range("B6").Font.Color = COUL_ROUGE
        End If
    End If
    ' Graphique Capital
    Agrandir_Et_Styliser_Graphique ws, 1, ws.Range("B10").Left, ws.Range("B10").Top, _
                                   ws.Range("B10:F10").Width - 12, ws.Range("B10:B28").Height, "CAPITAL"
    'LISTE DES TRADES
    With ws.Range("G10:I10")
        .Interior.Color = COUL_ENTETE
        .Font.Color = COUL_CYAN
        .Font.Bold = True
        .Font.Size = 11
    End With
    With ws.Range("G11:I11")
        .Interior.Color = COUL_CARTE
        .Font.Color = COUL_SOUSTEXTE
        .Font.Bold = True
        .Font.Size = 9
        .HorizontalAlignment = xlCenter
        .Borders.Color = COUL_BORDURE
        .Borders.Weight = 2
    End With
    derniere_ligne = ws.Range("G65536").End(xlUp).Row
    If derniere_ligne >= 12 Then
        For i = 12 To derniere_ligne
            With ws.Range("G" & i & ":I" & i)
                .Interior.Color = COUL_CARTE
                .Font.Color = COUL_TEXTE
                .Font.Size = 10
                .Borders.Color = COUL_BORDURE
                .Borders.Weight = 2
                .VerticalAlignment = xlCenter
            End With
            If IsNumeric(ws.Cells(i, 9).Value) Then
                If ws.Cells(i, 9).Value >= 0 Then
                    ws.Cells(i, 9).Interior.Color = COUL_VERT_FOND
                    ws.Cells(i, 9).Font.Color = COUL_VERT
                Else
                    ws.Cells(i, 9).Interior.Color = COUL_ROUGE_FOND
                    ws.Cells(i, 9).Font.Color = COUL_ROUGE
                End If
                ws.Cells(i, 9).Font.Bold = True
                ws.Cells(i, 9).HorizontalAlignment = xlCenter
            End If
        Next i
    End If
    For Each shp In ws.Shapes
        If shp.Type <> 3 Then
            txt = LCase(Recuperer_Texte_Forme(shp))
            If txt Like "*retour*" Then
                Styliser_Bouton shp, ws.Range("B30").Left, ws.Range("B30").Top, _
                                150, 36, COUL_CARTE, COUL_SOUSTEXTE, COUL_BORDURE
            ElseIf txt Like "*acceuil*" Or txt Like "*accueil*" Then
                Styliser_Bouton shp, ws.Range("B30").Left + 166, ws.Range("B30").Top, _
                                150, 36, COUL_ENTETE, COUL_CYAN, COUL_CYAN
            End If
        End If
    Next shp
End Sub

'SOUS-PROCÉDURES
Private Sub Preparer_Fond_Sombre(ws As Worksheet)
    ActiveWindow.View = xlNormalView
    ActiveWindow.DisplayGridlines = False
    ws.Cells.Interior.Color = COUL_FOND
    ws.Cells.Font.Name = POLICE_PRO
End Sub

Private Sub Positionner_Objet(shp As Shape, ByVal gauche As Double, ByVal haut As Double, _
                              ByVal largeur As Double, ByVal hauteur As Double)
    With shp
        .Left = gauche
        .Top = haut
        .Width = largeur
        .Height = hauteur
    End With
End Sub

Private Sub Styliser_Bouton(shp As Shape, ByVal gauche As Double, ByVal haut As Double, _
                            ByVal largeur As Double, ByVal hauteur As Double, _
                            ByVal coulFond As Long, ByVal coulTexte As Long, ByVal coulBord As Long)
    With shp
        .Left = gauche
        .Top = haut
        .Width = largeur
        .Height = hauteur
        .Fill.Solid
        .Fill.ForeColor.RGB = coulFond
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = coulBord
        .Line.Weight = 1.25
        .Shadow.Visible = msoFalse
        On Error Resume Next
        .TextFrame2.TextRange.Font.Name = POLICE_PRO
        .TextFrame2.TextRange.Font.Size = 11
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = coulTexte
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        On Error GoTo 0
    End With
End Sub

Private Function Recuperer_Texte_Forme(shp As Shape) As String
    On Error Resume Next
    Recuperer_Texte_Forme = Trim(shp.TextFrame2.TextRange.Text)
    On Error GoTo 0
End Function

Private Sub Styliser_Carte_KPI_Dark(ws As Worksheet, ByVal plTitre As String, _
                                    ByVal plValeur As String, ByVal plSous As String, _
                                    ByVal coulFondTitre As Long, ByVal coulAccent As Long)
    With ws.Range(plTitre)
        .Interior.Color = coulFondTitre
        .Font.Color = coulAccent
        .Font.Bold = True
        .Font.Size = 9
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    With ws.Range(plValeur)
        .Interior.Color = COUL_CARTE
        .Font.Color = coulAccent
        .Font.Bold = True
        .Font.Size = 18
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    With ws.Range(plSous)
        .Interior.Color = COUL_CARTE
        .Font.Color = COUL_SOUSTEXTE
        .Font.Italic = True
        .Font.Size = 8
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    With ws.Range(plTitre & "," & plValeur & "," & plSous)
        .Borders.Color = COUL_BORDURE
        .Borders.Weight = 2
    End With
End Sub

Private Sub Styliser_Bloc_Parametres_Dark(ws As Worksheet, ByVal plTitre As String, ByVal plCorps As String)
    With ws.Range(plTitre)
        .Interior.Color = COUL_ENTETE
        .Font.Color = COUL_CYAN
        .Font.Bold = True
        .Font.Size = 10
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    With ws.Range(plCorps)
        .Interior.Color = COUL_CARTE
        .Font.Color = COUL_TEXTE
        .Borders.Color = COUL_BORDURE
        .Borders.Weight = 2
        .Font.Size = 10
        .VerticalAlignment = xlCenter
    End With
End Sub

Private Sub Agrandir_Et_Styliser_Graphique(ws As Worksheet, ByVal indexGraph As Integer, _
                                           ByVal gauche As Double, ByVal haut As Double, _
                                           ByVal largeur As Double, ByVal hauteur As Double, _
                                           ByVal modeGraph As String)
    Dim chObj As ChartObject
    Dim ch As Chart
    If ws.ChartObjects.Count < indexGraph Then Exit Sub
    Set chObj = ws.ChartObjects(indexGraph)
    With chObj
        .Left = gauche
        .Top = haut
        .Width = largeur
        .Height = hauteur
    End With
    Set ch = chObj.Chart
    With ch
        ' Graphique avec textes foncés
        .ChartArea.Format.Fill.Solid
        .ChartArea.Format.Fill.ForeColor.RGB = COUL_BLANC
        .ChartArea.Format.Line.ForeColor.RGB = COUL_CYAN
        .ChartArea.Format.Line.Weight = 1.5
        .PlotArea.Format.Fill.Solid
        .PlotArea.Format.Fill.ForeColor.RGB = COUL_BLANC
        .ChartArea.Font.Name = POLICE_PRO
        .ChartArea.Font.Color = COUL_CARTE
        .ChartArea.Font.Size = 9
        If .HasTitle Then
            .ChartTitle.Font.Bold = True
            .ChartTitle.Font.Size = 13
            .ChartTitle.Font.Color = COUL_FOND
        End If
        If .HasLegend Then
            .Legend.Position = xlLegendPositionTop
            .Legend.Font.Color = COUL_FOND
            .Legend.Font.Size = 9
        End If
        On Error Resume Next
        .Axes(xlValue).MajorGridlines.Format.Line.ForeColor.RGB = RGB(226, 232, 240)
        .Axes(xlValue).TickLabels.Font.Color = COUL_CARTE
        .Axes(xlCategory).TickLabels.Font.Color = COUL_CARTE
        Select Case modeGraph
            Case "ACCUEIL"
                .SeriesCollection(1).Format.Line.ForeColor.RGB = COUL_BLEU_GRAPH
                .SeriesCollection(1).Format.Line.Weight = 2.25
                .SeriesCollection(2).MarkerBackgroundColor = COUL_VERT
                .SeriesCollection(2).MarkerForegroundColor = COUL_VERT
                .SeriesCollection(3).MarkerBackgroundColor = COUL_ROUGE
                .SeriesCollection(3).MarkerForegroundColor = COUL_ROUGE
            Case "ANALYSE"
                .SeriesCollection(1).Format.Line.ForeColor.RGB = COUL_BLEU_GRAPH
                .SeriesCollection(1).Format.Line.Weight = 2.25
                .SeriesCollection(2).Format.Line.ForeColor.RGB = COUL_OR
                .SeriesCollection(2).Format.Line.Weight = 1.75
                .SeriesCollection(3).Format.Line.ForeColor.RGB = COUL_VIOLET
                .SeriesCollection(3).Format.Line.Weight = 1.75
                .SeriesCollection(4).MarkerBackgroundColor = COUL_VERT
                .SeriesCollection(5).MarkerBackgroundColor = COUL_ROUGE
            Case "CAPITAL"
                .SeriesCollection(1).Format.Line.ForeColor.RGB = COUL_VERT
                .SeriesCollection(1).Format.Line.Weight = 2.5
        End Select
        On Error GoTo 0
    End With
End Sub

Private Sub Styliser_Segments_Dark()
    Dim sc As SlicerCache
    Dim sl As Slicer
    On Error Resume Next
    For Each sc In ThisWorkbook.SlicerCaches
        For Each sl In sc.Slicers
            sl.Style = "TerminalDark"
        Next sl
    Next sc
    On Error GoTo 0
End Sub

Private Sub Colorer_Onglets_Pro()
    Sheets("Acceuil").Tab.Color = COUL_CYAN
    Sheets("Feuil2").Tab.Color = COUL_ENTETE
    Sheets("Feuil3").Tab.Color = COUL_VERT
    Sheets("Feuil4").Tab.Color = COUL_OR
End Sub
