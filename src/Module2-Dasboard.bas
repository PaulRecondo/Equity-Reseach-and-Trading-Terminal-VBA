Attribute VB_Name = "Module2"
Option Explicit
' Variables globales au module pour mémoriser la liste filtrée et faire défiler le tableau
Private TabEntreprises() As Variant
Private NbEntreprises As Long
Private Const LIGNES_VISIBLES As Long = 20

' ==== Macro Acceuil et vers Feuil2 ====

'MACRO DU BOUTON "ANALYSER"
 Sub AnalyserDepuisAccueil()
    Dim wsTCD As Worksheet
    Dim wsFeuil2 As Worksheet
    Dim derniereLigne As Long
    Dim i As Long
    Dim valTicker As String, valNom As String
    Dim sb As Shape
    Set wsTCD = ThisWorkbook.Sheets("TCD_Filtres")
    Set wsFeuil2 = ThisWorkbook.Sheets("Feuil2")
    'Actualiser le TCD selon les Slicers actifs
    wsTCD.PivotTables(1).RefreshTable
    'Récupérer toutes les entreprises valides en mémoire
    derniereLigne = wsTCD.Cells(wsTCD.Rows.Count, 1).End(xlUp).Row
    ReDim TabEntreprises(1 To derniereLigne, 1 To 4)
    NbEntreprises = 0
    For i = 1 To derniereLigne
        valTicker = Trim(CStr(wsTCD.Cells(i, 1).Value))
        valNom = Trim(CStr(wsTCD.Cells(i, 2).Value))
        ' On garde uniquement les vraies lignes d'entreprises
        If valTicker <> "" And valTicker <> "Ticker" And _
           valTicker <> "Étiquettes de lignes" And valTicker <> "(vide)" And _
           valTicker <> "Total général" And valNom <> "" Then
            NbEntreprises = NbEntreprises + 1
            TabEntreprises(NbEntreprises, 1) = valTicker
            TabEntreprises(NbEntreprises, 2) = valNom
            TabEntreprises(NbEntreprises, 3) = wsTCD.Cells(i, 3).Value ' Nature
            TabEntreprises(NbEntreprises, 4) = wsTCD.Cells(i, 4).Value ' Secteur
        End If
    Next i
    'Basculer sur la Feuil2 et paramétrer la barre de défilement
    wsFeuil2.Activate
    On Error Resume Next
    For Each sb In wsFeuil2.Shapes
        If sb.FormControlType = xlScrollBar Then
            sb.ControlFormat.Min = 1
            sb.ControlFormat.Max = Application.WorksheetFunction.Max(1, NbEntreprises - LIGNES_VISIBLES + 1)
            sb.ControlFormat.SmallChange = 1
            sb.ControlFormat.LargeChange = LIGNES_VISIBLES
            sb.ControlFormat.Value = 1
        End If
    Next sb
    On Error GoTo 0
    'Afficher les 20 premières lignes
    If NbEntreprises > 0 Then
        Call AfficherFenetreTableau(1)
        wsFeuil2.Range("E5").Select
    Else
        wsFeuil2.Range("E5:H24").ClearContents
        MsgBox "Aucune entreprise ne correspond à ces filtres.", vbInformation, "Aucun résultat"
    End If
End Sub

'MACRO DE DÉFILEMENT DU TABLEAU CENTRAL
 Sub DefilerTableauFeuil2()
    Dim wsFeuil2 As Worksheet
    Dim sb As Shape
    Dim oleObj As OLEObject
    Dim indexDepart As Long, maxPos As Long
    Set wsFeuil2 = ThisWorkbook.Sheets("Feuil2")
    'Si la mémoire VBA a été réinitialisée, recharger la liste depuis TCD_Filtres
    If NbEntreprises = 0 Then
        Call RechargerEntreprisesDepuisTCD
    End If
    If NbEntreprises = 0 Then Exit Sub
    'Calculer la position maximale autorisée de la barre
    If NbEntreprises > LIGNES_VISIBLES Then
        maxPos = NbEntreprises - LIGNES_VISIBLES + 1
    Else
        maxPos = 1
    End If
    indexDepart = 1
    'Barre de défilement "Contrôle de formulaire"
    For Each sb In wsFeuil2.Shapes
        If sb.Type = msoFormControl Then
            If sb.FormControlType = xlScrollBar Then
                With sb.ControlFormat
                    .Min = 1
                    .Max = maxPos
                    .SmallChange = 1
                    .LargeChange = LIGNES_VISIBLES
                    indexDepart = .Value
                End With
                Exit For
            End If
        End If
    Next sb
    'Barre de défilement "Contrôle ActiveX" (si aucune barre Formulaire trouvée)
    For Each oleObj In wsFeuil2.OLEObjects
        If InStr(1, oleObj.progID, "ScrollBar", vbTextCompare) > 0 Then
            With oleObj.Object
                .Min = 1
                .Max = maxPos
                .SmallChange = 1
                .LargeChange = LIGNES_VISIBLES
                indexDepart = .Value
            End With
            Exit For
        End If
    Next oleObj
    ' Sécuriser l'indice entre 1 et maxPos
    If indexDepart < 1 Then indexDepart = 1
    If indexDepart > maxPos Then indexDepart = maxPos
    Call AfficherFenetreTableau(indexDepart)
End Sub

Private Sub AfficherFenetreTableau(ByVal indexDepart As Long)
    Dim wsFeuil2 As Worksheet
    Dim tabVisible(1 To LIGNES_VISIBLES, 1 To 4) As Variant
    Dim k As Long, idxSource As Long
    Set wsFeuil2 = ThisWorkbook.Sheets("Feuil2")
    wsFeuil2.Range("E5:H24").ClearContents
    If NbEntreprises = 0 Then Exit Sub
    For k = 1 To LIGNES_VISIBLES
        idxSource = indexDepart + k - 1
        If idxSource <= NbEntreprises Then
            tabVisible(k, 1) = TabEntreprises(idxSource, 1)
            tabVisible(k, 2) = TabEntreprises(idxSource, 2)
            tabVisible(k, 3) = TabEntreprises(idxSource, 3)
            tabVisible(k, 4) = TabEntreprises(idxSource, 4)
        End If
    Next k
    wsFeuil2.Range("E5:H24").Value = tabVisible
End Sub

Private Sub RechargerEntreprisesDepuisTCD()
    Dim wsTCD As Worksheet
    Dim pt As PivotTable
    Dim plageTCD As Range
    Dim r As Long
    Dim tickerVal As String
    On Error Resume Next
    Set wsTCD = ThisWorkbook.Sheets("TCD_Filtres")
    If Not wsTCD Is Nothing Then
        If wsTCD.PivotTables.Count > 0 Then Set pt = wsTCD.PivotTables(1)
    End If
    On Error GoTo 0
    If pt Is Nothing Then Exit Sub
    Set plageTCD = pt.TableRange1
    ReDim TabEntreprises(1 To plageTCD.Rows.Count, 1 To 4)
    NbEntreprises = 0
    For r = 2 To plageTCD.Rows.Count
        tickerVal = Trim(CStr(plageTCD.Cells(r, 1).Value))
        If tickerVal <> "" And tickerVal <> "(vide)" And tickerVal <> "(blank)" And _
           LCase(tickerVal) <> "total général" And LCase(tickerVal) <> "ticker" Then
            NbEntreprises = NbEntreprises + 1
            TabEntreprises(NbEntreprises, 1) = tickerVal
            TabEntreprises(NbEntreprises, 2) = Trim(CStr(plageTCD.Cells(r, 2).Value))
            TabEntreprises(NbEntreprises, 3) = Trim(CStr(plageTCD.Cells(r, 3).Value))
            TabEntreprises(NbEntreprises, 4) = Trim(CStr(plageTCD.Cells(r, 4).Value))
        End If
    Next r
End Sub

