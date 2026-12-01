Attribute VB_Name = "mImport"
Option Explicit

'Module d'import des cours
'  Macros (boutons sur la feuille Accueil) :

'Paramètres modifiables
Private Const PERIODE_DEFAUT As String = "1y"
Private Const NB_DECIMALES As Integer = 2
Private Const JOURS_RECOUVREMENT As Long = 7
Private Const URL_YAHOO As String = "https://query2.finance.yahoo.com/v8/finance/chart/"

'Noms des objets
Private Const FEUIL_TICKERS As String = "Tickers"
Private Const FEUIL_BASE As String = "BaseGlobale"
Private Const FEUIL_JOURNAL As String = "Journal"
Private Const TBL_TICKERS As String = "T_Tickers"
Private Const TBL_COURS As String = "T_Cours"
Private Const TBL_JOURNAL As String = "T_Journal"

'Colonnes de T_Cours
Private Const C_TICKER As Long = 1
Private Const C_DATE As Long = 2
Private Const C_OPEN As Long = 3
Private Const C_HIGH As Long = 4
Private Const C_LOW As Long = 5
Private Const C_CLOSE As Long = 6
Private Const C_VOLUME As Long = 7
Private Const NB_COL As Long = 7

'Variables de travail
Private mBase As Variant
Private mNbBase As Long
Private mNouv() As Variant
Private mNbNouv As Long
Private mIndex As Object
Private mDerniere As Object

'  MACROS PUBLIQUES
Public Sub ImporterCours()
    Dim saisie As String, periode As String
    Dim tickers As Collection
    saisie = InputBox("Quels tickers importer ?" & vbCrLf & vbCrLf & _
        "- TOUS : tous les tickers actifs de la feuille Tickers" & vbCrLf & _
        "- ou une liste séparée par des virgules (ex : AAPL, MSFT, MC.PA)" & vbCrLf & vbCrLf & _
        "Un ticker absent de la feuille Tickers y sera ajouté.", "Import - tickers", "TOUS")
    If StrPtr(saisie) = 0 Then Exit Sub
    periode = InputBox("Période à importer :" & vbCrLf & _
        "1mo, 3mo, 6mo, 1y, 2y, 5y, 10y, ytd, max", "Import - période", PERIODE_DEFAUT)
    If StrPtr(periode) = 0 Then Exit Sub
    periode = LCase$(Trim$(periode))
    If periode = "" Then periode = PERIODE_DEFAUT
    If Not PeriodeValide(periode) Then
        MsgBox "Période non reconnue : " & periode, vbExclamation
        Exit Sub
    End If
    Set tickers = ListeTickers(saisie)
    If tickers.Count = 0 Then
        MsgBox "Aucun ticker à importer.", vbExclamation
        Exit Sub
    End If
    Executer tickers, periode
End Sub

Public Sub MettreAJour()
    Dim tickers As Collection
    Set tickers = ListeTickers("TOUS")
    If tickers.Count = 0 Then
        MsgBox "Aucun ticker actif dans la feuille Tickers.", vbExclamation
        Exit Sub
    End If
    Executer tickers, ""
End Sub

Public Sub ViderBase()
    Dim lo As ListObject
    If MsgBox("Effacer TOUTES les lignes de cours ?" & vbCrLf & _
              "(la structure de la table est conservée)", _
              vbYesNo + vbExclamation + vbDefaultButton2, "Vider la base") <> vbYes Then Exit Sub
    Set lo = TableCours()
    If Not lo.DataBodyRange Is Nothing Then lo.DataBodyRange.Delete
    Journaliser "(tous)", "-", 0, 0, 0, "Base vidée"
    MsgBox "Base vidée.", vbInformation
End Sub

'  MOTEUR D'IMPORT
Private Sub Executer(tickers As Collection, ByVal periode As String)
    Dim req As Object, ticker As Variant
    Dim n As Long, calc As Long
    Dim query As String, libelle As String, statut As String
    Dim nRecu As Long, nAjout As Long, nMaj As Long
    Dim totAjout As Long, totMaj As Long, nErreurs As Long
    On Error GoTo Erreur
    calc = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    ChargerBase
    Set req = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    req.setTimeouts 5000, 5000, 15000, 15000
    For Each ticker In tickers
        n = n + 1
        Application.StatusBar = "Import " & ticker & " (" & n & "/" & tickers.Count & ")..."
        DoEvents
        If periode = "" Then
            query = RequeteMaj(CStr(ticker), libelle)
        Else
            query = "range=" & periode
            libelle = periode
        End If
        statut = ImporterTicker(req, CStr(ticker), query, nRecu, nAjout, nMaj)
        If statut <> "OK" Then nErreurs = nErreurs + 1
        totAjout = totAjout + nAjout
        totMaj = totMaj + nMaj
        Journaliser CStr(ticker), libelle, nRecu, nAjout, nMaj, statut
    Next ticker
    If totAjout + totMaj > 0 Then EcrireBase
    Application.StatusBar = False
    Application.Calculation = calc
    Application.ScreenUpdating = True
    MsgBox "Import terminé." & vbCrLf & vbCrLf & _
           "Tickers traités : " & tickers.Count & vbCrLf & _
           "Nouvelles lignes : " & totAjout & vbCrLf & _
           "Lignes déjà présentes (mises à jour) : " & totMaj & vbCrLf & _
           "Tickers en erreur : " & nErreurs & IIf(nErreurs > 0, "  (voir la feuille Journal)", ""), _
           IIf(nErreurs > 0, vbExclamation, vbInformation), "Import des cours"
    Exit Sub
Erreur:
    Application.StatusBar = False
    Application.Calculation = calc
    Application.ScreenUpdating = True
    MsgBox "Erreur pendant l'import : " & Err.Description, vbCritical, "Import des cours"
End Sub

' Télécharge un ticker et fusionne ses lignes dans la base en mémoire.
' Renvoie "OK" ou un message d'erreur
Private Function ImporterTicker(req As Object, ByVal ticker As String, ByVal query As String, _
        ByRef nRecu As Long, ByRef nAjout As Long, ByRef nMaj As Long) As String
    Dim json As String
    Dim ts As Variant, ouv As Variant, hau As Variant, bas As Variant, clo As Variant, vol As Variant
    Dim decalage As Double, j As Long, nMax As Long, k As Long
    Dim d As Date, cle As String, volume As Double
    nRecu = 0: nAjout = 0: nMaj = 0
    On Error Resume Next
    req.Open "GET", URL_YAHOO & ticker & "?interval=1d&" & query, False
    req.setRequestHeader "User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36"
    req.send
    If Err.Number <> 0 Then
        ImporterTicker = "Erreur réseau : " & Err.Description
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0
    If req.Status = 404 Then ImporterTicker = "Ticker introuvable sur Yahoo": Exit Function
    If req.Status <> 200 Then ImporterTicker = "Erreur HTTP " & req.Status: Exit Function
    json = Replace(Replace(req.responseText, vbCr, ""), vbLf, "")
    ts = ExtraireTableau(json, "timestamp")
    ouv = ExtraireTableau(json, "open")
    hau = ExtraireTableau(json, "high")
    bas = ExtraireTableau(json, "low")
    clo = ExtraireTableau(json, "close")
    vol = ExtraireTableau(json, "volume")
    If IsEmpty(ts) Then ImporterTicker = "Aucune donnée sur la période": Exit Function
    If IsEmpty(ouv) Or IsEmpty(hau) Or IsEmpty(bas) Or IsEmpty(clo) Then
        ImporterTicker = "Réponse Yahoo incomplète": Exit Function
    End If
    ' Décalage horaire de la place de cotation -> date locale de la séance
    decalage = Val(ExtraireValeur(json, "gmtoffset"))
    nMax = UBound(ts)
    If UBound(ouv) < nMax Then nMax = UBound(ouv)
    If UBound(hau) < nMax Then nMax = UBound(hau)
    If UBound(bas) < nMax Then nMax = UBound(bas)
    If UBound(clo) < nMax Then nMax = UBound(clo)
    For j = 0 To nMax
        If ouv(j) <> "null" And hau(j) <> "null" And bas(j) <> "null" And clo(j) <> "null" Then
            d = DateSerial(1970, 1, 1) + Int((Val(ts(j)) + decalage) / 86400#)
            volume = 0
            If Not IsEmpty(vol) Then
                If j <= UBound(vol) Then
                    If vol(j) <> "null" Then volume = Val(vol(j))
                End If
            End If
            cle = ticker & "|" & CLng(d)
            nRecu = nRecu + 1
            If mIndex.Exists(cle) Then
                k = mIndex(cle)
                If k > 0 Then nMaj = nMaj + 1
            Else
                If mNbNouv = UBound(mNouv, 2) Then ReDim Preserve mNouv(1 To NB_COL, 1 To mNbNouv * 2)
                mNbNouv = mNbNouv + 1
                k = -mNbNouv
                mIndex.Add cle, k
                nAjout = nAjout + 1
            End If
            PoserLigne k, ticker, d, Prix(ouv(j)), Prix(hau(j)), Prix(bas(j)), Prix(clo(j)), volume
        End If
    Next j
    CompleterReferentiel ticker, json
    ImporterTicker = "OK"
End Function

' Ecrit une ligne dans la base existante ou dans les nouvelles lignes
Private Sub PoserLigne(ByVal k As Long, ByVal ticker As String, ByVal d As Date, _
        ByVal o As Double, ByVal h As Double, ByVal l As Double, ByVal c As Double, ByVal v As Double)
    If k > 0 Then
        mBase(k, C_TICKER) = ticker: mBase(k, C_DATE) = d
        mBase(k, C_OPEN) = o: mBase(k, C_HIGH) = h: mBase(k, C_LOW) = l
        mBase(k, C_CLOSE) = c: mBase(k, C_VOLUME) = v
    Else
        k = -k
        mNouv(C_TICKER, k) = ticker: mNouv(C_DATE, k) = d
        mNouv(C_OPEN, k) = o: mNouv(C_HIGH, k) = h: mNouv(C_LOW, k) = l
        mNouv(C_CLOSE, k) = c: mNouv(C_VOLUME, k) = v
    End If
End Sub

' Charge T_Cours en mémoire et indexe chaque (Ticker, Date)
Private Sub ChargerBase()
    Dim lo As ListObject, i As Long, t As String, cle As String
    Set lo = TableCours()
    Set mIndex = CreateObject("Scripting.Dictionary")
    Set mDerniere = CreateObject("Scripting.Dictionary")
    mNbBase = 0
    mNbNouv = 0
    ReDim mNouv(1 To NB_COL, 1 To 1000)
    mBase = Empty
    If lo.DataBodyRange Is Nothing Then Exit Sub
    mBase = lo.DataBodyRange.Value
    mNbBase = UBound(mBase, 1)
    For i = 1 To mNbBase
        t = UCase$(Trim$(CStr(mBase(i, C_TICKER))))
        If t <> "" And IsDate(mBase(i, C_DATE)) Then
            mBase(i, C_TICKER) = t
            mBase(i, C_DATE) = CDate(Int(CDbl(CDate(mBase(i, C_DATE)))))
            cle = t & "|" & CLng(mBase(i, C_DATE))
            If Not mIndex.Exists(cle) Then mIndex.Add cle, i
            If mDerniere.Exists(t) Then
                If mBase(i, C_DATE) > mDerniere(t) Then mDerniere(t) = mBase(i, C_DATE)
            Else
                mDerniere.Add t, mBase(i, C_DATE)
            End If
        End If
    Next i
End Sub

' Réécrit T_Cours, applique les formats, trie Ticker puis Date
Private Sub EcrireBase()
    Dim lo As ListObject, sortie() As Variant
    Dim i As Long, c As Long, total As Long
    Set lo = TableCours()
    total = mNbBase + mNbNouv
    If total = 0 Then Exit Sub
    ReDim sortie(1 To total, 1 To NB_COL)
    For i = 1 To mNbBase
        For c = 1 To NB_COL
            sortie(i, c) = mBase(i, c)
        Next c
    Next i
    For i = 1 To mNbNouv
        For c = 1 To NB_COL
            sortie(mNbBase + i, c) = mNouv(c, i)
        Next c
    Next i
    lo.Resize lo.HeaderRowRange.Resize(total + 1)
    lo.DataBodyRange.Value = sortie
    lo.ListColumns(C_DATE).DataBodyRange.NumberFormat = "dd/mm/yyyy"
    lo.ListColumns(C_OPEN).DataBodyRange.Resize(, 4).NumberFormat = "#,##0.00"
    lo.ListColumns(C_VOLUME).DataBodyRange.NumberFormat = "#,##0"
    With lo.Sort
        .SortFields.Clear
        .SortFields.Add Key:=lo.ListColumns(C_TICKER).DataBodyRange, SortOn:=xlSortOnValues, Order:=xlAscending
        .SortFields.Add Key:=lo.ListColumns(C_DATE).DataBodyRange, SortOn:=xlSortOnValues, Order:=xlAscending
        .Header = xlYes
        .Apply
    End With
End Sub

'  REFERENTIEL ET JOURNAL
Private Function ListeTickers(ByVal saisie As String) As Collection
    Dim res As New Collection, lo As ListObject, v As Variant, i As Long
    Dim colT As Long, colA As Long, t As String
    saisie = UCase$(Replace(Replace(saisie, " ", ""), ";", ","))
    If saisie = "" Or saisie = "TOUS" Then
        Set lo = ThisWorkbook.Worksheets(FEUIL_TICKERS).ListObjects(TBL_TICKERS)
        If Not lo.DataBodyRange Is Nothing Then
            colT = lo.ListColumns("Ticker").Index
            colA = lo.ListColumns("Actif").Index
            v = lo.DataBodyRange.Value
            For i = 1 To UBound(v, 1)
                t = UCase$(Trim$(CStr(v(i, colT))))
                If t <> "" And UCase$(Trim$(CStr(v(i, colA)))) = "OUI" Then AjouterUnique res, t
            Next i
        End If
    Else
        For Each v In Split(saisie, ",")
            If v <> "" Then AjouterUnique res, CStr(v)
        Next v
    End If
    Set ListeTickers = res
End Function

Private Sub AjouterUnique(c As Collection, ByVal t As String)
    On Error Resume Next
    c.Add t, t
    On Error GoTo 0
End Sub

' Ajoute le ticker à T_Tickers s'il n'y est pas ; sinon complète les cases vides
Private Sub CompleterReferentiel(ByVal ticker As String, ByVal json As String)
    Dim lo As ListObject, lr As ListRow, r As Range, i As Long
    Dim nom As String, typ As String, devise As String
    nom = ExtraireValeur(json, "longName")
    If nom = "" Then nom = ExtraireValeur(json, "shortName")
    typ = TypeInstrument(ExtraireValeur(json, "instrumentType"))
    devise = ExtraireValeur(json, "currency")
    Set lo = ThisWorkbook.Worksheets(FEUIL_TICKERS).ListObjects(TBL_TICKERS)
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.ListRows.Count
            Set r = lo.ListRows(i).Range
            If UCase$(Trim$(CStr(r.Cells(1, lo.ListColumns("Ticker").Index).Value))) = ticker Then
                RemplirSiVide r.Cells(1, lo.ListColumns("Nom").Index), nom
                RemplirSiVide r.Cells(1, lo.ListColumns("Type").Index), typ
                RemplirSiVide r.Cells(1, lo.ListColumns("Devise").Index), devise
                Exit Sub
            End If
        Next i
    End If
    Set lr = lo.ListRows.Add
    lr.Range.Cells(1, lo.ListColumns("Ticker").Index).Value = ticker
    lr.Range.Cells(1, lo.ListColumns("Nom").Index).Value = nom
    lr.Range.Cells(1, lo.ListColumns("Type").Index).Value = typ
    lr.Range.Cells(1, lo.ListColumns("Devise").Index).Value = devise
    lr.Range.Cells(1, lo.ListColumns("Actif").Index).Value = "Oui"
End Sub

Private Sub RemplirSiVide(ByVal cellule As Range, ByVal valeur As String)
    If Trim$(CStr(cellule.Value)) = "" And valeur <> "" Then cellule.Value = valeur
End Sub

Private Function TypeInstrument(ByVal t As String) As String
    Select Case UCase$(t)
        Case "EQUITY": TypeInstrument = "Action"
        Case "ETF": TypeInstrument = "ETF"
        Case "INDEX": TypeInstrument = "Indice"
        Case "MUTUALFUND": TypeInstrument = "Fonds"
        Case "CRYPTOCURRENCY": TypeInstrument = "Crypto"
        Case "CURRENCY": TypeInstrument = "Devise"
        Case "FUTURE": TypeInstrument = "Future"
        Case Else: TypeInstrument = t
    End Select
End Function

Private Sub Journaliser(ByVal ticker As String, ByVal periode As String, ByVal nRecu As Long, _
        ByVal nAjout As Long, ByVal nMaj As Long, ByVal statut As String)
    Dim lo As ListObject, lr As ListRow
    Set lo = ThisWorkbook.Worksheets(FEUIL_JOURNAL).ListObjects(TBL_JOURNAL)
    Set lr = lo.ListRows.Add
    lr.Range.Value = Array(Now, ticker, periode, nRecu, nAjout, nMaj, statut)
End Sub

'  OUTILS
Private Function TableCours() As ListObject
    Set TableCours = ThisWorkbook.Worksheets(FEUIL_BASE).ListObjects(TBL_COURS)
End Function

Private Function PeriodeValide(ByVal p As String) As Boolean
    PeriodeValide = InStr(1, "|1d|5d|1mo|3mo|6mo|1y|2y|5y|10y|ytd|max|", "|" & p & "|") > 0
End Function

' Requête "depuis la dernière date connue - N jours"
Private Function RequeteMaj(ByVal ticker As String, ByRef libelle As String) As String
    Dim depuis As Date
    If mDerniere.Exists(ticker) Then
        depuis = mDerniere(ticker) - JOURS_RECOUVREMENT
        RequeteMaj = "period1=" & UnixTime(depuis) & "&period2=" & UnixTime(Date + 1)
        libelle = "maj depuis " & Format$(depuis, "dd/mm/yyyy")
    Else
        RequeteMaj = "range=" & PERIODE_DEFAUT
        libelle = PERIODE_DEFAUT & " (nouveau)"
    End If
End Function

Private Function UnixTime(ByVal d As Date) As String
    UnixTime = Format$((CDbl(d) - CDbl(DateSerial(1970, 1, 1))) * 86400#, "0")
End Function

' Prix Yahoo -> Double arrondi
Private Function Prix(ByVal s As String) As Double
    Prix = Round(Val(s), NB_DECIMALES)
End Function

' Renvoie le contenu de "cle":[ ... ] sous forme de tableau de chaînes, ou Empty
Private Function ExtraireTableau(ByVal json As String, ByVal cle As String) As Variant
    Dim p As Long, q As Long
    p = InStr(1, json, """" & cle & """:[", vbBinaryCompare)
    If p = 0 Then
        ExtraireTableau = Empty
        Exit Function
    End If
    p = p + Len(cle) + 4
    q = InStr(p, json, "]")
    If q = 0 Then
        ExtraireTableau = Empty
        Exit Function
    End If
    ExtraireTableau = Split(Mid$(json, p, q - p), ",")
End Function

' Renvoie la valeur simple de "cle": (texte ou nombre), ou "" si absente
Private Function ExtraireValeur(ByVal json As String, ByVal cle As String) As String
    Dim p As Long, q As Long, s As String
    p = InStr(1, json, """" & cle & """:", vbBinaryCompare)
    If p = 0 Then Exit Function
    p = p + Len(cle) + 3
    If Mid$(json, p, 1) = """" Then
        q = InStr(p + 1, json, """")
        If q = 0 Then Exit Function
        s = Mid$(json, p + 1, q - p - 1)
        s = Replace(s, "&", "&")
        s = Replace(s, "'", "'")
    Else
        q = p
        Do While q <= Len(json)
            If InStr(",}]", Mid$(json, q, 1)) > 0 Then Exit Do
            q = q + 1
        Loop
        s = Trim$(Mid$(json, p, q - p))
    End If
    ExtraireValeur = s
End Function
