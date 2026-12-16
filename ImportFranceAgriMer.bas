Attribute VB_Name = "ImportFranceAgriMer"
Option Explicit
Option Private Module

' ============================================================================
' Module : ImportFranceAgriMer
' Import de l'historique des prix FranceAgriMer (céréales et oléoprotéagineux)
' via l'export CSV de l'API tabulaire data.gouv.fr.
' Unité des prix : euros par tonne.
'
' Deux feuilles sont produites :
'   - "FranceAgriMer brut"  : données trimestrielles telles que publiées
'   - "Prix FranceAgriMer"  : format long, une ligne par produit et par année,
'                             moyenne de 4 trimestres (voir BuildAnnualAverages)
' ============================================================================

Private Const CSV_URL As String = _
    "https://tabular-api.data.gouv.fr/api/resources/d146089e-6e34-4a2f-be1f-9a25fdcb954c/data/csv/"
Private Const HTTP_OK As Long = 200

' Point d'entrée : télécharge, nettoie, calcule puis écrit dans les deux feuilles.
' Mise à jour et import complet : même traitement (un seul fichier, rapide).
' Les feuilles ne sont vidées qu'après un téléchargement réussi.
Public Function ImporterPrixFranceAgriMer(ByVal majSeulement As Boolean) As String
    Dim csvText As String, records As Collection, header As Collection, rows As Collection
    Dim trimCol As Long, campCol As Long, annual As Variant

    csvText = DownloadText(CSV_URL)
    Set records = ParseCsv(csvText, DetectDelimiter(csvText))
    If records.Count < 2 Then Err.Raise vbObjectError + 10, "FranceAgriMer", "Le CSV reçu est vide."

    Set header = records(1)
    trimCol = FindColumn(header, "Trimestre")
    campCol = FindColumn(header, "Campagne")
    If trimCol = 0 Or campCol = 0 Then
        Err.Raise vbObjectError + 11, "FranceAgriMer", "Colonnes 'Trimestre' / 'Campagne' introuvables dans l'en-tête."
    End If

    ' On écarte les notes de bas de page (lignes dont le trimestre n'est pas 1 à 4)
    Set rows = FilterDataRows(records, trimCol)

    annual = BuildAnnualAverages(header, rows, trimCol, campCol)
    If IsEmpty(annual) Then
        Err.Raise vbObjectError + 13, "FranceAgriMer", "Aucune moyenne annuelle calculable (il faut 4 trimestres complets)."
    End If

    WriteRawSheet FeuilleCible(F_FAM_BRUT), header, rows, campCol
    WriteAnnualSheet FeuilleCible(F_FAM), annual

    ImporterPrixFranceAgriMer = rows.Count & " lignes trimestrielles, " & UBound(annual, 1) & _
                                " moyennes annuelles (" & ChrW(8364) & "/tonne)."
End Function

' ----------------------------------------------------------------------------
' Calcul des moyennes annuelles
' ----------------------------------------------------------------------------

' Renvoie un tableau (1..n, 1..4) : Produit, Année, Unité, Prix moyen.
' Renvoie Empty si aucune moyenne n'est calculable.
'
' Règle : la moyenne de l'année civile N est la moyenne de 4 trimestres :
'   - T3 et T4 de la campagne (N-1)/N   (janvier à juin N)
'   - T1 et T2 de la campagne N/(N+1)   (juillet à décembre N)
' Exemple 2025 : T3 et T4 de "2024/25" + T1 et T2 de "2025/26".
' Si l'un des 4 trimestres n'a pas de prix, aucune moyenne n'est produite
' pour ce couple produit/année (pas de moyenne sur 3 valeurs).
Public Function BuildAnnualAverages(ByVal header As Collection, ByVal rows As Collection, _
                                    ByVal trimCol As Long, ByVal campCol As Long) As Variant
    Dim i As Long, j As Long, y As Long, t As Long
    Dim minY As Long, maxY As Long
    Dim rec As Collection

    ' Plage des années de début de campagne
    minY = 9999: maxY = 0
    For i = 1 To rows.Count
        Set rec = rows(i)
        y = ParseCampaignStart(rec(campCol))
        If y > 0 Then
            If y < minY Then minY = y
            If y > maxY Then maxY = y
        End If
    Next i
    If maxY = 0 Then Exit Function

    ' prices(colonne, année de début de campagne, trimestre) ; Empty = pas de prix
    Dim nCols As Long: nCols = header.Count
    Dim prices() As Variant
    ReDim prices(1 To nCols, minY To maxY, 1 To 4)

    For i = 1 To rows.Count
        Set rec = rows(i)
        y = ParseCampaignStart(rec(campCol))
        t = CLng(Val(rec(trimCol)))
        If y > 0 And t >= 1 And t <= 4 Then
            For j = 1 To nCols
                If j <= rec.Count And IsProductColumn(header(j)) Then
                    prices(j, y, t) = ParseNumber(rec(j))
                End If
            Next j
        End If
    Next i

    ' Calcul de la moyenne de chaque produit pour chaque année civile
    Dim results As New Collection
    Dim avg As Variant
    Dim unitLabel As String: unitLabel = ChrW(8364) & "/tonne"
    For j = 1 To nCols
        If IsProductColumn(header(j)) Then
            For y = minY + 1 To maxY
                avg = AverageOfFour(prices(j, y - 1, 3), prices(j, y - 1, 4), _
                                    prices(j, y, 1), prices(j, y, 2))
                If Not IsEmpty(avg) Then results.Add Array(Trim$(header(j)), y, unitLabel, avg)
            Next y
        End If
    Next j
    If results.Count = 0 Then Exit Function

    Dim out() As Variant, k As Long, c As Long, item As Variant
    ReDim out(1 To results.Count, 1 To 4)
    For k = 1 To results.Count
        item = results(k)
        For c = 1 To 4
            out(k, c) = item(c - 1)
        Next c
    Next k
    BuildAnnualAverages = out
End Function

' Moyenne de 4 valeurs, ou Empty si l'une d'elles est absente.
Public Function AverageOfFour(ByVal a As Variant, ByVal b As Variant, _
                              ByVal c As Variant, ByVal d As Variant) As Variant
    If IsEmpty(a) Or IsEmpty(b) Or IsEmpty(c) Or IsEmpty(d) Then Exit Function
    AverageOfFour = (a + b + c + d) / 4
End Function

' Année de début d'une campagne : "2024/25" ou "2024/2025" -> 2024. 0 si illisible.
Public Function ParseCampaignStart(ByVal campaign As String) As Long
    campaign = Trim$(campaign)
    If Len(campaign) >= 4 Then
        If Left$(campaign, 4) Like "####" Then ParseCampaignStart = CLng(Left$(campaign, 4))
    End If
End Function

' Vrai si la colonne contient des prix (ni Trimestre, ni Campagne, ni identifiant technique).
Private Function IsProductColumn(ByVal headerName As String) As Boolean
    headerName = Trim$(headerName)
    IsProductColumn = Not (Left$(headerName, 9) = "Trimestre" Or _
                           Left$(headerName, 8) = "Campagne" Or _
                           Left$(headerName, 2) = "__")
End Function

' ----------------------------------------------------------------------------
' Téléchargement et lecture du CSV
' ----------------------------------------------------------------------------

' Télécharge l'URL en GET et renvoie le contenu décodé en UTF-8.
Private Function DownloadText(ByVal url As String) As String
    Dim http As Object, stm As Object
    Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "GET", url, False
    http.send

    If http.Status <> HTTP_OK Then
        Err.Raise vbObjectError + 1, "DownloadText", "Réponse HTTP " & http.Status & " (" & http.statusText & ")"
    End If

    ' ResponseText ne gère pas l'UTF-8 correctement : on décode les octets bruts
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1                       ' adTypeBinary
    stm.Open
    stm.Write http.responseBody
    stm.Position = 0
    stm.Type = 2                       ' adTypeText
    stm.charset = "utf-8"
    DownloadText = stm.ReadText
    stm.Close

    ' Retire un éventuel BOM résiduel
    If Left$(DownloadText, 1) = ChrW(65279) Then DownloadText = Mid$(DownloadText, 2)
End Function

' Déduit le séparateur (; ou ,) de la ligne d'en-tête.
Public Function DetectDelimiter(ByVal text As String) As String
    Dim firstLine As String, p As Long
    p = InStr(text, vbLf)
    If p = 0 Then firstLine = text Else firstLine = Left$(text, p - 1)
    If UBound(Split(firstLine, ";")) > UBound(Split(firstLine, ",")) Then
        DetectDelimiter = ";"
    Else
        DetectDelimiter = ","
    End If
End Function

' Parseur CSV minimal (RFC 4180) : gère les guillemets, les séparateurs
' et les sauts de ligne à l'intérieur des champs. Renvoie une collection
' d'enregistrements, chacun étant une collection de chaînes.
Public Function ParseCsv(ByVal text As String, ByVal delim As String) As Collection
    Dim records As New Collection
    Dim current As New Collection
    Dim field As String, ch As String
    Dim inQuotes As Boolean
    Dim i As Long

    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        If inQuotes Then
            If ch = """" Then
                If Mid$(text, i + 1, 1) = """" Then   ' guillemet échappé ""
                    field = field & """"
                    i = i + 1
                Else
                    inQuotes = False
                End If
            Else
                field = field & ch
            End If
        Else
            Select Case ch
                Case """"
                    inQuotes = True
                Case delim
                    current.Add field
                    field = vbNullString
                Case vbCr
                    ' ignoré : la fin de ligne est détectée sur vbLf
                Case vbLf
                    current.Add field
                    field = vbNullString
                    If current.Count > 1 Or Len(current(1)) > 0 Then records.Add current
                    Set current = New Collection
                Case Else
                    field = field & ch
            End Select
        End If
    Next i

    ' Dernière ligne sans saut de ligne final
    If Len(field) > 0 Or current.Count > 0 Then
        current.Add field
        records.Add current
    End If
    Set ParseCsv = records
End Function

' Convertit un texte en Double sans dépendre des paramètres régionaux.
' Renvoie Empty si la valeur est vide ou invalide.
Public Function ParseNumber(ByVal s As String) As Variant
    s = Trim$(Replace(s, ",", "."))
    If Len(s) = 0 Then Exit Function
    If s Like "*[!0-9.eE+-]*" Then Exit Function
    ParseNumber = Val(s)               ' Val utilise toujours le point décimal
End Function

' Vrai si la valeur est un numéro de trimestre valide (1 à 4).
Public Function IsDataRow(ByVal trimestre As String) As Boolean
    IsDataRow = (Trim$(trimestre) Like "[1-4]")
End Function

' Renvoie l'indice (base 1) de la première colonne dont l'en-tête commence
' par prefix, ou 0 si absente. Le préfixe évite de dépendre des astérisques
' de "Trimestre *" et "Campagne **".
Private Function FindColumn(ByVal header As Collection, ByVal prefix As String) As Long
    Dim j As Long
    For j = 1 To header.Count
        If Left$(Trim$(header(j)), Len(prefix)) = prefix Then
            FindColumn = j
            Exit Function
        End If
    Next j
End Function

Private Function FilterDataRows(ByVal records As Collection, ByVal trimCol As Long) As Collection
    Dim kept As New Collection
    Dim i As Long, rec As Collection
    For i = 2 To records.Count
        Set rec = records(i)
        If rec.Count >= trimCol Then
            If IsDataRow(rec(trimCol)) Then kept.Add rec
        End If
    Next i
    Set FilterDataRows = kept
End Function

' ----------------------------------------------------------------------------
' Écriture des feuilles
' ----------------------------------------------------------------------------

' Onglet "Brut" : en-tête et données en un seul transfert (rapide).
' La colonne Campagne reste en texte pour que "2005/06" ne soit pas converti en date.
Private Sub WriteRawSheet(ByVal ws As Worksheet, ByVal header As Collection, _
                          ByVal rows As Collection, ByVal campCol As Long)
    Dim nCols As Long: nCols = header.Count
    Dim out() As Variant
    Dim i As Long, j As Long, rec As Collection

    ws.Cells.Clear
    ws.Columns(campCol).NumberFormat = "@"

    ReDim out(1 To rows.Count + 1, 1 To nCols)
    For j = 1 To nCols
        out(1, j) = header(j)
    Next j

    For i = 1 To rows.Count
        Set rec = rows(i)
        For j = 1 To nCols
            If j <= rec.Count Then
                If j = campCol Then
                    out(i + 1, j) = Trim$(rec(j))
                Else
                    out(i + 1, j) = ParseNumber(rec(j))
                End If
            End If
        Next j
    Next i

    ws.Range("A1").Resize(rows.Count + 1, nCols).Value = out
    ws.Rows(1).Font.Bold = True
    ws.Columns.AutoFit
End Sub

' Onglet "Moyennes_annuelles" : format long (Produit, Année, Unité, Prix moyen).
Private Sub WriteAnnualSheet(ByVal ws As Worksheet, ByVal data As Variant)
    ws.Cells.Clear

    ws.Range("A1:D1").Value = Array("Produit", "Année", "Unité", "Prix moyen")
    ws.Range("A2").Resize(UBound(data, 1), 4).Value = data

    ws.Rows(1).Font.Bold = True
    ws.Columns(4).Resize(UBound(data, 1) + 1).NumberFormat = "0.00"
    ws.Columns.AutoFit
End Sub


