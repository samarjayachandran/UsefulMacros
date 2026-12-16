Attribute VB_Name = "ImportEurostatPrix"
Option Explicit

' ======================================================================
' Module : ImportEurostatPrix
' But    : Importer dans un NOUVEL onglet "PrixEurostat" du classeur les
'          prix de vente Eurostat, en euro, depuis une année donnée, pour
'          DEUX séries placées côte à côte (jamais mélangées) :
'            - Produits végétaux   : dataset APRI_AP_CRPOUTA (dimension prod_veg)
'            - Produits animaux    : dataset APRI_AP_ANOUTA  (dimension prod_ani)
'
'          Règle de calcul, pour chaque (produit, année) :
'            1) si la France (FR) a une valeur non vide (et différente de 0
'               si ZERO_IS_MISSING = True), on prend la valeur France ;
'            2) sinon on prend la moyenne arithmétique de tous les pays
'               disponibles dans le dataset (dont Royaume-Uni et Kosovo),
'               valeurs vides ignorées (et 0 si ZERO_IS_MISSING = True).
'          La colonne "Source" indique laquelle des deux règles a été appliquée.
'
' Plateforme : Excel pour Windows uniquement.
'
' Prérequis (une seule fois par classeur) :
'   1) Importer JsonConverter.bas (projet open source VBA-JSON)
'   2) VBE > Outils > Références > cocher "Microsoft Scripting Runtime"
'
' Maintenance (si Eurostat change la structure des données) :
'   - Code d'un dataset modifié  -> constantes DS_VEG / DS_ANI
'   - Nom de dimension modifié   -> constantes DIM_PROD_VEG / DIM_PROD_ANI,
'                                   DIM_CURRENCY, DIM_GEO, DIM_TIME
'   - Code pays de référence     -> constante REF_GEO ("FR")
'   - 0 = donnée manquante ?     -> constante ZERO_IS_MISSING (True / False)
' ======================================================================

Private Const API_ROOT As String = _
    "https://ec.europa.eu/eurostat/api/dissemination/statistics/1.0/data/"
Private Const SHEET_NAME As String = "PrixEurostat"
Private Const CURRENCY_CODE As String = "EUR"
Private Const REF_GEO As String = "FR"            ' Pays prioritaire
Private Const NB_COLS As Long = 6                 ' Colonnes par bloc
Private Const GAP_COLS As Long = 1                ' Colonnes vides entre les deux blocs

' --- Traitement des valeurs 0 ---
' True  : une valeur égale à 0 est considérée comme "non trouvée" (ignorée pour
'         la France ET pour le calcul de la moyenne européenne).
' False : une valeur 0 est une vraie valeur (utilisée telle quelle).
Private Const ZERO_IS_MISSING As Boolean = True

' --- Série 1 : produits végétaux ---
Private Const DS_VEG As String = "apri_ap_crpouta"
Private Const DIM_PROD_VEG As String = "prod_veg"
Private Const TITLE_VEG As String = "Prix de vente - produits végétaux (Eurostat APRI_AP_CRPOUTA)"

' --- Série 2 : produits animaux ---
Private Const DS_ANI As String = "apri_ap_anouta"
Private Const DIM_PROD_ANI As String = "prod_ani"
Private Const TITLE_ANI As String = "Prix de vente - produits animaux (Eurostat APRI_AP_ANOUTA)"

' --- Dimensions communes ---
Private Const DIM_CURRENCY As String = "currency"
Private Const DIM_GEO As String = "geo"
Private Const DIM_TIME As String = "time"

' --- Libellés de la colonne "Source" ---
Private Const SRC_REF As String = "France (FR)"
Private Const SRC_AVG As String = "Moyenne européenne"

Public Sub ImportEurostatPrix()
    Dim startYear As String
    Dim dataVeg As Variant, dataAni As Variant
    Dim ws As Worksheet
    Dim previousSheet As Object
    Dim colAni As Long
    Dim nVeg As Long, nAni As Long
    Dim lastRow As Long

    ' 1) Année de début uniquement
    startYear = InputBox("Importer les prix Eurostat depuis quelle année (AAAA) ?", _
                         "Eurostat - année de début", "2015")
    If Len(startYear) = 0 Then Exit Sub
    If Not startYear Like "####" Then
        MsgBox "Année invalide : saisissez 4 chiffres (ex. 2015).", vbExclamation
        Exit Sub
    End If

    ' 2) Garde-fou : ne jamais écraser un onglet existant
    If SheetExists(SHEET_NAME) Then
        MsgBox "L'onglet """ & SHEET_NAME & """ existe déjà. Renommez-le ou supprimez-le " & _
               "manuellement, puis relancez la macro. Aucune donnée n'a été modifiée.", vbExclamation
        Exit Sub
    End If

    On Error GoTo ErrHandler

    ' 3) Un appel API par série, sans filtre "geo" : on récupère tous les pays,
    '    ce qui donne à la fois la valeur France et la moyenne européenne.
    Application.StatusBar = "Eurostat : téléchargement des prix des produits végétaux..."
    dataVeg = FetchSeries(DS_VEG, DIM_PROD_VEG, startYear)
    Application.StatusBar = "Eurostat : téléchargement des prix des produits animaux..."
    dataAni = FetchSeries(DS_ANI, DIM_PROD_ANI, startYear)
    Application.StatusBar = False

    If IsEmpty(dataVeg) And IsEmpty(dataAni) Then
        MsgBox "Aucune donnée retournée pour ces critères.", vbInformation
        Exit Sub
    End If

    ' 4) Écriture dans le nouvel onglet uniquement : un bloc par série, côte à côte
    Set previousSheet = ActiveSheet
    Application.ScreenUpdating = False
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    ws.Name = SHEET_NAME

    colAni = 1 + NB_COLS + GAP_COLS
    nVeg = WriteBlock(ws, 1, TITLE_VEG, dataVeg)
    nAni = WriteBlock(ws, colAni, TITLE_ANI, dataAni)

    ws.Rows(1).Font.Bold = True
    ws.Rows(2).Font.Bold = True
    ' Ajuste la largeur des colonnes sur les en-têtes et données seulement
    ' (le titre de la ligne 1 déborde à droite sans élargir la colonne)
    lastRow = 2 + IIf(nVeg > nAni, nVeg, nAni) + 1
    ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, colAni + NB_COLS - 1)).Columns.AutoFit

    previousSheet.Activate
    Application.ScreenUpdating = True
    MsgBox "Import terminé dans l'onglet """ & SHEET_NAME & """ :" & vbCrLf & _
           "  - produits végétaux : " & nVeg & " lignes" & vbCrLf & _
           "  - produits animaux  : " & nAni & " lignes", vbInformation
    Exit Sub

ErrHandler:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    If Not ws Is Nothing Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
    End If
    MsgBox "Échec de l'import : " & Err.Description, vbCritical
End Sub

' ----------------------------------------------------------------------
' Télécharge un dataset Eurostat (tous pays, une seule monnaie) et
' renvoie le tableau de lignes calculé par BuildRows (Empty si aucune donnée).
' ----------------------------------------------------------------------
Private Function FetchSeries(ByVal datasetCode As String, ByVal dimProduct As String, _
                             ByVal startYear As String) As Variant
    Dim json As String
    Dim root As Object

    json = HttpGet(API_ROOT & datasetCode & "?format=JSON&lang=FR" & _
                   "&currency=" & CURRENCY_CODE & _
                   "&sinceTimePeriod=" & startYear)
    Set root = JsonConverter.ParseJson(json)

    If root.Exists("error") Then Err.Raise vbObjectError + 1, , "Erreur API Eurostat (" & datasetCode & ") : " & JsonConverter.ConvertToJson(root("error"))
    If root.Exists("warning") Then Err.Raise vbObjectError + 2, , "Réponse asynchrone (gros volume) pour " & datasetCode & " : réessayez plus tard. " & JsonConverter.ConvertToJson(root("warning"))

    FetchSeries = BuildRows(root, dimProduct, datasetCode)
End Function

' ----------------------------------------------------------------------
' Écrit un bloc (titre en ligne 1, en-têtes en ligne 2, données dès la
' ligne 3) à partir de la colonne firstCol. Renvoie le nombre de lignes.
' ----------------------------------------------------------------------
Private Function WriteBlock(ByVal ws As Worksheet, ByVal firstCol As Long, _
                            ByVal title As String, ByVal data As Variant) As Long
    ws.Cells(1, firstCol).Value = title
    ws.Cells(2, firstCol).Resize(1, NB_COLS).Value = Array("Produit", "Code produit", "Année", _
                                                           "Prix (EUR)", "Source", "Pays inclus (nb)")
    If IsEmpty(data) Then
        ws.Cells(3, firstCol).Value = "Aucune donnée retournée pour ces critères."
        WriteBlock = 0
    Else
        ws.Cells(3, firstCol).Resize(UBound(data, 1), NB_COLS).Value = data
        WriteBlock = UBound(data, 1)
    End If
End Function

' ----------------------------------------------------------------------
' Agrège les valeurs JSON-stat par (Produit, Année).
' Pour chaque groupe : valeur France si disponible (voir ZERO_IS_MISSING),
' sinon moyenne arithmétique de tous les pays disponibles.
' Colonnes renvoyées : Produit, Code produit, Année, Prix, Source, Pays inclus.
' ----------------------------------------------------------------------
Private Function BuildRows(ByVal root As Object, ByVal dimProduct As String, _
                           ByVal datasetCode As String) As Variant
    Dim ids As Object, sizes As Object, dims As Object
    Dim nDim As Long, d As Long
    Dim dimSize() As Long, stride() As Long
    Dim posCur As Long, posProd As Long, posGeo As Long, posTime As Long
    Dim curCodes() As String, prodCodes() As String, geoCodes() As String, timeCodes() As String
    Dim prodLabels As Object
    Dim hits As Collection
    Dim k As Long, v As Variant, key As Variant, i As Long
    Dim prodCode As String, geoCode As String, timeCode As String
    Dim groups As Object, groupKey As String, stats As Variant
    Dim out() As Variant, r As Long

    Set ids = root("id")
    Set sizes = root("size")
    Set dims = root("dimension")
    nDim = ids.Count

    ReDim dimSize(0 To nDim - 1)
    ReDim stride(0 To nDim - 1)
    posCur = -1: posProd = -1: posGeo = -1: posTime = -1

    For d = 0 To nDim - 1
        dimSize(d) = CLng(sizes(d + 1))
        Select Case LCase$(CStr(ids(d + 1)))
            Case DIM_CURRENCY:      posCur = d
            Case LCase$(dimProduct): posProd = d
            Case DIM_GEO:           posGeo = d
            Case DIM_TIME:          posTime = d
        End Select
    Next d
    If posCur < 0 Or posProd < 0 Or posGeo < 0 Or posTime < 0 Then
        Err.Raise vbObjectError + 3, , "Dimensions attendues introuvables dans la réponse " & _
                  datasetCode & " (attendu : " & DIM_CURRENCY & ", " & dimProduct & ", " & _
                  DIM_GEO & ", " & DIM_TIME & ")."
    End If

    stride(nDim - 1) = 1
    For d = nDim - 2 To 0 Step -1
        stride(d) = stride(d + 1) * dimSize(d + 1)
    Next d

    curCodes = GetCodes(dims(DIM_CURRENCY), dimSize(posCur))
    prodCodes = GetCodes(dims(dimProduct), dimSize(posProd))
    geoCodes = GetCodes(dims(DIM_GEO), dimSize(posGeo))
    timeCodes = GetCodes(dims(DIM_TIME), dimSize(posTime))
    Set prodLabels = dims(dimProduct)("category")("label")

    If dimSize(posCur) <> 1 Or curCodes(0) <> CURRENCY_CODE Then
        Err.Raise vbObjectError + 4, , "La réponse " & datasetCode & " ne contient pas uniquement la monnaie " & CURRENCY_CODE & "."
    End If

    Set hits = New Collection
    If TypeName(root("value")) = "Dictionary" Then
        For Each key In root("value").Keys
            hits.Add Array(CLng(key), root("value")(key))
        Next key
    Else
        For i = 1 To root("value").Count
            v = root("value")(i)
            If Not IsNull(v) And Not IsEmpty(v) Then hits.Add Array(i - 1, v)
        Next i
    End If

    If hits.Count = 0 Then Exit Function

    ' Regroupement par Produit|Année :
    ' stocke Array(prodCode, timeCode, somme, compteur, valeurFrance)
    ' (valeurFrance reste Empty tant qu'aucune valeur France exploitable n'est trouvée)
    Set groups = CreateObject("Scripting.Dictionary")
    For r = 1 To hits.Count
        k = hits(r)(0)
        v = hits(r)(1)
        ' Valeur exploitable : numérique, et différente de 0 si ZERO_IS_MISSING = True
        If Not IsNull(v) And Not IsEmpty(v) Then
            If IsNumeric(v) Then
                If CDbl(v) <> 0 Or Not ZERO_IS_MISSING Then
                    prodCode = prodCodes((k \ stride(posProd)) Mod dimSize(posProd))
                    geoCode = geoCodes((k \ stride(posGeo)) Mod dimSize(posGeo))
                    timeCode = timeCodes((k \ stride(posTime)) Mod dimSize(posTime))

                    ' Exclut d'éventuels agrégats pré-calculés (EU27_2020, EA19, etc.) pour éviter le double comptage
                    If Len(geoCode) = 2 Then
                        groupKey = prodCode & "|" & timeCode
                        If Not groups.Exists(groupKey) Then
                            groups.Add groupKey, Array(prodCode, timeCode, 0#, 0&, Empty)
                        End If
                        stats = groups(groupKey)
                        stats(2) = stats(2) + CDbl(v)
                        stats(3) = stats(3) + 1&
                        If geoCode = REF_GEO Then stats(4) = CDbl(v)
                        groups(groupKey) = stats
                    End If
                End If
            End If
        End If
    Next r

    If groups.Count = 0 Then Exit Function

    ReDim out(1 To groups.Count, 1 To NB_COLS)
    r = 0
    For Each key In groups.Keys
        r = r + 1
        stats = groups(key)
        prodCode = stats(0)
        timeCode = stats(1)
        out(r, 1) = prodLabels(prodCode)
        out(r, 2) = "'" & prodCode        ' Apostrophe : conserve le zéro initial (ex. 01110000)
        out(r, 3) = IIf(IsNumeric(timeCode), CLng(timeCode), timeCode)
        If Not IsEmpty(stats(4)) Then
            out(r, 4) = stats(4)          ' Valeur France
            out(r, 5) = SRC_REF
            out(r, 6) = 1
        Else
            out(r, 4) = stats(2) / stats(3)   ' Moyenne arithmétique des pays disponibles
            out(r, 5) = SRC_AVG
            out(r, 6) = stats(3)              ' Nombre de pays pris en compte
        End If
    Next key

    BuildRows = out
End Function

Private Function GetCodes(ByVal dimObj As Object, ByVal size As Long) As String()
    Dim codes() As String
    Dim idx As Object, key As Variant, i As Long
    ReDim codes(0 To size - 1)
    Set idx = dimObj("category")("index")
    If TypeName(idx) = "Dictionary" Then
        For Each key In idx.Keys
            codes(CLng(idx(key))) = CStr(key)
        Next key
    Else
        For i = 1 To idx.Count
            codes(i - 1) = CStr(idx(i))
        Next i
    End If
    GetCodes = codes
End Function

Private Function CreateHttpObject() As Object
    Dim progIds As Variant, p As Variant
    progIds = Array("MSXML2.XMLHTTP.6.0", "MSXML2.XMLHTTP", _
                    "MSXML2.ServerXMLHTTP.6.0", "WinHttp.WinHttpRequest.5.1")
    On Error Resume Next
    For Each p In progIds
        Err.Clear
        Set CreateHttpObject = CreateObject(CStr(p))
        If Err.Number = 0 Then Exit For
    Next p
    On Error GoTo 0
    If CreateHttpObject Is Nothing Then
        Err.Raise vbObjectError + 6, , "Aucun composant HTTP disponible sur ce poste."
    End If
End Function

' ----------------------------------------------------------------------
' Télécharge une URL et renvoie le texte de la réponse (MSXML / WinHttp).
' ----------------------------------------------------------------------
Private Function HttpGet(ByVal url As String) As String
    HttpGet = HttpGetWindows(url)
End Function

Private Function HttpGetWindows(ByVal url As String) As String
    Dim http As Object
    Set http = CreateHttpObject()
    http.Open "GET", url, False
    http.setRequestHeader "Accept", "application/json"
    http.send
    If http.Status <> 200 Then
        Err.Raise vbObjectError + 5, , "HTTP " & http.Status & " : " & Left$(http.responseText, 300)
    End If
    HttpGetWindows = http.responseText
End Function


Private Function SheetExists(ByVal sheetName As String) As Boolean
    Dim sh As Object
    For Each sh In ThisWorkbook.Sheets
        If StrComp(sh.Name, sheetName, vbTextCompare) = 0 Then SheetExists = True: Exit Function
    Next sh
End Function
