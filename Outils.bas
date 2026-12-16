Attribute VB_Name = "Outils"
Option Explicit
Option Private Module

' ======================================================================
' Module : Outils
' Fonctions communes à tous les modules d'import :
'   - accès aux feuilles (création si absente)
'   - lecture des paramètres (cellules nommées de la feuille Paramètres)
'   - fusion "mise à jour" : garde les anciennes années, remplace les récentes
' Excel pour Windows uniquement.
' ======================================================================

' Noms des feuilles du classeur (un seul endroit à modifier)
Public Const F_ACCUEIL As String = "Accueil"
Public Const F_PARAMETRES As String = "Paramètres"
Public Const F_CORRESP As String = "Correspondances"
Public Const F_MANUELS As String = "Prix manuels"
Public Const F_CONSOLIDES As String = "Prix consolidés"
Public Const F_PRODUITS_SOURCES As String = "Produits par source"
Public Const F_PRODUCTION As String = "Production"
Public Const F_EMPREINTE As String = "Empreinte carbone"
Public Const F_RNM As String = "Prix RNM"
Public Const F_RNM_BILAN As String = "Prix RNM - bilan"
Public Const F_RNM_PRODUITS As String = "Produits RNM"
Public Const F_FAM As String = "Prix FranceAgriMer"
Public Const F_FAM_BRUT As String = "FranceAgriMer brut"
Public Const F_FAO As String = "Prix FAOSTAT"
Public Const F_FAO_CTRL As String = "FAOSTAT contrôle"
Public Const F_EUROSTAT As String = "Prix Eurostat"

' Feuille du classeur portant ce nom (casse ignorée), ou Nothing
Public Function TrouverFeuille(ByVal nom As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.Name, nom, vbTextCompare) = 0 Then
            Set TrouverFeuille = ws
            Exit Function
        End If
    Next ws
End Function

' Feuille portant ce nom, créée en dernière position si absente.
' vider = True : contenu et formats effacés.
Public Function FeuilleCible(ByVal nom As String, Optional ByVal vider As Boolean = False) As Worksheet
    Dim ws As Worksheet, actif As Object

    Set ws = TrouverFeuille(nom)
    If ws Is Nothing Then
        Set actif = ActiveSheet
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = nom
        If Not actif Is Nothing Then actif.Activate   ' Add active la nouvelle feuille
    ElseIf vider Then
        ws.Cells.Clear
    End If
    Set FeuilleCible = ws
End Function

' Valeur d'un paramètre (cellule nommée), ou defaut si le nom n'existe pas
' ou si la cellule est vide.
Public Function Param(ByVal nom As String, Optional ByVal defaut As Variant) As Variant
    Dim v As Variant
    On Error Resume Next
    v = ThisWorkbook.Names(nom).RefersToRange.Cells(1, 1).Value
    If Err.Number <> 0 Then v = Empty
    On Error GoTo 0
    If IsEmpty(v) Or IsError(v) Then
        Param = defaut
    ElseIf Len(Trim$(CStr(v))) = 0 Then
        Param = defaut
    Else
        Param = v
    End If
End Function

' Paramètre numérique entier (defaut si absent ou non numérique)
Public Function ParamLong(ByVal nom As String, ByVal defaut As Long) As Long
    Dim v As Variant
    v = Param(nom, defaut)
    If IsNumeric(v) Then ParamLong = CLng(v) Else ParamLong = defaut
End Function

' Plage nommée (Nothing si absente)
Public Function PlageNommee(ByVal nom As String) As Range
    On Error Resume Next
    Set PlageNommee = ThisWorkbook.Names(nom).RefersToRange
    On Error GoTo 0
End Function

' Texte nettoyé : "" si vide ou erreur, espaces insécables remplacés, bords nettoyés
Public Function TexteNet(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    TexteNet = Trim$(Replace(Replace(Replace(CStr(v), ChrW(160), " "), vbCr, " "), vbLf, " "))
End Function

' Données d'une feuille sous l'en-tête (ligne ligneEntete), sur nbCols colonnes.
' Renvoie Empty s'il n'y a aucune ligne. Toujours un tableau 2D (1..n, 1..nbCols).
Public Function LireLignes(ByVal ws As Worksheet, ByVal ligneEntete As Long, _
                           ByVal nbCols As Long) As Variant
    Dim derniere As Long, v As Variant, out() As Variant

    derniere = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If derniere <= ligneEntete Then Exit Function

    v = ws.Range(ws.Cells(ligneEntete + 1, 1), ws.Cells(derniere, nbCols)).Value
    If Not IsArray(v) Then                       ' une seule cellule
        ReDim out(1 To 1, 1 To 1)
        out(1, 1) = v
        v = out
    End If
    LireLignes = v
End Function

' Mise à jour : lignes de "ancien" dont l'année (colonne colAnnee) est < anneeMin.
' Renvoie un tableau 2D de même largeur, ou Empty si rien à garder.
Public Function LignesAnciennes(ByVal ancien As Variant, ByVal colAnnee As Long, _
                                ByVal anneeMin As Long) As Variant
    Dim i As Long, j As Long, n As Long, out() As Variant
    Dim garder() As Boolean

    If IsEmpty(ancien) Then Exit Function
    ReDim garder(1 To UBound(ancien, 1))
    For i = 1 To UBound(ancien, 1)
        If IsNumeric(ancien(i, colAnnee)) And Not IsEmpty(ancien(i, colAnnee)) Then
            If CLng(ancien(i, colAnnee)) < anneeMin Then garder(i) = True: n = n + 1
        End If
    Next i
    If n = 0 Then Exit Function

    ReDim out(1 To n, 1 To UBound(ancien, 2))
    n = 0
    For i = 1 To UBound(ancien, 1)
        If garder(i) Then
            n = n + 1
            For j = 1 To UBound(ancien, 2)
                out(n, j) = ancien(i, j)
            Next j
        End If
    Next i
    LignesAnciennes = out
End Function

' Clé de recherche normalisée (minuscules, espaces nettoyés)
Public Function CleRecherche(ParamArray parties() As Variant) As String
    Dim i As Long
    For i = LBound(parties) To UBound(parties)
        CleRecherche = CleRecherche & IIf(i > LBound(parties), "|", "") & LCase$(TexteNet(parties(i)))
    Next i
End Function
