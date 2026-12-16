Attribute VB_Name = "ImportFaostat"

Option Explicit
Option Private Module

' ============================================================
' Module : ImportFaostat
' Import FAOSTAT : domaine PP (Prix à la Production)
' Zones France + territoires français (codes FAO), élément "Prix à la Production (USD/tonne)",
' tous les produits du domaine, depuis l'année choisie (Paramètres), valeur annuelle.
' Résultat : feuille "Prix FAOSTAT" (données) + feuille "FAOSTAT contrôle"
' (couverture : quels produits du domaine n'ont aucune donnée).
' Compte FAOSTAT requis : identifiant dans Paramètres, mot de passe demandé
' à chaque import (jamais enregistré).
' Mise à jour et import complet : même traitement (une seule requête).
' Windows uniquement (WinHttp, EncodeURL).
' ============================================================

Private Const BASE_URL As String = "https://faostatservices.fao.org/api/v1"
Private Const LANGUE As String = "fr"           ' en, fr ou es (selon le YAML)
Private Const DOMAINE As String = "PP"
' Codes FAO des zones, séparés par des virgules (paramètre area de la requête) :
' 68 France, 69 Guyane, 70 Polynésie française, 87 Guadeloupe, 135 Martinique,
' 153 Nouvelle-Calédonie, 182 Réunion (liste issue de la requête Power Query de l'utilisateur).
' La colonne "Code zone" du résultat peut afficher le code M49 (250 = France) : deux systèmes distincts.
Private Const CODE_ZONE As String = "68,69,70,87,135,153,182"
Private Const CODE_ELEMENT As String = "5532"   ' Prix à la Production (USD/tonne)
Private Const CODE_MOIS As String = "7021"      ' Valeur annuelle
Private Const ANNEE_DEBUT As Long = 2010         ' valeur par défaut si Paramètres absent
' En-tête de la colonne des codes produits, qui dépend de la langue :
' "Code Produit" en fr (vu dans la réponse réelle), "Item Code (CPC)" en en (à vérifier).
Private Const COL_CODE_PRODUIT As String = "Code Produit"

Public Function ImporterPrixFaostat(ByVal majSeulement As Boolean) As String
    Dim token As String, produits As String, annees As String, anneeDebut As Long
    Dim url As String, octets() As Byte, cheminCsv As String
    Dim wsDonnees As Worksheet, bilan As String, erreur As String

    On Error GoTo Erreur
    anneeDebut = ParamLong("p_AnneeDebutFAO", ANNEE_DEBUT)

    token = ObtenirJeton()
    If token = "" Then
        ImporterPrixFaostat = "Annulé : identifiant ou mot de passe FAOSTAT non saisi."
        Exit Function
    End If
    produits = ObtenirCodesProduits(token)
    annees = ListeAnnees(anneeDebut, Year(Date))

    url = BASE_URL & "/" & LANGUE & "/data/" & DOMAINE & _
          "?area=" & CODE_ZONE & _
          "&element=" & CODE_ELEMENT & _
          "&item=" & produits & _
          "&year=" & annees & _
          "&month=" & CODE_MOIS & _
          "&output_type=csv"

    Application.StatusBar = "FAOSTAT : téléchargement des prix..."
    octets = EnvoyerRequete("GET", url, token).responseBody

    ' Écriture des octets bruts (UTF-8) dans un fichier temporaire
    cheminCsv = Environ$("TEMP") & "\faostat_pp.csv"
    EcrireOctets cheminCsv, octets

    Set wsDonnees = ImporterCsv(cheminCsv)
    bilan = VerifierCouverture(produits, wsDonnees, anneeDebut)

    ImporterPrixFaostat = (wsDonnees.UsedRange.Rows.Count - 1) & " lignes depuis " & anneeDebut & _
                          " (USD/tonne). " & bilan

fin:
    ' Nettoyage exécuté aussi en cas d'erreur
    On Error Resume Next
    If cheminCsv <> "" Then
        If Dir(cheminCsv) <> "" Then Kill cheminCsv
    End If
    On Error GoTo 0
    If erreur <> "" Then Err.Raise vbObjectError + 50, "FAOSTAT", erreur
    Exit Function

Erreur:
    erreur = Err.Description
    Resume fin
End Function

' ---------- Authentification ----------

' Identifiant : Paramètres, sinon variable d'environnement, sinon saisie.
' Mot de passe : variable d'environnement, sinon saisie (jamais enregistré).
' Renvoie "" si l'utilisateur annule.
Private Function ObtenirJeton() As String
    Dim user As String, pwd As String, corps As String, json As String

    user = CStr(Param("p_FaoUtilisateur", Environ$("FAOSTAT_USER")))
    pwd = Environ$("FAOSTAT_PASSWORD")
    If user = "" Then user = InputBox("Identifiant (e-mail) de votre compte FAOSTAT :", "FAOSTAT")
    If user = "" Then Exit Function
    If pwd = "" Then pwd = InputBox("Mot de passe FAOSTAT pour " & user & vbLf & _
                                    "(affiché en clair, non enregistré) :", "FAOSTAT")
    If pwd = "" Then Exit Function

    corps = "username=" & Application.WorksheetFunction.EncodeURL(user) & _
            "&password=" & Application.WorksheetFunction.EncodeURL(pwd)

    json = EnvoyerRequete("POST", BASE_URL & "/auth/login", "", corps).responseText
    ObtenirJeton = PremiereCorrespondance(json, """AccessToken""\s*:\s*""([^""]+)""")
    If ObtenirJeton = "" Then Err.Raise vbObjectError + 2, , "Jeton introuvable dans la réponse."
End Function

' ---------- Codes produits ----------

' Hypothèse : /{lang}/codes/items/PP/ renvoie du JSON avec des entrées "code":"...".
' show_lists=false exclut les codes de type liste (ex. "2051>").
' Retourne tous les codes du domaine, séparés par des virgules.
Private Function ObtenirCodesProduits(ByVal token As String) As String
    Dim json As String, re As Object, m As Object, resultat As String

    json = EnvoyerRequete("GET", BASE_URL & "/" & LANGUE & "/codes/items/" & DOMAINE & _
                          "/?show_lists=false", token).responseText

    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = """code""\s*:\s*""([^""]+)"""

    For Each m In re.Execute(json)
        resultat = resultat & IIf(resultat = "", "", ",") & m.SubMatches(0)
    Next m
    If resultat = "" Then Err.Raise vbObjectError + 3, , "Aucun code produit trouvé."
    ObtenirCodesProduits = resultat
End Function

' ---------- Contrôle de couverture ----------

' Compare les codes produits du domaine à ceux présents dans les données importées.
' Écrit le détail dans l'onglet de contrôle et retourne un résumé.
Private Function VerifierCouverture(ByVal produits As String, ByVal wsDonnees As Worksheet, _
                                    ByVal anneeDebut As Long) As String
    Dim colCpc As Long, derniere As Long, i As Long
    Dim presents As Object, wsCtrl As Worksheet
    Dim codes() As String, c As Variant, nbTotal As Long, nbManquants As Long, ligne As Long

    ' Colonne des codes produits : repérée par son en-tête
    For i = 1 To wsDonnees.UsedRange.Columns.Count
        If InStr(1, CStr(wsDonnees.Cells(1, i).Value), COL_CODE_PRODUIT, vbTextCompare) > 0 Then colCpc = i: Exit For
    Next i
    If colCpc = 0 Then Err.Raise vbObjectError + 5, , "Colonne '" & COL_CODE_PRODUIT & "' introuvable dans la feuille " & F_FAO & "."

    ' Codes distincts présents dans les données (colonne importée en texte)
    Set presents = CreateObject("Scripting.Dictionary")
    derniere = wsDonnees.Cells(wsDonnees.Rows.Count, colCpc).End(xlUp).Row
    For i = 2 To derniere
        presents(Trim$(CStr(wsDonnees.Cells(i, colCpc).Value))) = True
    Next i

    ' Rapport dans une feuille dédiée
    Set wsCtrl = FeuilleCible(F_FAO_CTRL, True)
    wsCtrl.Columns(1).NumberFormat = "@"           ' conserve les zéros initiaux
    ligne = 6
    codes = Split(produits, ",")
    For Each c In codes
        nbTotal = nbTotal + 1
        If Not presents.Exists(Trim$(CStr(c))) Then
            nbManquants = nbManquants + 1
            wsCtrl.Cells(ligne, 1).Value = Trim$(CStr(c))
            ligne = ligne + 1
        End If
    Next c

    wsCtrl.Range("A1").Value = "Produits du domaine " & DOMAINE & " : " & nbTotal
    wsCtrl.Range("A2").Value = "Produits avec au moins une donnée : " & (nbTotal - nbManquants)
    wsCtrl.Range("A3").Value = "Produits sans aucune donnée : " & nbManquants
    wsCtrl.Range("A5").Value = "Code produit sans donnée dans aucune des zones (" & CODE_ZONE & "), depuis " & anneeDebut
    wsCtrl.Range("A5").Font.Bold = True
    wsCtrl.Columns(1).AutoFit

    VerifierCouverture = "Couverture : " & (nbTotal - nbManquants) & " produits sur " & nbTotal & _
                         " (détail : feuille " & F_FAO_CTRL & ")."
End Function

' ---------- Utilitaires HTTP ----------

Private Function EnvoyerRequete(ByVal methode As String, ByVal url As String, _
                                ByVal token As String, Optional ByVal corps As String = "") As Object
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 10000, 10000, 30000, 120000
    http.Open methode, url, False
    If token <> "" Then http.setRequestHeader "Authorization", "Bearer " & token
    If methode = "POST" Then http.setRequestHeader "Content-Type", "application/x-www-form-urlencoded"
    http.send corps

    Select Case http.Status
        Case 200
            Set EnvoyerRequete = http
        Case 400: Err.Raise vbObjectError + 10, , "Requête invalide (400) : vérifiez les paramètres."
        Case 401, 403: Err.Raise vbObjectError + 11, , "Accès refusé (" & http.Status & ") : identifiants ou jeton invalides."
        Case 429: Err.Raise vbObjectError + 12, , "Trop de requêtes (429) : réessayez plus tard."
        Case Else: Err.Raise vbObjectError + 13, , "Erreur HTTP " & http.Status & " " & http.statusText
    End Select
End Function

Private Function PremiereCorrespondance(ByVal texte As String, ByVal motif As String) As String
    Dim re As Object, m As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = motif
    Set m = re.Execute(texte)
    If m.Count > 0 Then PremiereCorrespondance = m(0).SubMatches(0)
End Function

' ---------- Fichier et feuilles ----------

Private Sub EcrireOctets(ByVal chemin As String, ByRef octets() As Byte)
    Dim f As Integer
    f = FreeFile
    Open chemin For Binary Access Write As #f
    Put #f, , octets
    Close #f
End Sub

' Importe le CSV (UTF-8) dans l'onglet de données et retourne cet onglet.
Private Function ImporterCsv(ByVal chemin As String) As Worksheet
    Dim ws As Worksheet, qt As QueryTable
    Dim colCpc As Long, types() As Variant, i As Long

    ' La colonne des codes produits est forcée en texte (zéros initiaux, ex. 0111)
    colCpc = IndexColonne(chemin, COL_CODE_PRODUIT)
    ReDim types(0 To colCpc - 1)
    For i = 0 To colCpc - 2
        types(i) = xlGeneralFormat
    Next i
    types(colCpc - 1) = xlTextFormat

    Set ws = FeuilleCible(F_FAO, True)

    Set qt = ws.QueryTables.Add(Connection:="TEXT;" & chemin, destination:=ws.Range("A1"))
    With qt
        .TextFilePlatform = 65001                 ' UTF-8
        .TextFileParseType = xlDelimited
        .TextFileCommaDelimiter = True
        .TextFileTextQualifier = xlTextQualifierDoubleQuote
        .TextFileDecimalSeparator = "."           ' hypothèse : l'API écrit les décimaux avec un point
        .TextFileThousandsSeparator = ","
        .TextFileColumnDataTypes = types
        .AdjustColumnWidth = True
        .Refresh BackgroundQuery:=False
        .Delete                                   ' garde les données, supprime le lien au fichier
    End With
    Set ImporterCsv = ws
End Function

' Position (base 1) de la première colonne de l'en-tête contenant le motif.
Private Function IndexColonne(ByVal chemin As String, ByVal motif As String) As Long
    Dim f As Integer, ligne As String, champs() As String, i As Long

    f = FreeFile
    Open chemin For Input As #f
    Line Input #f, ligne
    Close #f

    champs = Split(ligne, ",")
    For i = LBound(champs) To UBound(champs)
        If InStr(1, champs(i), motif, vbTextCompare) > 0 Then
            IndexColonne = i + 1
            Exit Function
        End If
    Next i
    Err.Raise vbObjectError + 6, , "Colonne '" & motif & "' introuvable dans l'en-tête : " & Left$(ligne, 200)
End Function

Private Function ListeAnnees(ByVal debut As Long, ByVal fin As Long) As String
    Dim a As Long
    For a = debut To fin
        ListeAnnees = ListeAnnees & IIf(a = debut, "", ",") & a
    Next a
End Function


