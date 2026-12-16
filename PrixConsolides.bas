Attribute VB_Name = "PrixConsolides"
Option Explicit
Option Private Module

' ======================================================================
' Module : PrixConsolides
' Construit la feuille "Prix consolidés" : un prix par produit et par année,
' en euros par tonne, pris dans la première source disponible selon la
' hiérarchie de sa famille (feuille Paramètres, tableau t_Hierarchie).
'
' Entrées :
'   - Correspondances : nom / code du produit dans chaque source + facteurs
'   - Feuilles des sources : Prix RNM, Prix FranceAgriMer, Prix FAOSTAT,
'     Prix Eurostat, Prix manuels
'   - Paramètres : seuils RNM, zone FAOSTAT, facteurs par défaut, taux USD (INSEE)
' Règles :
'   - RNM : stade Production sinon Marché de producteurs (choisi à l'import) ;
'     écarté si moins de p_RnmMinSeries séries ou p_RnmMinMois mois.
'   - FAOSTAT : seule la zone p_FaoZone ; USD convertis avec t_TauxUSD.
'   - Prix (€/t) = valeur d'origine x facteur (x taux pour l'USD).
' ======================================================================

' Colonnes de la feuille Correspondances (données à partir de la ligne 5)
Private Const LIGNE_ENTETE_CORRESP As Long = 4
Private Const C_PRODUIT As Long = 1
Private Const C_FAMILLE As Long = 2
Private Const C_RNM As Long = 3
Private Const C_RNM_UNITE As Long = 4
Private Const C_RNM_FACT As Long = 5
Private Const C_FAM As Long = 6
Private Const C_FAM_FACT As Long = 7
Private Const C_FAO As Long = 8
Private Const C_FAO_FACT As Long = 9
Private Const C_EUS As Long = 10
Private Const C_EUS_FACT As Long = 11
Private Const NB_COL_CORRESP As Long = 12

' En-têtes du CSV FAOSTAT (langue fr, vérifiés sur un export réel) : à adapter si FAOSTAT les renomme
Private Const FAO_ZONE As String = "Zone"
Private Const FAO_CODE As String = "Code Produit"     ' début de l'en-tête
Private Const FAO_PRODUIT As String = "Produit"
Private Const FAO_ANNEE As String = "Année"
Private Const FAO_UNITE As String = "Unité"
Private Const FAO_VALEUR As String = "Valeur"

' Feuille Prix Eurostat : deux blocs de 6 colonnes (végétaux en A, animaux en H)
Private Const EUS_COL_BLOC2 As Long = 8
Private Const EUS_NB_COLS As Long = 6
Private Const EUS_LIGNE_ENTETE As Long = 2

Private Const NB_COL_SORTIE As Long = 10

' Taux de change INSEE : cours mensuel du dollar en euros (fixing Paris),
' API SDMX publique de la BDM, sans compte. Moyenne annuelle = moyenne des mois.
Private Const URL_INSEE As String = "https://api.insee.fr/series/BDM/data/SERIES_BDM/"
Private Const IDBANK_USD As String = "010002053"

' Données chargées (clé normalisée -> tableau de valeurs)
Private dRnm As Object, dFam As Object, dFao As Object, dEus As Object, dMan As Object
Private dTaux As Object, dAnnees As Object

' ======================================================================
' CONSTRUCTION
' ======================================================================

' Renvoie un bilan court ; lève une erreur si Correspondances est vide.
Public Function ConstruirePrixConsolides() As String
    Dim corresp As Variant, hierarchie As Object, annees() As Long
    Dim sortie() As Variant, n As Long, i As Long, k As Long, a As Long
    Dim sources As Variant, s As Variant, trouve As Boolean
    Dim prix As Double, detail As String, valOrig As Variant, unite As String, facteur As Double
    Dim ecarts As String, notes As String, sansPrix As Long, aUnPrix As Boolean
    Dim famInconnues As Long, ws As Worksheet

    Set ws = TrouverFeuille(F_CORRESP)
    If ws Is Nothing Then Err.Raise vbObjectError + 70, , "Feuille " & F_CORRESP & " absente : lancez InstallerClasseur."
    corresp = LireLignes(ws, LIGNE_ENTETE_CORRESP, NB_COL_CORRESP)
    If IsEmpty(corresp) Then Err.Raise vbObjectError + 71, , "La feuille " & F_CORRESP & " est vide : ajoutez au moins un produit."

    Set hierarchie = LireHierarchie()
    ChargerDonnees notes
    annees = AnneesTriees()

    ReDim sortie(1 To UBound(corresp, 1) * (UBound(annees) + 1) + 1, 1 To NB_COL_SORTIE)

    For i = 1 To UBound(corresp, 1)
        If Len(TexteNet(corresp(i, C_PRODUIT))) > 0 Then
            If Not hierarchie.Exists(LCase$(TexteNet(corresp(i, C_FAMILLE)))) Then
                famInconnues = famInconnues + 1
            Else
                sources = hierarchie(LCase$(TexteNet(corresp(i, C_FAMILLE))))
                aUnPrix = False
                For k = 0 To UBound(annees)
                    a = annees(k)
                    ecarts = ""
                    trouve = False
                    For Each s In sources
                        trouve = Chercher(CStr(s), corresp, i, a, prix, detail, valOrig, unite, facteur, ecarts)
                        If trouve Then Exit For
                    Next s
                    If trouve Then
                        n = n + 1
                        aUnPrix = True
                        sortie(n, 1) = TexteNet(corresp(i, C_PRODUIT))
                        sortie(n, 2) = TexteNet(corresp(i, C_FAMILLE))
                        sortie(n, 3) = a
                        sortie(n, 4) = prix
                        sortie(n, 5) = s
                        sortie(n, 6) = detail
                        sortie(n, 7) = valOrig
                        sortie(n, 8) = unite
                        sortie(n, 9) = facteur
                        sortie(n, 10) = ecarts
                    End If
                Next k
                If Not aUnPrix Then sansPrix = sansPrix + 1
            End If
        End If
    Next i

    EcrireSortie sortie, n

    ConstruirePrixConsolides = n & " prix (produit x année)."
    If sansPrix > 0 Then ConstruirePrixConsolides = ConstruirePrixConsolides & " " & sansPrix & " produit(s) sans aucun prix."
    If famInconnues > 0 Then ConstruirePrixConsolides = ConstruirePrixConsolides & " " & famInconnues & _
        " produit(s) ignoré(s) : famille absente du tableau de hiérarchie."
    If Len(notes) > 0 Then ConstruirePrixConsolides = ConstruirePrixConsolides & " " & notes
End Function

' Cherche le prix d'un produit (ligne i de Correspondances) pour une année dans
' une source. Renvoie True et remplit les sorties si un prix est retenu ;
' sinon ajoute éventuellement la raison du rejet à ecarts.
Private Function Chercher(ByVal source As String, ByRef corresp As Variant, ByVal i As Long, _
                          ByVal annee As Long, ByRef prix As Double, ByRef detail As String, _
                          ByRef valOrig As Variant, ByRef unite As String, ByRef facteur As Double, _
                          ByRef ecarts As String) As Boolean
    Dim id As String, k As String, v As Variant, taux As Double

    Select Case LCase$(source)
        Case "rnm"
            id = TexteNet(corresp(i, C_RNM))
            If id = "" Then Exit Function
            If TexteNet(corresp(i, C_RNM_UNITE)) = "" Then
                k = CleRecherche(id, "*", annee)            ' unité non précisée : la 1re trouvée
            Else
                k = CleRecherche(id, corresp(i, C_RNM_UNITE), annee)
            End If
            If Not dRnm.Exists(k) Then Exit Function
            v = dRnm(k)                                      ' moyenne, stade, nb mois, nb séries, unité
            If Val(CStr(v(3))) < ParamLong("p_RnmMinSeries", 2) Or Val(CStr(v(2))) < ParamLong("p_RnmMinMois", 1) Then
                ecarts = ecarts & "RNM écarté (" & Val(CStr(v(3))) & " série(s), " & Val(CStr(v(2))) & " mois). "
                Exit Function
            End If
            facteur = FacteurConversion(corresp(i, C_RNM_FACT), "p_FacteurRNM", 1000)
            valOrig = v(0): unite = v(4)
            detail = "RNM, stade " & v(1) & ", " & v(3) & " série(s), " & v(2) & " mois"

        Case "franceagrimer"
            id = TexteNet(corresp(i, C_FAM))
            If id = "" Then Exit Function
            k = CleRecherche(id, annee)
            If Not dFam.Exists(k) Then Exit Function
            v = dFam(k)                                      ' prix, unité
            facteur = FacteurConversion(corresp(i, C_FAM_FACT), "p_FacteurFAM", 1)
            valOrig = v(0): unite = v(1)
            detail = "FranceAgriMer, moyenne de 4 trimestres"

        Case "faostat"
            id = TexteNet(corresp(i, C_FAO))
            If id = "" Then Exit Function
            k = CleRecherche(id, annee)
            If Not dFao.Exists(k) Then Exit Function
            v = dFao(k)                                      ' valeur, unité
            facteur = FacteurConversion(corresp(i, C_FAO_FACT), "p_FacteurFAO", 1)
            valOrig = v(0): unite = v(1)
            detail = "FAOSTAT, " & CStr(Param("p_FaoZone", "France"))
            If InStr(1, unite, "USD", vbTextCompare) > 0 Then
                If Not dTaux.Exists(annee) Then
                    ecarts = ecarts & "FAOSTAT écarté (taux USD " & annee & " absent). "
                    Exit Function
                End If
                taux = dTaux(annee)
                facteur = facteur * taux
                detail = detail & ", 1 USD = " & taux & " " & ChrW(8364)
            End If

        Case "eurostat"
            id = TexteNet(corresp(i, C_EUS))
            If id = "" Then Exit Function
            k = CleRecherche(id, annee)
            If Not dEus.Exists(k) Then Exit Function
            v = dEus(k)                                      ' prix, source, nb pays
            facteur = FacteurConversion(corresp(i, C_EUS_FACT), "p_FacteurEurostat", 10)
            valOrig = v(0): unite = "EUR"
            detail = "Eurostat, " & v(1)
            If Val(CStr(v(2))) > 1 Then detail = detail & " (" & v(2) & " pays)"

        Case "manuel"
            k = CleRecherche(corresp(i, C_PRODUIT), annee)
            If Not dMan.Exists(k) Then Exit Function
            v = dMan(k)                                      ' prix, unité, facteur, source
            valOrig = v(0): unite = v(1): facteur = v(2)
            detail = "Saisie manuelle : " & v(3)

        Case Else
            Exit Function
    End Select

    If Not IsNumeric(valOrig) Or IsEmpty(valOrig) Then Exit Function
    prix = CDbl(valOrig) * facteur
    Chercher = True
End Function

' Facteur de la feuille Correspondances, sinon celui de Paramètres
Private Function FacteurConversion(ByVal saisi As Variant, ByVal nomParam As String, ByVal defaut As Double) As Double
    If IsNumeric(saisi) And Not IsEmpty(saisi) And TexteNet(saisi) <> "" Then
        FacteurConversion = CDbl(saisi)
    Else
        FacteurConversion = CDbl(Param(nomParam, defaut))
    End If
End Function

Private Sub EcrireSortie(ByRef sortie() As Variant, ByVal n As Long)
    Dim ws As Worksheet
    Set ws = FeuilleCible(F_CONSOLIDES, True)
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range("A1").Resize(1, NB_COL_SORTIE).Value = Array("Produit", "Famille", "Année", "Prix (" & CStr(Param("p_UniteCible", ChrW(8364) & "/t")) & ")", _
        "Source retenue", "Détail", "Valeur d'origine", "Unité d'origine", "Facteur", "Sources écartées")
    ws.Range("A1").Resize(1, NB_COL_SORTIE).Font.Bold = True
    If n > 0 Then
        ws.Range("A2").Resize(n, NB_COL_SORTIE).Value = sortie
        ws.Range("D2").Resize(n, 1).NumberFormat = "#,##0.00"
        ws.Range("A1").Resize(n + 1, NB_COL_SORTIE).AutoFilter
    End If
    ws.Columns("A:J").AutoFit
End Sub

' ======================================================================
' CHARGEMENT DES SOURCES
' ======================================================================

Private Sub ChargerDonnees(ByRef notes As String)
    Set dRnm = NouveauDico(): Set dFam = NouveauDico(): Set dFao = NouveauDico()
    Set dEus = NouveauDico(): Set dMan = NouveauDico()
    Set dTaux = CreateObject("Scripting.Dictionary")
    Set dAnnees = CreateObject("Scripting.Dictionary")

    ChargerRnm notes
    ChargerFam notes
    ChargerFao notes
    ChargerEus notes
    ChargerManuels
    ChargerTaux
End Sub

' Prix RNM : Produit, Année, Stade, Unité, 12 mois, Moyenne, Nb mois, Nb séries
Private Sub ChargerRnm(ByRef notes As String)
    Dim ws As Worksheet, d As Variant, i As Long, v As Variant
    Set ws = TrouverFeuille(F_RNM)
    If ws Is Nothing Then notes = notes & "RNM non importé. ": Exit Sub
    d = LireLignes(ws, 1, 19)
    If IsEmpty(d) Then Exit Sub
    For i = 1 To UBound(d, 1)
        If IsNumeric(d(i, 2)) And IsNumeric(d(i, 17)) And Not IsEmpty(d(i, 17)) Then
            v = Array(d(i, 17), d(i, 3), d(i, 18), d(i, 19), d(i, 4))
            Ajouter dRnm, CleRecherche(d(i, 1), d(i, 4), d(i, 2)), v, d(i, 2)
            Ajouter dRnm, CleRecherche(d(i, 1), "*", d(i, 2)), v, d(i, 2)
        End If
    Next i
End Sub

' Prix FranceAgriMer : Produit, Année, Unité, Prix moyen
Private Sub ChargerFam(ByRef notes As String)
    Dim ws As Worksheet, d As Variant, i As Long
    Set ws = TrouverFeuille(F_FAM)
    If ws Is Nothing Then notes = notes & "FranceAgriMer non importé. ": Exit Sub
    d = LireLignes(ws, 1, 4)
    If IsEmpty(d) Then Exit Sub
    For i = 1 To UBound(d, 1)
        If IsNumeric(d(i, 2)) And IsNumeric(d(i, 4)) And Not IsEmpty(d(i, 4)) Then
            Ajouter dFam, CleRecherche(d(i, 1), d(i, 2)), Array(d(i, 4), d(i, 3)), d(i, 2)
        End If
    Next i
End Sub

' Prix FAOSTAT : colonnes repérées par leur en-tête ; seule la zone p_FaoZone
Private Sub ChargerFao(ByRef notes As String)
    Dim ws As Worksheet, d As Variant, i As Long, nbCols As Long
    Dim cZone As Long, cCode As Long, cAnnee As Long, cUnite As Long, cValeur As Long
    Dim zone As String

    Set ws = TrouverFeuille(F_FAO)
    If ws Is Nothing Then notes = notes & "FAOSTAT non importé. ": Exit Sub
    nbCols = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    cZone = ColonneEntete(ws, nbCols, FAO_ZONE, True)
    cCode = ColonneEntete(ws, nbCols, FAO_CODE, False)
    cAnnee = ColonneEntete(ws, nbCols, FAO_ANNEE, True)
    cUnite = ColonneEntete(ws, nbCols, FAO_UNITE, True)
    cValeur = ColonneEntete(ws, nbCols, FAO_VALEUR, True)
    If cZone * cCode * cAnnee * cUnite * cValeur = 0 Then
        notes = notes & "FAOSTAT ignoré : en-têtes attendus introuvables (" & FAO_ZONE & ", " & FAO_CODE & ", " & _
                FAO_ANNEE & ", " & FAO_UNITE & ", " & FAO_VALEUR & "). "
        Exit Sub
    End If

    zone = CStr(Param("p_FaoZone", "France"))
    d = LireLignes(ws, 1, nbCols)
    If IsEmpty(d) Then Exit Sub
    For i = 1 To UBound(d, 1)
        If StrComp(TexteNet(d(i, cZone)), zone, vbTextCompare) = 0 And IsNumeric(d(i, cAnnee)) _
           And IsNumeric(d(i, cValeur)) And Not IsEmpty(d(i, cValeur)) Then
            Ajouter dFao, CleRecherche(d(i, cCode), d(i, cAnnee)), Array(d(i, cValeur), TexteNet(d(i, cUnite))), d(i, cAnnee)
        End If
    Next i
End Sub

' Prix Eurostat : deux blocs (Produit, Code produit, Année, Prix, Source, Pays inclus)
Private Sub ChargerEus(ByRef notes As String)
    Dim ws As Worksheet, bloc As Variant, col As Long, d As Variant, i As Long, derniere As Long

    Set ws = TrouverFeuille(F_EUROSTAT)
    If ws Is Nothing Then notes = notes & "Eurostat non importé. ": Exit Sub
    For Each bloc In Array(1, EUS_COL_BLOC2)
        col = CLng(bloc)
        derniere = ws.Cells(ws.Rows.Count, col + 2).End(xlUp).Row     ' colonne Année
        If derniere > EUS_LIGNE_ENTETE Then
            d = ws.Range(ws.Cells(EUS_LIGNE_ENTETE + 1, col), ws.Cells(derniere, col + EUS_NB_COLS - 1)).Value
            If IsArray(d) Then
                For i = 1 To UBound(d, 1)
                    If IsNumeric(d(i, 3)) And IsNumeric(d(i, 4)) And Not IsEmpty(d(i, 4)) Then
                        Ajouter dEus, CleRecherche(d(i, 2), d(i, 3)), Array(d(i, 4), d(i, 5), d(i, 6)), d(i, 3)
                    End If
                Next i
            End If
        End If
    Next bloc
End Sub

' Prix manuels : Produit, Année, Prix, Unité, Facteur, Source (1re ligne retenue)
Private Sub ChargerManuels()
    Dim ws As Worksheet, d As Variant, i As Long, f As Double
    Set ws = TrouverFeuille(F_MANUELS)
    If ws Is Nothing Then Exit Sub
    d = LireLignes(ws, 4, 6)
    If IsEmpty(d) Then Exit Sub
    For i = 1 To UBound(d, 1)
        If IsNumeric(d(i, 2)) And IsNumeric(d(i, 3)) And Not IsEmpty(d(i, 3)) Then
            If IsNumeric(d(i, 5)) And Not IsEmpty(d(i, 5)) Then f = CDbl(d(i, 5)) Else f = 1
            Ajouter dMan, CleRecherche(d(i, 1), d(i, 2)), Array(d(i, 3), TexteNet(d(i, 4)), f, TexteNet(d(i, 6))), d(i, 2)
        End If
    Next i
End Sub

Private Sub ChargerTaux()
    Dim rg As Range, i As Long
    Set rg = PlageNommee("t_TauxUSD")
    If rg Is Nothing Then Exit Sub
    For i = 1 To rg.Rows.Count
        If IsNumeric(rg.Cells(i, 1).Value) And IsNumeric(rg.Cells(i, 2).Value) And Not IsEmpty(rg.Cells(i, 2).Value) Then
            If CDbl(rg.Cells(i, 2).Value) > 0 Then dTaux(CLng(rg.Cells(i, 1).Value)) = CDbl(rg.Cells(i, 2).Value)
        End If
    Next i
End Sub

' Famille (minuscules) -> tableau des sources non vides, dans l'ordre des rangs
Private Function LireHierarchie() As Object
    Dim rg As Range, i As Long, j As Long, liste As String, d As Object

    Set d = CreateObject("Scripting.Dictionary")
    Set rg = PlageNommee("t_Hierarchie")
    If rg Is Nothing Then Err.Raise vbObjectError + 72, , "Tableau de hiérarchie introuvable : lancez InstallerClasseur."
    For i = 1 To rg.Rows.Count
        If TexteNet(rg.Cells(i, 1).Value) <> "" Then
            liste = ""
            For j = 2 To rg.Columns.Count
                If TexteNet(rg.Cells(i, j).Value) <> "" Then liste = liste & "|" & TexteNet(rg.Cells(i, j).Value)
            Next j
            If liste <> "" Then d(LCase$(TexteNet(rg.Cells(i, 1).Value))) = Split(Mid$(liste, 2), "|")
        End If
    Next i
    Set LireHierarchie = d
End Function

' ======================================================================
' TAUX DE CHANGE INSEE
' ======================================================================

' Remplit le tableau t_TauxUSD (Paramètres) avec la moyenne annuelle des cours
' mensuels INSEE. Seules les années présentes à l'INSEE sont remplacées.
' En cas d'échec, le tableau est conservé tel quel. Renvoie un bilan court.
Public Function MettreAJourTauxInsee() As String
    Dim rg As Range, http As Object, xml As String, re As Object, m As Object
    Dim somme As Object, nb As Object, periode As String, valeur As String
    Dim i As Long, a As Long, anneeMin As Long, n As Long

    Set rg = PlageNommee("t_TauxUSD")
    If rg Is Nothing Then MettreAJourTauxInsee = "tableau absent (lancer InstallerClasseur).": Exit Function
    anneeMin = CLng(rg.Cells(1, 1).Value)

    On Error GoTo Echec
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.SetTimeouts 10000, 10000, 30000, 30000
    http.Open "GET", URL_INSEE & IDBANK_USD & "?startPeriod=" & anneeMin & "-01", False
    http.send
    If http.Status <> 200 Then Err.Raise vbObjectError + 80, , "HTTP " & http.Status
    xml = http.responseText

    ' Une balise <Obs .../> par mois : TIME_PERIOD="AAAA-MM" et OBS_VALUE="0.89"
    Set somme = CreateObject("Scripting.Dictionary")
    Set nb = CreateObject("Scripting.Dictionary")
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "<Obs\b[^>]*>"
    For Each m In re.Execute(xml)
        periode = Attribut(m.Value, "TIME_PERIOD")
        valeur = Attribut(m.Value, "OBS_VALUE")
        If periode Like "####-##" And Len(valeur) > 0 Then
            a = CLng(Left$(periode, 4))
            somme(a) = somme(a) + Val(valeur)       ' Val : point décimal
            nb(a) = nb(a) + 1
        End If
    Next m
    If nb.Count = 0 Then Err.Raise vbObjectError + 81, , "aucun cours dans la réponse INSEE"

    For i = 1 To rg.Rows.Count
        If IsNumeric(rg.Cells(i, 1).Value) And Not IsEmpty(rg.Cells(i, 1).Value) Then
            a = CLng(rg.Cells(i, 1).Value)
            If nb.Exists(a) Then
                rg.Cells(i, 2).Value = Round(somme(a) / nb(a), 4)
                rg.Cells(i, 3).Value = nb(a)                         ' colonne Nb mois
                rg.Cells(i, 4).Value = "INSEE " & IDBANK_USD         ' colonne Origine
                n = n + 1
            End If
        End If
    Next i
    MettreAJourTauxInsee = n & " année(s) mises à jour (INSEE)."
    Exit Function

Echec:
    MettreAJourTauxInsee = "non mis à jour (" & Err.Description & "), anciens taux conservés."
End Function

' Valeur d'un attribut XML nom="..." dans une balise, "" si absent
Private Function Attribut(ByVal balise As String, ByVal nom As String) As String
    Dim p As Long, q As Long
    p = InStr(1, balise, " " & nom & "=""", vbBinaryCompare)
    If p = 0 Then Exit Function
    p = p + Len(nom) + 3
    q = InStr(p, balise, """")
    If q > p Then Attribut = Mid$(balise, p, q - p)
End Function

' ======================================================================
' AIDE AU REMPLISSAGE : LISTE DES PRODUITS PAR SOURCE
' ======================================================================

Public Sub ListerProduitsSources()
    Dim ws As Worksheet, src As Worksheet, d As Variant, i As Long
    Dim vus As Object, lignes As Collection
    Dim nbCols As Long, cCode As Long, cProduit As Long, col As Variant, derniere As Long

    Set ws = FeuilleCible(F_PRODUITS_SOURCES, True)
    ws.Range("A1").Value = "Produits présents dans les feuilles importées (à copier dans « " & F_CORRESP & " »)"
    ws.Range("A1").Font.Bold = True

    ' RNM : produit + unité
    Set lignes = New Collection: Set vus = NouveauDico()
    Set src = TrouverFeuille(F_RNM)
    If Not src Is Nothing Then
        d = LireLignes(src, 1, 4)
        If Not IsEmpty(d) Then
            For i = 1 To UBound(d, 1)
                AjouterDistinct vus, lignes, Array(d(i, 1), d(i, 4))
            Next i
        End If
    End If
    EcrireListe ws, 1, Array("RNM : produit", "RNM : unité"), lignes

    ' FranceAgriMer : produit
    Set lignes = New Collection: Set vus = NouveauDico()
    Set src = TrouverFeuille(F_FAM)
    If Not src Is Nothing Then
        d = LireLignes(src, 1, 3)
        If Not IsEmpty(d) Then
            For i = 1 To UBound(d, 1)
                AjouterDistinct vus, lignes, Array(d(i, 1), d(i, 3))
            Next i
        End If
    End If
    EcrireListe ws, 4, Array("FranceAgriMer : produit", "Unité"), lignes

    ' FAOSTAT : code + libellé
    Set lignes = New Collection: Set vus = NouveauDico()
    Set src = TrouverFeuille(F_FAO)
    If Not src Is Nothing Then
        nbCols = src.Cells(1, src.Columns.Count).End(xlToLeft).Column
        cCode = ColonneEntete(src, nbCols, FAO_CODE, False)
        cProduit = ColonneEntete(src, nbCols, FAO_PRODUIT, True)
        If cCode > 0 And cProduit > 0 Then
            d = LireLignes(src, 1, nbCols)
            If Not IsEmpty(d) Then
                For i = 1 To UBound(d, 1)
                    AjouterDistinct vus, lignes, Array(d(i, cCode), d(i, cProduit))
                Next i
            End If
        End If
    End If
    EcrireListe ws, 7, Array("FAOSTAT : code produit", "Produit"), lignes

    ' Eurostat : code + libellé (deux blocs)
    Set lignes = New Collection: Set vus = NouveauDico()
    Set src = TrouverFeuille(F_EUROSTAT)
    If Not src Is Nothing Then
        For Each col In Array(1, EUS_COL_BLOC2)
            derniere = src.Cells(src.Rows.Count, CLng(col) + 1).End(xlUp).Row
            For i = EUS_LIGNE_ENTETE + 1 To derniere
                AjouterDistinct vus, lignes, Array(src.Cells(i, CLng(col) + 1).Value, src.Cells(i, CLng(col)).Value)
            Next i
        Next col
    End If
    EcrireListe ws, 10, Array("Eurostat : code produit", "Produit"), lignes
End Sub

Private Sub AjouterDistinct(ByVal vus As Object, ByVal lignes As Collection, ByVal valeurs As Variant)
    Dim k As String
    If TexteNet(valeurs(0)) = "" Then Exit Sub
    k = CleRecherche(valeurs(0), valeurs(1))
    If vus.Exists(k) Then Exit Sub
    vus(k) = True
    lignes.Add valeurs
End Sub

' Écrit une liste à 2 colonnes à partir de la colonne col (en-têtes en ligne 3)
Private Sub EcrireListe(ByVal ws As Worksheet, ByVal col As Long, ByVal entetes As Variant, ByVal lignes As Collection)
    Dim out() As Variant, i As Long
    ws.Cells(3, col).Resize(1, 2).Value = entetes
    ws.Cells(3, col).Resize(1, 2).Font.Bold = True
    ws.Columns(col).NumberFormat = "@"                 ' codes : garder les zéros initiaux
    If lignes.Count = 0 Then
        ws.Cells(4, col).Value = "(feuille non importée ou vide)"
    Else
        ReDim out(1 To lignes.Count, 1 To 2)
        For i = 1 To lignes.Count
            out(i, 1) = TexteNet(lignes(i)(0))
            out(i, 2) = TexteNet(lignes(i)(1))
        Next i
        ws.Cells(4, col).Resize(lignes.Count, 2).Value = out
    End If
    ws.Columns(col).Resize(, 2).AutoFit
End Sub

' ======================================================================
' UTILITAIRES
' ======================================================================

Private Function NouveauDico() As Object
    Set NouveauDico = CreateObject("Scripting.Dictionary")
    NouveauDico.CompareMode = vbTextCompare
End Function

' Ajoute (sans écraser : la 1re valeur gagne) et note l'année
Private Sub Ajouter(ByVal d As Object, ByVal k As String, ByVal v As Variant, ByVal annee As Variant)
    If Not d.Exists(k) Then d.Add k, v
    If IsNumeric(annee) And Not IsEmpty(annee) Then dAnnees(CLng(annee)) = True
End Sub

Private Function AnneesTriees() As Long()
    Dim t() As Long, k As Variant, i As Long, j As Long, x As Long
    If dAnnees.Count = 0 Then Err.Raise vbObjectError + 73, , "Aucune donnée de prix importée."
    ReDim t(0 To dAnnees.Count - 1)
    For Each k In dAnnees.Keys
        ' Plage choisie sur la feuille Accueil (vide = toutes les années)
        If CLng(k) >= ParamLong("p_ConsoAnneeDebut", 0) And CLng(k) <= ParamLong("p_ConsoAnneeFin", 9999) Then
            t(i) = CLng(k): i = i + 1
        End If
    Next k
    If i = 0 Then Err.Raise vbObjectError + 74, , "Aucune donnée de prix dans la plage d'années choisie (feuille Accueil)."
    ReDim Preserve t(0 To i - 1)
    For i = 1 To UBound(t)                         ' tri par insertion
        x = t(i): j = i - 1
        Do While j >= 0
            If t(j) <= x Then Exit Do
            t(j + 1) = t(j): j = j - 1
        Loop
        t(j + 1) = x
    Next i
    AnneesTriees = t
End Function

' N° de la colonne de la ligne 1 dont l'en-tête vaut nom (exact = True)
' ou commence par nom (exact = False) ; casse ignorée. 0 si absente.
Private Function ColonneEntete(ByVal ws As Worksheet, ByVal nbCols As Long, _
                               ByVal nom As String, ByVal exact As Boolean) As Long
    Dim j As Long, t As String
    For j = 1 To nbCols
        t = TexteNet(ws.Cells(1, j).Value)
        If exact Then
            If StrComp(t, nom, vbTextCompare) = 0 Then ColonneEntete = j: Exit Function
        Else
            If StrComp(Left$(t, Len(nom)), nom, vbTextCompare) = 0 Then ColonneEntete = j: Exit Function
        End If
    Next j
End Function
