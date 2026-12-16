Attribute VB_Name = "ImportPrixRNM"
Option Explicit
Option Private Module

' ============================================================================
' Module : ImportPrixRNM
' Prix moyens mensuels et annuels des produits du RNM (FranceAgriMer)
' Produits : tous ceux de la liste de la page ?SAINOMPRODUIT
' Pour chaque produit et chaque annee demandee :
'   POST /prix (MENSUEL=1&ESPECE=<id>&LASTDATE=31-12-<aa>) -> texte SYLK
'   lecture SYLK -> moyenne de chaque mois, puis moyenne annuelle
' Stade retenu : "Production", sinon "Marche de producteurs" (autres stades ignores).
' Resultat : une ligne par produit / annee / unite dans la feuille "Prix RNM",
'            et un bilan par produit dans la feuille "Prix RNM - bilan".
' Import complet : de l'annee de debut (Parametres) a l'annee en cours.
' Mise a jour   : seulement les N dernieres annees (Parametres) ; les lignes
'                 plus anciennes de la feuille sont conservees.
' Depend de ImportProduitsRNM.ObtenirListeProduits.
' ============================================================================

Private Const URL_BASE As String = "https://rnm.franceagrimer.fr/prix"
Private Const ERREURS_MAX As Long = 3      ' arret apres N produits consecutifs en erreur
Private Const ANNEE_DEBUT As Long = 2020   ' defaut si Parametres absent (donnees des 1995)
Private Const NB_ANNEES_MAJ As Long = 2    ' defaut si Parametres absent
Private Const PAUSE_SEC As Long = 1        ' pause entre deux requetes (0 = aucune)
Private Const MAX_LIG As Long = 5000       ' garde-fou : lignes SYLK lues
Private Const MAX_COL As Long = 20         ' garde-fou : colonnes SYLK lues
Private Const UNITES_MAX As Long = 3       ' garde-fou : unites differentes par produit et par annee
Private Const NB_COL_SORTIE As Long = 20   ' A..T de la feuille Prix RNM
Private Const COL_ANNEE As Long = 2
Private Const LONG_MAX_SERIES As Long = 250 ' longueur max du texte "Series"

' Point d'entree (appele par l'orchestrateur). Renvoie le bilan.
' Parametre p_RnmMaxProduits : 0 = tous les produits, sinon les N premiers (test).
Public Function ImporterPrixRNM(ByVal majSeulement As Boolean) As String
    Dim calcInitial As Long, anneeDebut As Long, erreur As String

    If majSeulement Then
        anneeDebut = Year(Date) - ParamLong("p_NbAnneesMaj", NB_ANNEES_MAJ) + 1
    Else
        anneeDebut = ParamLong("p_AnneeDebutRNM", ANNEE_DEBUT)
    End If

    calcInitial = Application.Calculation
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    ImporterPrixRNM = TraiterProduits(ParamLong("p_RnmMaxProduits", 0), anneeDebut, majSeulement)
    If Err.Number <> 0 Then erreur = Err.Description
    On Error GoTo 0

    Application.Calculation = calcInitial
    Application.EnableEvents = True
    Application.StatusBar = False
    If erreur <> "" Then Err.Raise vbObjectError + 60, "RNM", erreur
End Function

Private Function TraiterProduits(ByVal limite As Long, ByVal anneeDebut As Long, _
                                 ByVal majSeulement As Boolean) As String
    Dim http As Object, produits As Collection, ws As Worksheet
    Dim i As Long, nb As Long, ligne As Long, debut As Long
    Dim bilan() As Variant, remarque As String, ok As Boolean
    Dim consecutives As Long, nbErreurs As Long, nbVides As Long
    Dim arret As String, heureDebut As Date, message As String
    Dim anciennes As Variant

    heureDebut = Now
    Set produits = ObtenirListeProduits()
    EcrireListeProduits produits
    nb = produits.Count
    If limite > 0 And limite < nb Then nb = limite   ' mode test

    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.SetTimeouts 10000, 10000, 30000, 60000

    ' Mise a jour : on garde les lignes des annees non retelechargees
    If majSeulement And Not TrouverFeuille(F_RNM) Is Nothing Then
        anciennes = LignesAnciennes(LireLignes(TrouverFeuille(F_RNM), 1, NB_COL_SORTIE), COL_ANNEE, anneeDebut)
    End If

    Set ws = PreparerFeuille()
    ligne = 2                                   ' ligne 1 = en-tetes
    If Not IsEmpty(anciennes) Then
        ws.Cells(2, 1).Resize(UBound(anciennes, 1), NB_COL_SORTIE).Value = anciennes
        ligne = 2 + UBound(anciennes, 1)
    End If
    ReDim bilan(1 To nb, 1 To 3)                ' produit, lignes ecrites, remarque

    For i = 1 To nb
        If i > 1 Then Attendre
        Application.StatusBar = "Import RNM : produit " & i & " / " & nb & " (" & produits(i) & ")"

        debut = ligne
        remarque = vbNullString
        ok = TraiterProduit(http, CStr(produits(i)), anneeDebut, ws, ligne, remarque)
        bilan(i, 1) = produits(i)
        bilan(i, 2) = ligne - debut
        bilan(i, 3) = remarque

        If ok Then
            consecutives = 0
            If ligne = debut Then nbVides = nbVides + 1
        Else
            consecutives = consecutives + 1
            nbErreurs = nbErreurs + 1
            ' Erreurs en serie : probablement reseau, proxy ou blocage du serveur
            If consecutives >= ERREURS_MAX Then
                arret = "Arret anticipe apres " & ERREURS_MAX & " erreurs consecutives (reseau, blocage du serveur ou donnees inattendues : voir " & F_RNM_BILAN & ")."
                Exit For
            End If
        End If
    Next i

    ' Produits non atteints en cas d'arret anticipe
    If Len(arret) > 0 Then
        For i = i + 1 To nb
            bilan(i, 1) = produits(i)
            bilan(i, 3) = "Non traite"
        Next i
    End If

    FinaliserFeuille ws, ligne - 2
    EcrireBilan bilan

    message = "Annees " & anneeDebut & " a " & Year(Date) & " ; produits : " & nb & " sur " & produits.Count & _
              " ; en erreur : " & nbErreurs & " ; sans donnees : " & nbVides & _
              " ; duree " & Format(Now - heureDebut, "hh:nn:ss") & "."
    If Len(arret) > 0 Then message = arret & " " & message
    TraiterProduits = message
End Function

' Traite un produit : lit ESPECE, interroge chaque annee, ecrit les lignes dans
' ws a partir de "ligne" (avancee du nombre de lignes ecrites).
' Retourne False si une erreur (reseau, HTTP, donnees) a interrompu ce produit ;
' remarque recoit alors le message d'erreur, sinon un commentaire eventuel.
' Une erreur ici n'arrete pas les autres produits.
Private Function TraiterProduit(ByVal http As Object, ByVal produit As String, _
                                ByVal anneeDebut As Long, ByVal ws As Worksheet, _
                                ByRef ligne As Long, ByRef remarque As String) As Boolean
    Dim espece As String, texte As String, cel As Variant, derniere As Long
    Dim res() As Variant, n As Long, annee As Long, anneeFin As Long, ignorees As String

    On Error GoTo Echec
    anneeFin = Year(Date)                      ' annee en cours, lue sur le poste
    ReDim res(1 To (anneeFin - anneeDebut + 1) * UNITES_MAX, 1 To NB_COL_SORTIE)

    ' --- Identifiant ESPECE ------------------------------------------------
    http.Open "GET", ConstruireUrl(produit), False
    http.send
    VerifierStatut http, "page produit"
    espece = EspeceDepuisHtml(http.responseText)
    If Len(espece) = 0 Then
        remarque = "ESPECE introuvable (produit ignore)"
        TraiterProduit = True
        Exit Function
    End If

    ' --- Une requete par annee ---------------------------------------------
    For annee = anneeDebut To anneeFin
        Attendre

        http.Open "POST", URL_BASE, False
        http.setRequestHeader "Content-Type", "application/x-www-form-urlencoded"
        http.send "MENSUEL=1&ESPECE=" & espece & "&LASTDATE=31-12-" & Right$(CStr(annee), 2)
        VerifierStatut http, "annee " & annee
        texte = TexteDepuisOctets(http.responseBody)

        derniere = 0
        If http.Status = 200 And InStr(Left$(texte, 20), "ID;") > 0 Then
            cel = ParserSlk(texte, derniere)
            If AjouterAnnee(cel, derniere, produit, annee, res, n) Then GoTo AnneeSuivante
        End If
        ' Reponse inattendue ou aucun prix : l'annee est ignoree et signalee
        ignorees = ignorees & IIf(Len(ignorees) > 0, ", ", "") & annee
AnneeSuivante:
    Next annee

    If n > 0 Then
        ws.Cells(ligne, 1).Resize(n, NB_COL_SORTIE).Value = res
        ligne = ligne + n
    End If
    If Len(ignorees) > 0 Then remarque = "Annees sans donnees : " & ignorees
    TraiterProduit = True
    Exit Function

Echec:
    remarque = "ERREUR " & Err.Number & " : " & Err.Description
    TraiterProduit = False
End Function

' URL de la page d'un produit. Seul endroit a modifier pour les noms composes
' (espaces, accents, apostrophes) une fois leur regle connue.
Private Function ConstruireUrl(ByVal produit As String) As String
    ConstruireUrl = URL_BASE & "?" & Replace(produit, " ", "%20")
End Function

Private Sub Attendre()
    If PAUSE_SEC > 0 Then Application.Wait Now + PAUSE_SEC / 86400#
End Sub

' Leve une erreur si le serveur refuse ou limite les requetes (403, 429) ou plante (5xx).
' Evite de prendre un refus pour une simple annee sans donnees.
Private Sub VerifierStatut(ByVal http As Object, ByVal contexte As String)
    If http.Status = 403 Or http.Status = 429 Or http.Status >= 500 Then
        Err.Raise vbObjectError + 11, , "HTTP " & http.Status & " " & http.statusText & " (" & contexte & ")"
    End If
End Sub

' Feuille bilan : une ligne par produit (lignes ecrites, remarque ou erreur)
Private Sub EcrireBilan(ByRef bilan() As Variant)
    Dim ws As Worksheet
    Set ws = FeuilleVide(F_RNM_BILAN)
    ws.Range("A1:C1").Value = Array("Produit", "Lignes écrites", "Remarque")
    ws.Range("A1:C1").Font.Bold = True
    If UBound(bilan, 1) >= 1 Then ws.Range("A2").Resize(UBound(bilan, 1), 3).Value = bilan
    ws.Columns("A:C").AutoFit
End Sub

' ----------------------------------------------------------------------------
' Lecture SYLK. Retourne un tableau cel(ligne, colonne) ; derniere = derniere
' ligne renseignee. Les enregistrements C (cellule) et F (format) peuvent tous
' deux porter X et Y : la position courante est donc mise a jour par les deux,
' puis la valeur K d'un enregistrement C est rangee a cette position.
' Texte : "..." -> String ; nombre -> Double (point decimal, via Val).
' ----------------------------------------------------------------------------
Private Function ParserSlk(ByVal texte As String, ByRef derniere As Long) As Variant
    Dim cel() As Variant, lignes() As String, ligne As String
    Dim champs() As String, j As Long
    Dim x As Long, y As Long, i As Long, valeur As String, aValeur As Boolean

    ReDim cel(1 To MAX_LIG, 1 To MAX_COL)

    lignes = Split(Replace(texte, vbCr, vbNullString), vbLf)
    For i = 0 To UBound(lignes)
        ligne = lignes(i)
        If Left$(ligne, 2) = "C;" Or Left$(ligne, 2) = "F;" Then
            ' Decoupage en champs : une lettre (X, Y, K...) suivie de sa valeur
            champs = Split(ligne, ";")
            aValeur = False
            j = 1
            Do While j <= UBound(champs)
                Select Case Left$(champs(j), 1)
                    Case "X": x = CLng(Val(Mid$(champs(j), 2)))
                    Case "Y": y = CLng(Val(Mid$(champs(j), 2)))
                    Case "K"
                        valeur = Mid$(champs(j), 2)
                        ' Texte entre guillemets contenant ";" (ecrit ";;") : on recolle les champs
                        If Left$(valeur, 1) = """" Then
                            Do While (Len(valeur) < 2 Or Right$(valeur, 1) <> """") And j < UBound(champs)
                                j = j + 1
                                valeur = valeur & ";" & champs(j)
                            Loop
                        End If
                        aValeur = (Left$(ligne, 1) = "C")
                End Select
                j = j + 1
            Loop

            ' Garde-fou : une cellule hors du tableau ferait perdre des donnees sans prevenir
            If aValeur And (x > MAX_COL Or y > MAX_LIG) Then
                Err.Raise vbObjectError + 12, , "SYLK plus grand que prevu (colonne " & x & ", ligne " & y & " ; MAX_COL = " & MAX_COL & ", MAX_LIG = " & MAX_LIG & ")."
            End If
            If aValeur And x >= 1 And x <= MAX_COL And y >= 1 And y <= MAX_LIG Then
                If Left$(valeur, 1) = """" Then
                    cel(y, x) = Mid$(valeur, 2, Len(valeur) - 2)
                Else
                    cel(y, x) = Val(valeur)         ' Val : toujours le point decimal
                End If
                If y > derniere Then derniere = y
            End If
        End If
    Next i
    ParserSlk = cel
End Function

' Ajoute a res les lignes d'une annee : une ligne par unite presente dans le
' stade retenu (on ne moyenne jamais des prix exprimes dans des unites differentes).
' Retourne False (sans rien ajouter) si l'annee n'a aucun prix.
Private Function AjouterAnnee(ByRef cel As Variant, ByVal derniere As Long, ByVal produit As String, _
                              ByVal annee As Long, ByRef res() As Variant, ByRef n As Long) As Boolean
    Dim stade As String, unites As Object, y As Long, u As Variant

    If derniere < 5 Then Exit Function
    stade = StadeRetenu(cel, derniere)

    ' Unites distinctes du stade retenu (colonne 4 du SYLK)
    Set unites = CreateObject("Scripting.Dictionary")
    unites.CompareMode = vbTextCompare
    For y = 5 To derniere
        If StrComp(Trim$(CStr(cel(y, 1))), stade, vbTextCompare) = 0 Then
            unites(Trim$(CStr(cel(y, 4)))) = True
        End If
    Next y

    For Each u In unites.Keys
        If AjouterLigne(cel, derniere, produit, annee, stade, CStr(u), res, n) Then AjouterAnnee = True
    Next u
End Function

' Calcule la ligne d'une annee pour une unite et l'ajoute a res.
' Colonnes : 1 Produit, 2 Annee, 3 Stade, 4 Unite, 5-16 janvier..decembre,
'            17 Moyenne annuelle, 18 Nb mois avec donnees,
'            19 Nb series (lignes du RNM moyennees : sert au seuil de representativite),
'            20 Series (libelles des colonnes 2 et 3 du SYLK, pour controle).
' Moyenne du mois = moyenne de tous les prix du stade et de l'unite (poids egal) ;
' moyenne annuelle = moyenne des mois qui ont des donnees.
Private Function AjouterLigne(ByRef cel As Variant, ByVal derniere As Long, ByVal produit As String, _
                              ByVal annee As Long, ByVal stade As String, ByVal unite As String, _
                              ByRef res() As Variant, ByRef n As Long) As Boolean
    Dim y As Long, m As Long
    Dim somme(1 To 12) As Double, nb(1 To 12) As Long
    Dim moyMois As Double, total As Double, nbMois As Long
    Dim nbSeries As Long, series As String, aPrix As Boolean

    For y = 5 To derniere
        If StrComp(Trim$(CStr(cel(y, 1))), stade, vbTextCompare) = 0 And _
           StrComp(Trim$(CStr(cel(y, 4))), unite, vbTextCompare) = 0 Then
            aPrix = False
            For m = 1 To 12
                ' Prix present = nombre (les cellules vides K"" sont des chaines vides)
                If VarType(cel(y, 4 + m)) = vbDouble Then
                    somme(m) = somme(m) + cel(y, 4 + m)
                    nb(m) = nb(m) + 1
                    aPrix = True
                End If
            Next m
            If aPrix Then
                nbSeries = nbSeries + 1
                series = series & IIf(Len(series) > 0, " | ", "") & _
                         Trim$(CStr(cel(y, 2)) & " " & CStr(cel(y, 3)))
            End If
        End If
    Next y

    For m = 1 To 12
        If nb(m) > 0 Then nbMois = nbMois + 1
    Next m
    If nbMois = 0 Then Exit Function

    If n >= UBound(res, 1) Then
        Err.Raise vbObjectError + 10, , "Trop d'unites differentes pour " & produit & " en " & annee & " (UNITES_MAX = " & UNITES_MAX & ")."
    End If

    n = n + 1
    res(n, 1) = produit
    res(n, 2) = annee
    res(n, 3) = stade
    res(n, 4) = unite
    For m = 1 To 12
        If nb(m) > 0 Then
            moyMois = somme(m) / nb(m)
            res(n, 4 + m) = moyMois
            total = total + moyMois
        End If
    Next m
    res(n, 17) = total / nbMois
    res(n, 18) = nbMois
    res(n, 19) = nbSeries
    res(n, 20) = Left$(series, LONG_MAX_SERIES)
    AjouterLigne = True
End Function

' Stade a conserver : "Production" s'il existe dans la reponse, sinon "Marche de producteurs"
Private Function StadeRetenu(ByRef cel As Variant, ByVal derniere As Long) As String
    Dim y As Long
    StadeRetenu = "Marché de producteurs"
    For y = 5 To derniere
        If StrComp(Trim$(CStr(cel(y, 1))), "Production", vbTextCompare) = 0 Then
            StadeRetenu = "Production"
            Exit Function
        End If
    Next y
End Function

' Feuille "Prix RNM" videe, avec ses en-tetes (noms de mois en toutes lettres)
Private Function PreparerFeuille() As Worksheet
    Dim ws As Worksheet, m As Long, mois As Variant

    mois = Array("Janvier", "Février", "Mars", "Avril", "Mai", "Juin", _
                 "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre")

    Set ws = FeuilleVide(F_RNM)
    ws.Range("A1:D1").Value = Array("Produit", "Année", "Stade", "Unité")
    For m = 0 To 11
        ws.Cells(1, 5 + m).Value = mois(m)
    Next m
    ws.Cells(1, 17).Value = "Moyenne annuelle"
    ws.Cells(1, 18).Value = "Nb mois"
    ws.Cells(1, 19).Value = "Nb séries"
    ws.Cells(1, 20).Value = "Séries"
    ws.Range("A1:T1").Font.Bold = True
    Set PreparerFeuille = ws
End Function

' Mise en forme finale (nbLignes = nombre de lignes de donnees ecrites)
Private Sub FinaliserFeuille(ByVal ws As Worksheet, ByVal NbLignes As Long)
    If NbLignes > 0 Then ws.Range("E2").Resize(NbLignes, 13).NumberFormat = "0.00"   ' E..Q
    ws.Columns("A:S").AutoFit
End Sub

' Retourne la feuille demandee, videe (creee si absente)
Private Function FeuilleVide(ByVal nom As String) As Worksheet
    Set FeuilleVide = FeuilleCible(nom, True)
    FeuilleVide.Range("C:D").NumberFormat = "@"   ' texte : "40-45mm" ne doit pas devenir une date
End Function

' Decode les octets bruts avec la page de codes ANSI de Windows (1252 en France)
Private Function TexteDepuisOctets(ByVal corps As Variant) As String
    Dim octets() As Byte
    octets = corps
    TexteDepuisOctets = StrConv(octets, vbUnicode)
End Function

' Lit la valeur du champ cache ESPECE dans le HTML
Private Function EspeceDepuisHtml(ByVal html As String) As String
    Dim m As Object
    Set m = NouvelleRegex("name\s*=\s*""ESPECE""\s+value\s*=\s*""(\d+)""").Execute(html)
    If m.Count > 0 Then EspeceDepuisHtml = m(0).SubMatches(0)
End Function

Private Function NouvelleRegex(ByVal motif As String) As Object
    Set NouvelleRegex = CreateObject("VBScript.RegExp")
    NouvelleRegex.Pattern = motif
    NouvelleRegex.IgnoreCase = True
End Function



' Liste des produits du RNM dans la feuille "Produits RNM" (aide au remplissage
' de la feuille Correspondances)
Private Sub EcrireListeProduits(ByVal produits As Collection)
    Dim ws As Worksheet, sortie() As Variant, i As Long
    Set ws = FeuilleCible(F_RNM_PRODUITS, True)
    ws.Range("A1").Value = "Produits RNM"
    ws.Range("A1").Font.Bold = True
    If produits.Count = 0 Then Exit Sub
    ReDim sortie(1 To produits.Count, 1 To 1)
    For i = 1 To produits.Count
        sortie(i, 1) = produits(i)
    Next i
    ws.Range("A2").Resize(produits.Count, 1).Value = sortie
    ws.Columns(1).AutoFit
End Sub
