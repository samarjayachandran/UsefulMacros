Attribute VB_Name = "ImportProduction"
Option Explicit
Option Private Module

' =========================================================================
' Module : ImportProduction (ex-ImportLocal)
' Production agricole France à partir du fichier SAA (Agreste) téléchargé
' par l'utilisateur : onglet Sommaire -> liste des onglets à lire, puis
' une ligne par produit (région France), une colonne par année.
' Mise à jour et import complet font le même traitement : le fichier SAA
' contient toujours toutes les années.
' =========================================================================

' =========================================================================
' CONFIGURATION
' =========================================================================
Private Const TITRE_SELECTION As String = "Sélectionnez le fichier SAA (données régionales)"
Private Const NOM_ONGLET_SOMMAIRE As String = "Sommaire"
Private Const LIMITE_RECHERCHE As Long = 100          ' nb max de lignes pour trouver les en-têtes
Private Const REGION_VOULUE As String = "001 - FRANCE" ' valeur de LIB_REG2 conservée (ainsi que région vide ou 0)
' Unités par onglet (en dur, faute de source dans le fichier)
Private Const UNITE_TEC As String = "TEC"          ' onglets PRA et PRV
Private Const UNITE_OEUFS As String = "millier d'oeufs"   ' onglet OEU
Private Const UNITE_LAIT As String = "hl"          ' onglet LAI (hectolitres)
Private Const UNITE_DEFAUT As String = "Quintal"   ' tous les autres onglets
Private Const ENTETE_UNITE As String = "Unité"     ' en-tête de la colonne dans la destination
Private Const NB_FORMES As Long = 4                    ' PROD_, PROD_TT_, LAIT_, PRODUCTION_

' Bornes de PLAUSIBILITÉ d'une année (pas les années voulues) :
' elles servent seulement à rejeter un en-tête absurde du type PROD_0000.
Private Const ANNEE_MIN As Long = 1900
Private Const ANNEE_MAX As Long = 2100

' Résultat de l'analyse des en-têtes d'un onglet
Private Type InfoOnglet
    LigneEntetes As Long
    dernCol As Long
    ColLib As Long          ' colonne LIB_SAA
    ColReg As Long          ' colonne LIB_REG2
    nbAnnees As Long
    annees() As Long        ' année de chaque colonne retenue
    colonnes() As Long      ' n° de colonne source correspondant
End Type

' =========================================================================
' PROCÉDURE PRINCIPALE
' =========================================================================
' Renvoie le bilan de l'import ("Annulé : ..." si l'utilisateur annule).
' Lève une erreur si le fichier est invalide.
Public Function ImporterProduction(ByVal majSeulement As Boolean) As String

    Dim wbSource As Workbook
    Dim wsSommaire As Worksheet, wsSource As Worksheet
    Dim colDescriptif As Long, colOnglet As Long, ligneSommaire As Long
    Dim dernCol As Long, iSom As Long, idx As Long, k As Long
    Dim dernLigneSommaire As Long, nbOnglets As Long, ligneDest As Long
    Dim descriptifs() As String, nomsOnglets() As String
    Dim infos() As InfoOnglet
    Dim presente(ANNEE_MIN To ANNEE_MAX) As Boolean   ' années trouvées (tous onglets)
    Dim posAnnee(ANNEE_MIN To ANNEE_MAX) As Long      ' rang de chaque année dans la destination
    Dim annee As Long, nbAnnees As Long, premiereAnnee As Long, derniereAnnee As Long
    Dim nbColDest As Long, largeurEffacement As Long, colUniteAncienne As Long
    Dim probleme As String, erreurs As String, avertissement As String, chemin As String
    Dim msg As String, erreur As String
    Dim wsDest As Worksheet

    On Error GoTo GestionErreur
    Application.ScreenUpdating = False

    ' --- Etape 0 : choix du fichier source par l'utilisateur ---
    chemin = ChoisirFichierSource()
    If Len(chemin) = 0 Then
        msg = "Annulé : aucun fichier SAA sélectionné."
        GoTo fin
    End If

    ' Fichier déjà ouvert : on refuse, sinon la fermeture finale le fermerait
    ' aussi chez l'utilisateur, avec perte de ses modifications non enregistrées.
    If EstDejaOuvert(chemin) Then
        erreur = "Le fichier SAA est déjà ouvert dans Excel. Fermez-le puis relancez l'import."
        GoTo fin
    End If

    Set wbSource = Workbooks.Open(Filename:=chemin, ReadOnly:=True, UpdateLinks:=0)

    ' --- Étape 1 : lecture de la table de l'onglet Sommaire ---
    Set wsSommaire = ObtenirOnglet(wbSource, NOM_ONGLET_SOMMAIRE)
    If wsSommaire Is Nothing Then
        erreur = "Onglet '" & NOM_ONGLET_SOMMAIRE & "' introuvable dans le fichier SAA."
        GoTo fin
    End If

    For iSom = 1 To LIMITE_RECHERCHE
        dernCol = DerniereColonne(wsSommaire, iSom)
        colDescriptif = TrouverColonne(wsSommaire, iSom, dernCol, "Descriptif")
        colOnglet = TrouverColonne(wsSommaire, iSom, dernCol, "Onglet")
        If colDescriptif > 0 And colOnglet > 0 Then
            ligneSommaire = iSom
            Exit For
        End If
    Next iSom

    If ligneSommaire = 0 Then
        erreur = "Colonnes 'Descriptif' et/ou 'Onglet' introuvables dans les " & _
                 LIMITE_RECHERCHE & " premières lignes du Sommaire."
        GoTo fin
    End If

    dernLigneSommaire = wsSommaire.Cells(wsSommaire.Rows.Count, colOnglet).End(xlUp).Row
    nbOnglets = dernLigneSommaire - ligneSommaire
    If nbOnglets < 1 Then
        erreur = "La table Sommaire ne contient aucune ligne de données."
        GoTo fin
    End If

    ReDim descriptifs(1 To nbOnglets)
    ReDim nomsOnglets(1 To nbOnglets)
    ReDim infos(1 To nbOnglets)
    For idx = 1 To nbOnglets
        descriptifs(idx) = TexteCellule(wsSommaire, ligneSommaire + idx, colDescriptif)
        nomsOnglets(idx) = TexteCellule(wsSommaire, ligneSommaire + idx, colOnglet)
    Next idx

    ' --- Étape 2 : analyse des en-têtes de tous les onglets (1re passe) ---
    ' On en déduit l'union des années présentes, sans aucune année en dur.
    For idx = 1 To nbOnglets
        Set wsSource = ObtenirOnglet(wbSource, nomsOnglets(idx))
        If wsSource Is Nothing Then
            probleme = "onglet introuvable"
        Else
            probleme = AnalyserOnglet(wsSource, infos(idx))
        End If

        If Len(probleme) > 0 Then
            infos(idx).nbAnnees = 0     ' onglet ignoré à l'étape 4
            erreurs = erreurs & "  - '" & nomsOnglets(idx) & "' : " & probleme & vbNewLine
        Else
            For k = 1 To infos(idx).nbAnnees
                presente(infos(idx).annees(k)) = True
            Next k
        End If
    Next idx

    ' Rang de chaque année (ordre croissant), sans tri explicite
    For annee = ANNEE_MIN To ANNEE_MAX
        If presente(annee) Then
            nbAnnees = nbAnnees + 1
            posAnnee(annee) = nbAnnees
            If premiereAnnee = 0 Then premiereAnnee = annee
            derniereAnnee = annee
        End If
    Next annee

    If nbAnnees = 0 Then
        erreur = "Aucune colonne PROD_xxxx, PROD_TT_xxxx, LAIT_xxxx ou PRODUCTION_xxxx exploitable dans le fichier." & _
                 vbNewLine & erreurs
        GoTo fin
    End If

    ' --- Étape 3 : préparation de la feuille destination ---
    nbColDest = nbAnnees + 3          ' LIB_SAA + années + Descriptif + Unité
    Set wsDest = FeuilleCible(F_PRODUCTION)

    ' On efface le bloc de l'import précédent (jusqu'à son ancienne colonne
    ' "Descriptif" ou "Unité") ou le nouveau bloc si celui-ci est plus large.
    largeurEffacement = TrouverColonne(wsDest, 1, DerniereColonne(wsDest, 1), "Descriptif")
    colUniteAncienne = TrouverColonne(wsDest, 1, DerniereColonne(wsDest, 1), ENTETE_UNITE)
    If colUniteAncienne > largeurEffacement Then largeurEffacement = colUniteAncienne
    If largeurEffacement < nbColDest Then largeurEffacement = nbColDest
    wsDest.Range(wsDest.Cells(1, 1), wsDest.Cells(wsDest.Rows.Count, largeurEffacement)).ClearContents

    wsDest.Cells(1, 1).Value = "LIB_SAA"
    For annee = premiereAnnee To derniereAnnee
        If posAnnee(annee) > 0 Then wsDest.Cells(1, posAnnee(annee) + 1).Value = "PROD_" & annee
    Next annee
    wsDest.Cells(1, nbColDest - 1).Value = "Descriptif"
    wsDest.Cells(1, nbColDest).Value = ENTETE_UNITE
    ligneDest = 2

    ' --- Étape 4 : copie des onglets valides (2e passe) ---
    For idx = 1 To nbOnglets
        If infos(idx).nbAnnees > 0 Then
            Set wsSource = ObtenirOnglet(wbSource, nomsOnglets(idx))
            avertissement = CopierOnglet(wsSource, infos(idx), descriptifs(idx), _
                                         UnitePourOnglet(nomsOnglets(idx)), _
                                         wsDest, ligneDest, posAnnee, nbColDest)
            If Len(avertissement) > 0 Then
                erreurs = erreurs & "  - '" & nomsOnglets(idx) & "' : " & avertissement & vbNewLine
            End If
        End If
    Next idx

    ' --- Rapport final ---
    wsDest.Rows(1).Font.Bold = True
    msg = (ligneDest - 2) & " lignes, années " & premiereAnnee & " à " & derniereAnnee & _
          " (fichier " & wbSource.Name & ")."
    If Len(erreurs) > 0 Then
        msg = msg & vbNewLine & "Onglets ignorés ou avertissements :" & vbNewLine & erreurs
    End If

fin:
    ' Nettoyage exécuté dans tous les cas (succès, validation échouée, erreur)
    On Error Resume Next
    If Not wbSource Is Nothing Then wbSource.Close SaveChanges:=False
    Application.ScreenUpdating = True
    On Error GoTo 0
    If Len(erreur) > 0 Then Err.Raise vbObjectError + 100, "Production", erreur
    ImporterProduction = msg
    Exit Function

GestionErreur:
    erreur = "Erreur " & Err.Number & " : " & Err.Description
    Resume fin
End Function

' =========================================================================
' ANALYSE DES EN-TÊTES D'UN ONGLET
' Retourne "" si l'onglet est exploitable, sinon la raison du rejet.
' Règle des formes : on prend la 1re forme (PROD_, puis PROD_TT_, puis LAIT_, puis PRODUCTION_)
' qui possède au moins une colonne année valide ; toutes les années de CETTE
' forme sont retenues, les autres formes de l'onglet sont ignorées.
' =========================================================================
Private Function AnalyserOnglet(ByVal ws As Worksheet, ByRef info As InfoOnglet) As String

    Dim vide As InfoOnglet
    Dim i As Long, forme As Long

    info = vide

    ' Ligne d'en-têtes : première ligne contenant LIB_SAA
    For i = 1 To LIMITE_RECHERCHE
        info.dernCol = DerniereColonne(ws, i)
        info.ColLib = TrouverColonne(ws, i, info.dernCol, "LIB_SAA")
        If info.ColLib > 0 Then
            info.LigneEntetes = i
            Exit For
        End If
    Next i
    If info.LigneEntetes = 0 Then
        AnalyserOnglet = "en-tête 'LIB_SAA' introuvable"
        Exit Function
    End If

    ' Sans LIB_REG2 on ne peut pas filtrer : on ne prend rien
    info.ColReg = TrouverColonne(ws, info.LigneEntetes, info.dernCol, "LIB_REG2")
    If info.ColReg = 0 Then
        AnalyserOnglet = "en-tête 'LIB_REG2' introuvable"
        Exit Function
    End If

    For forme = 1 To NB_FORMES
        RechercherAnnees ws, info.LigneEntetes, info.dernCol, PrefixeForme(forme), info
        If info.nbAnnees > 0 Then Exit For
    Next forme

    If info.nbAnnees = 0 Then
        AnalyserOnglet = "aucune colonne PROD_xxxx, PROD_TT_xxxx, LAIT_xxxx ou PRODUCTION_xxxx trouvée"
    End If
End Function

' Remplit info.Annees / info.Colonnes avec les colonnes dont l'en-tête est
' prefixe + 4 chiffres. En cas d'année en double, la première colonne gagne.
Private Sub RechercherAnnees(ByVal ws As Worksheet, ByVal ligne As Long, ByVal dernCol As Long, _
                             ByVal prefixe As String, ByRef info As InfoOnglet)

    Dim j As Long, k As Long, annee As Long, doublon As Boolean
    Dim annees() As Long, colonnes() As Long

    ReDim annees(1 To dernCol)
    ReDim colonnes(1 To dernCol)
    info.nbAnnees = 0

    For j = 1 To dernCol
        annee = LireAnnee(TexteCellule(ws, ligne, j), prefixe)
        If annee > 0 Then
            doublon = False
            For k = 1 To info.nbAnnees
                If annees(k) = annee Then
                    doublon = True
                    Exit For
                End If
            Next k
            If Not doublon Then
                info.nbAnnees = info.nbAnnees + 1
                annees(info.nbAnnees) = annee
                colonnes(info.nbAnnees) = j
            End If
        End If
    Next j

    If info.nbAnnees > 0 Then
        ReDim Preserve annees(1 To info.nbAnnees)
        ReDim Preserve colonnes(1 To info.nbAnnees)
        info.annees = annees
        info.colonnes = colonnes
    End If
End Sub

' Année contenue dans un en-tête de la forme prefixe + 4 chiffres, sinon 0.
' "PROD_2010" avec le préfixe "PROD_" -> 2010 ; "PROD_TT_2010" avec "PROD_" -> 0.
Private Function LireAnnee(ByVal entete As String, ByVal prefixe As String) As Long
    Dim t As String, suffixe As String, annee As Long

    t = UCase$(Trim$(entete))
    If Left$(t, Len(prefixe)) <> prefixe Then Exit Function
    suffixe = Mid$(t, Len(prefixe) + 1)
    If Not suffixe Like "####" Then Exit Function    ' exactement 4 chiffres

    annee = CLng(suffixe)
    If annee >= ANNEE_MIN And annee <= ANNEE_MAX Then LireAnnee = annee
End Function

' Préfixe de la forme n° 1 à 4 (ordre de priorité)
Private Function PrefixeForme(ByVal forme As Long) As String
    PrefixeForme = Choose(forme, "PROD_", "PROD_TT_", "LAIT_", "PRODUCTION_")
End Function

' =========================================================================
' COPIE DES DONNÉES D'UN ONGLET (LIB_REG2 = REGION_VOULUE, vide ou 0)
' Retourne "" si OK, sinon un message d'avertissement.
' =========================================================================
Private Function CopierOnglet(ByVal wsSource As Worksheet, ByRef info As InfoOnglet, _
                              ByVal descriptif As String, ByVal unite As String, ByVal wsDest As Worksheet, _
                              ByRef ligneDest As Long, ByRef posAnnee() As Long, _
                              ByVal nbColDest As Long) As String

    Dim i As Long, r As Long, k As Long
    Dim DerniereLigne As Long, NbLignes As Long, nbRetenues As Long
    Dim retenues() As Long
    Dim donnees As Variant, sortie() As Variant

    DerniereLigne = wsSource.Cells(wsSource.Rows.Count, info.ColLib).End(xlUp).Row
    If DerniereLigne <= info.LigneEntetes Then
        CopierOnglet = "aucune ligne de données sous l'en-tête"
        Exit Function
    End If
    NbLignes = DerniereLigne - info.LigneEntetes

    ' Lecture en bloc (au moins 2 colonnes : LIB_SAA et LIB_REG2 -> tableau 2D)
    donnees = wsSource.Range(wsSource.Cells(info.LigneEntetes + 1, 1), _
                             wsSource.Cells(DerniereLigne, info.dernCol)).Value2

    ' Filtre : région retenue (voulue, vide ou 0) ET ligne utile (libellé + au moins une valeur)
    ReDim retenues(1 To NbLignes)
    For i = 1 To NbLignes
        If EstRegionRetenue(donnees(i, info.ColReg)) And LigneUtile(donnees, i, info) Then
            nbRetenues = nbRetenues + 1
            retenues(nbRetenues) = i
        End If
    Next i
    If nbRetenues = 0 Then
        CopierOnglet = "aucune ligne retenue (LIB_REG2 = '" & REGION_VOULUE & "', vide ou 0)"
        Exit Function
    End If

    ReDim sortie(1 To nbRetenues, 1 To nbColDest)
    For r = 1 To nbRetenues
        i = retenues(r)
        sortie(r, 1) = donnees(i, info.ColLib)
        For k = 1 To info.nbAnnees
            ' Année absente de cet onglet : la cellule reste vide (Empty), pas de ""
            sortie(r, posAnnee(info.annees(k)) + 1) = donnees(i, info.colonnes(k))
        Next k
        sortie(r, nbColDest - 1) = descriptif
        sortie(r, nbColDest) = unite
    Next r

    ' Écriture en bloc
    wsDest.Cells(ligneDest, 1).Resize(nbRetenues, nbColDest).Value2 = sortie
    ligneDest = ligneDest + nbRetenues
End Function

' =========================================================================
' UTILITAIRES
' =========================================================================
' Une ligne est utile si elle a un libellé LIB_SAA et au moins une valeur dans les
' colonnes d'années retenues. Écarte les lignes vides et les notes de bas d'onglet
' ("Source : ..."), que l'acceptation des régions vides ne filtre plus.
Private Function LigneUtile(ByRef donnees As Variant, ByVal i As Long, ByRef info As InfoOnglet) As Boolean
    Dim k As Long
    If Len(TexteValeur(donnees(i, info.ColLib))) = 0 Then Exit Function
    For k = 1 To info.nbAnnees
        If Len(TexteValeur(donnees(i, info.colonnes(k)))) > 0 Then
            LigneUtile = True
            Exit Function
        End If
    Next k
End Function

' Unité d'un onglet, en dur : PRA et PRV -> TEC, LAI -> hl, OEU -> millier d'oeufs, tous les autres -> Quintal.
Private Function UnitePourOnglet(ByVal nomOnglet As String) As String
    Select Case UCase$(Trim$(nomOnglet))
        Case "PRA", "PRV"
            UnitePourOnglet = UNITE_TEC
        Case "LAI"
            UnitePourOnglet = UNITE_LAIT
        Case "OEU"
            UnitePourOnglet = UNITE_OEUFS
        Case Else
            UnitePourOnglet = UNITE_DEFAUT
    End Select
End Function

' Ouvre la boîte de dialogue de sélection. Retourne le chemin complet choisi,
' ou "" si l'utilisateur annule.
Private Function ChoisirFichierSource() As String
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = TITRE_SELECTION
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Classeurs Excel", "*.xlsx;*.xlsm;*.xls"
        .InitialFileName = Environ$("USERPROFILE") & "\Downloads\"
        If .Show = -1 Then ChoisirFichierSource = .SelectedItems(1)
    End With
End Function

' Vrai si un classeur de ce chemin complet est déjà ouvert (insensible à la casse)
Private Function EstDejaOuvert(ByVal chemin As String) As Boolean
    Dim wb As Workbook
    For Each wb In Workbooks
        If StrComp(wb.FullName, chemin, vbTextCompare) = 0 Then
            EstDejaOuvert = True
            Exit Function
        End If
    Next wb
End Function

Private Function ObtenirOnglet(ByVal wb As Workbook, ByVal nom As String) As Worksheet
    On Error Resume Next
    Set ObtenirOnglet = wb.Worksheets(nom)   ' reste Nothing si l'onglet n'existe pas
    On Error GoTo 0
End Function

Private Function DerniereColonne(ByVal ws As Worksheet, ByVal ligne As Long) As Long
    DerniereColonne = ws.Cells(ligne, ws.Columns.Count).End(xlToLeft).Column
End Function

' Texte nettoyé d'une valeur : "" si vide ou en erreur (#N/A...), espaces
' insécables convertis en espaces normaux, bords nettoyés. Ne lève pas d'erreur.
Private Function TexteValeur(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    TexteValeur = Trim$(Replace(CStr(v), ChrW(160), " "))
End Function

Private Function TexteCellule(ByVal ws As Worksheet, ByVal ligne As Long, ByVal col As Long) As String
    TexteCellule = TexteValeur(ws.Cells(ligne, col).Value2)
End Function

' Vrai si LIB_REG2 est la région voulue (insensible à la casse), une cellule vide
' ou la valeur 0. Une cellule en erreur (#N/A...) est refusée.
Private Function EstRegionRetenue(ByVal v As Variant) As Boolean
    Dim t As String
    If IsError(v) Then Exit Function
    t = TexteValeur(v)
    EstRegionRetenue = (Len(t) = 0) Or (t = "0") Or (StrComp(t, REGION_VOULUE, vbTextCompare) = 0)
End Function

' N° de la 1re colonne dont l'en-tête vaut nom (insensible à la casse), sinon 0
Private Function TrouverColonne(ByVal ws As Worksheet, ByVal ligne As Long, _
                                ByVal dernCol As Long, ByVal nom As String) As Long
    Dim j As Long
    For j = 1 To dernCol
        If StrComp(TexteCellule(ws, ligne, j), nom, vbTextCompare) = 0 Then
            TrouverColonne = j
            Exit Function
        End If
    Next j
End Function

' =========================================================================
' TESTS UNITAIRES  (lancer LancerTestsSAA avec F5 ; résultat dans Ctrl+G)
' Un échec arrête l'exécution sur la ligne Debug.Assert fautive.
' =========================================================================
Public Sub LancerTestsSAA()
    Test_LireAnnee
    Test_TexteValeur_EtRegion
    Test_AnalyserOnglet
    Test_UnitePourOnglet
    Test_LigneUtile
    Test_EstDejaOuvert
    Debug.Print "SAA : tous les tests sont passes"
End Sub

Private Sub Test_LireAnnee()
    Debug.Assert LireAnnee("PROD_2010", "PROD_") = 2010
    Debug.Assert LireAnnee("  prod_2011 ", "PROD_") = 2011     ' casse et espaces
    Debug.Assert LireAnnee("PROD_TT_2012", "PROD_TT_") = 2012
    Debug.Assert LireAnnee("LAIT_2013", "LAIT_") = 2013
    Debug.Assert LireAnnee("PRODUCTION_2014", "PRODUCTION_") = 2014
    Debug.Assert LireAnnee("PRODUCTION_2014", "PROD_") = 0      ' PROD_ ne capte pas PRODUCTION_
    Debug.Assert LireAnnee("PROD_2014", "PRODUCTION_") = 0
    Debug.Assert LireAnnee("PROD_TT_2012", "PROD_") = 0         ' pas de confusion entre formes
    Debug.Assert LireAnnee("PROD_20X1", "PROD_") = 0
    Debug.Assert LireAnnee("PROD_20101", "PROD_") = 0           ' 5 chiffres
    Debug.Assert LireAnnee("PROD_0000", "PROD_") = 0            ' hors bornes
    Debug.Assert LireAnnee("PROD_", "PROD_") = 0
    Debug.Assert LireAnnee("LIB_SAA", "PROD_") = 0
End Sub

Private Sub Test_TexteValeur_EtRegion()
    Debug.Assert TexteValeur("  abc ") = "abc"
    Debug.Assert TexteValeur(ChrW(160) & "abc") = "abc"         ' espace insécable
    Debug.Assert TexteValeur(Empty) = ""
    Debug.Assert TexteValeur(CVErr(xlErrNA)) = ""
    Debug.Assert TexteValeur(12) = "12"

    Debug.Assert EstRegionRetenue("001 - FRANCE")
    Debug.Assert EstRegionRetenue("  001 - France ")
    Debug.Assert EstRegionRetenue("001" & ChrW(160) & "- FRANCE")
    Debug.Assert Not EstRegionRetenue("011 - ILE-DE-FRANCE")
    Debug.Assert Not EstRegionRetenue("1")
    Debug.Assert EstRegionRetenue("")                           ' région vide
    Debug.Assert EstRegionRetenue(Empty)
    Debug.Assert EstRegionRetenue(0)                            ' zéro numérique
    Debug.Assert EstRegionRetenue("0")                          ' zéro en texte
    Debug.Assert Not EstRegionRetenue(CVErr(xlErrNA))           ' erreur != vide
End Sub

Private Sub Test_UnitePourOnglet()
    Debug.Assert UnitePourOnglet("PRA") = UNITE_TEC
    Debug.Assert UnitePourOnglet("prv") = UNITE_TEC             ' casse
    Debug.Assert UnitePourOnglet(" LAI ") = UNITE_LAIT          ' espaces
    Debug.Assert UnitePourOnglet("OEU") = UNITE_OEUFS
    Debug.Assert UnitePourOnglet(" oeu ") = UNITE_OEUFS         ' casse et espaces
    Debug.Assert UnitePourOnglet("CER") = UNITE_DEFAUT
    Debug.Assert UnitePourOnglet("") = UNITE_DEFAUT
End Sub

Private Sub Test_LigneUtile()
    Dim info As InfoOnglet, d As Variant

    info.ColLib = 1
    info.nbAnnees = 2
    ReDim info.colonnes(1 To 2)
    info.colonnes(1) = 3
    info.colonnes(2) = 4

    ReDim d(1 To 4, 1 To 4)
    d(1, 1) = "Ble tendre": d(1, 3) = 100       ' libellé + une valeur -> utile
    d(2, 1) = "Source : Agreste"                ' note sans valeur -> écartée
    d(3, 3) = 50                                ' valeur sans libellé -> écartée
    d(4, 1) = "Orge": d(4, 4) = 0               ' 0 n'est pas une cellule vide -> utile

    Debug.Assert LigneUtile(d, 1, info)
    Debug.Assert Not LigneUtile(d, 2, info)
    Debug.Assert Not LigneUtile(d, 3, info)
    Debug.Assert LigneUtile(d, 4, info)
End Sub

Private Sub Test_EstDejaOuvert()
    Debug.Assert EstDejaOuvert(ThisWorkbook.FullName)                 ' ce classeur est ouvert
    Debug.Assert EstDejaOuvert(UCase$(ThisWorkbook.FullName))         ' casse ignorée
    Debug.Assert Not EstDejaOuvert("C:\inexistant\autre_fichier.xlsx")
End Sub

Private Sub Test_AnalyserOnglet()
    Dim info As InfoOnglet, msg As String

    ' PROD_ l'emporte sur PROD_TT_ et LAIT_, quel que soit l'ordre des colonnes
    msg = AnalyserEntetesTest(info, "LAIT_2020", "LIB_REG2", "PROD_TT_2021", "LIB_SAA", "PROD_2022")
    Debug.Assert msg = ""
    Debug.Assert info.LigneEntetes = 2
    Debug.Assert info.ColReg = 2
    Debug.Assert info.ColLib = 4
    Debug.Assert info.nbAnnees = 1
    Debug.Assert info.annees(1) = 2022
    Debug.Assert info.colonnes(1) = 5

    ' Pas de PROD_ : PROD_TT_ l'emporte sur LAIT_
    msg = AnalyserEntetesTest(info, "LIB_SAA", "LIB_REG2", "LAIT_2021", "PROD_TT_2020")
    Debug.Assert msg = ""
    Debug.Assert info.nbAnnees = 1
    Debug.Assert info.annees(1) = 2020

    ' Seulement LAIT_ : toutes les années sont retenues
    msg = AnalyserEntetesTest(info, "LIB_SAA", "LIB_REG2", "LAIT_2019", "LAIT_2020")
    Debug.Assert msg = ""
    Debug.Assert info.nbAnnees = 2

    ' Année en double : la première colonne gagne
    msg = AnalyserEntetesTest(info, "LIB_SAA", "LIB_REG2", "PROD_2011", "PROD_2010", "PROD_2011")
    Debug.Assert msg = ""
    Debug.Assert info.nbAnnees = 2
    Debug.Assert info.colonnes(1) = 3

    ' PRODUCTION_ en dernier recours : retenue seulement si aucune autre forme n'est présente
    msg = AnalyserEntetesTest(info, "LIB_SAA", "LIB_REG2", "PRODUCTION_2020", "PRODUCTION_2021")
    Debug.Assert msg = ""
    Debug.Assert info.nbAnnees = 2

    ' LAIT_ l'emporte sur PRODUCTION_
    msg = AnalyserEntetesTest(info, "LIB_SAA", "LIB_REG2", "PRODUCTION_2020", "LAIT_2021")
    Debug.Assert msg = ""
    Debug.Assert info.nbAnnees = 1
    Debug.Assert info.annees(1) = 2021

    ' Aucune des quatre formes : onglet refusé
    msg = AnalyserEntetesTest(info, "LIB_SAA", "LIB_REG2", "SURFACE_2020")
    Debug.Assert Len(msg) > 0

    ' LIB_REG2 absent : onglet refusé
    msg = AnalyserEntetesTest(info, "LIB_SAA", "PROD_2020")
    Debug.Assert Len(msg) > 0

    ' LIB_SAA absent : onglet refusé
    msg = AnalyserEntetesTest(info, "LIB_REG2", "PROD_2020")
    Debug.Assert Len(msg) > 0
End Sub

' Crée un classeur temporaire dont la ligne 2 contient les en-têtes donnés,
' l'analyse, puis le ferme (avant toute assertion, donc jamais laissé ouvert).
Private Function AnalyserEntetesTest(ByRef info As InfoOnglet, ParamArray entetes() As Variant) As String
    Dim wb As Workbook, j As Long

    Set wb = Workbooks.Add
    For j = LBound(entetes) To UBound(entetes)
        wb.Worksheets(1).Cells(2, j - LBound(entetes) + 1).Value = entetes(j)
    Next j
    AnalyserEntetesTest = AnalyserOnglet(wb.Worksheets(1), info)
    wb.Close SaveChanges:=False
End Function


