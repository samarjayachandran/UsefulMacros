Attribute VB_Name = "Orchestrateur"
Option Explicit

' ======================================================================
' Module : Orchestrateur
' Interface utilisateur du classeur :
'   - InstallerClasseur : crée les feuilles Accueil, Paramètres,
'     Correspondances, Prix manuels et Prix consolidés (à lancer une fois,
'     ou après une mise à jour du code : les réglages sont conservés)
'   - LancerImport      : bouton "Lancer l'import" de la feuille Accueil
'   - ConstruirePrix    : bouton "Construire les prix consolidés"
'   - ListerProduits    : bouton "Lister les produits par source"
'
' Installation (une seule fois, dans un classeur .xlsm) :
'   1) VBE (Alt+F11) > Fichier > Importer : tous les fichiers .bas
'   2) VBE > Outils > Références : cocher "Microsoft Scripting Runtime"
'      (requis par JsonConverter, utilisé pour Eurostat)
'   3) Alt+F8 > InstallerClasseur > Exécuter, puis enregistrer en .xlsm
'
' Ajouter une source : DefinitionSources, OrdreExecution, ExecuterSource.
' Excel pour Windows uniquement.
' ======================================================================

Private Const MODE_MAJ As String = "Mise à jour"
Private Const MODE_COMPLET As String = "Import complet"
Private Const LIGNE_TABLE As Long = 18        ' en-tête du tableau des sources (Accueil)

' Une entrée par source : clé, nom, données, feuilles, à préparer, lien, choix par défaut
Private Function DefinitionSources() As Variant
    DefinitionSources = Array( _
        Array("SAA", "Production (Agreste SAA)", _
              "Production agricole annuelle, France", F_PRODUCTION, _
              "Télécharger le fichier SAA (Excel, données régionales) via le lien, puis le choisir quand Excel le demande.", _
              "https://www.data.gouv.fr/datasets/agreste-statistique-agricole-annuelle-saa", "Oui"), _
        Array("AGB", "Empreinte carbone (AGRIBALYSE)", _
              "Changement climatique (kg CO2 eq/kg), produits agricoles conventionnels", F_EMPREINTE, _
              "Rien : téléchargement automatique (seulement si une nouvelle version existe).", _
              "https://doi.org/10.57745/XTENSJ", "Oui"), _
        Array("FAM", "Prix céréales (FranceAgriMer)", _
              "Céréales et oléoprotéagineux, " & ChrW(8364) & "/t, moyennes annuelles", F_FAM & ", " & F_FAM_BRUT, _
              "Rien : téléchargement automatique.", "", "Oui"), _
        Array("RNM", "Prix fruits et légumes (RNM)", _
              "Prix mensuels et annuels, stade Production ou Marché de producteurs", F_RNM & ", " & F_RNM_BILAN & ", " & F_RNM_PRODUITS, _
              "Rien, mais c'est long (une requête par produit et par année). « Non » = données RNM déjà présentes conservées et utilisées.", _
              "https://rnm.franceagrimer.fr/prix", "Oui"), _
        Array("FAO", "Prix FAOSTAT", _
              "Prix à la production (USD/t), France et territoires", F_FAO & ", " & F_FAO_CTRL, _
              "Un compte FAOSTAT gratuit : le créer via le lien, puis écrire l'identifiant dans Paramètres. Le mot de passe est demandé à chaque import.", _
              "https://www.fao.org/faostat/en/#developer-portal/sign-in", "Oui"), _
        Array("EUS", "Prix Eurostat", _
              "Prix de vente végétaux et animaux : France, sinon moyenne européenne", F_EUROSTAT, _
              "Rien : téléchargement automatique.", _
              "https://ec.europa.eu/eurostat/databrowser/view/apri_ap_crpouta/default/table", "Oui"))
End Function

' Ordre d'exécution : d'abord les sources qui demandent une action
' (fichier, mot de passe), pour que l'utilisateur puisse ensuite s'absenter.
Private Function OrdreExecution() As Variant
    OrdreExecution = Array("SAA", "FAO", "AGB", "FAM", "EUS", "RNM")
End Function

' ======================================================================
' BOUTONS
' ======================================================================

Public Sub LancerImport()
    Dim maj As Boolean, cles As Variant, c As Variant
    Dim choisies As New Collection, texte As String, bilan As String

    If TrouverFeuille(F_ACCUEIL) Is Nothing Then
        MsgBox "Feuille Accueil absente : lancez d'abord la macro InstallerClasseur (Alt+F8).", vbExclamation
        Exit Sub
    End If

    maj = (CStr(Param("p_Mode", MODE_MAJ)) <> MODE_COMPLET)
    cles = OrdreExecution()
    For Each c In cles
        If StrComp(CStr(Param("choix_" & c, "Non")), "Oui", vbTextCompare) = 0 Then choisies.Add CStr(c)
    Next c
    If choisies.Count = 0 Then
        MsgBox "Aucune source choisie : mettez « Oui » dans la colonne « Importer ? ».", vbExclamation
        Exit Sub
    End If

    ' Récapitulatif avant lancement
    texte = "Mode : " & IIf(maj, MODE_MAJ, MODE_COMPLET) & vbLf & vbLf & "Sources :" & vbLf
    For Each c In choisies
        texte = texte & "  - " & NomSource(CStr(c)) & vbLf
    Next c
    texte = texte & vbLf
    If EstChoisie(choisies, "SAA") Then texte = texte & "Excel vous demandera le fichier SAA téléchargé." & vbLf
    If EstChoisie(choisies, "FAO") Then texte = texte & "Votre mot de passe FAOSTAT vous sera demandé." & vbLf
    If EstChoisie(choisies, "RNM") And Not maj Then texte = texte & "Import complet RNM : cela peut prendre longtemps." & vbLf
    texte = texte & vbLf & "Lancer l'import ?"
    If MsgBox(texte, vbOKCancel + vbQuestion, "Import des données") <> vbOK Then Exit Sub

    On Error GoTo Echec
    Application.ScreenUpdating = False
    Application.Cursor = xlWait

    For Each c In choisies
        bilan = bilan & ExecuterSource(CStr(c), maj) & vbLf
    Next c

    If StrComp(CStr(Param("p_ConsoAuto", "Oui")), "Oui", vbTextCompare) = 0 Then
        bilan = bilan & vbLf & ExecuterConsolidation() & vbLf
    End If

    Application.Cursor = xlDefault
    Application.StatusBar = False
    Application.ScreenUpdating = True
    ThisWorkbook.Worksheets(F_ACCUEIL).Activate
    MsgBox bilan & vbLf & "Détail dans la colonne « Résultat » de la feuille Accueil.", vbInformation, "Import terminé"
    Exit Sub

Echec:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "Erreur inattendue : " & Err.Description & vbLf & vbLf & bilan, vbCritical
End Sub

Public Sub ConstruirePrix()
    Dim res As String
    If TrouverFeuille(F_CORRESP) Is Nothing Then
        MsgBox "Lancez d'abord la macro InstallerClasseur (Alt+F8).", vbExclamation
        Exit Sub
    End If
    Application.ScreenUpdating = False
    res = ExecuterConsolidation()
    Application.ScreenUpdating = True
    MsgBox res, vbInformation, "Prix consolidés"
End Sub

Public Sub ListerProduits()
    On Error GoTo Echec
    Application.ScreenUpdating = False
    ListerProduitsSources
    Application.ScreenUpdating = True
    ThisWorkbook.Worksheets(F_PRODUITS_SOURCES).Activate
    Exit Sub
Echec:
    Application.ScreenUpdating = True
    MsgBox "Erreur : " & Err.Description, vbCritical
End Sub

' ======================================================================
' EXÉCUTION
' ======================================================================

' Lance une source, note le résultat dans Accueil, renvoie une ligne de bilan.
' Une erreur n'arrête pas les autres sources.
Private Function ExecuterSource(ByVal cleSource As String, ByVal maj As Boolean) As String
    Dim res As String

    On Error GoTo Echec
    Application.StatusBar = "Import en cours : " & NomSource(cleSource) & "..."
    Select Case cleSource
        Case "SAA": res = ImporterProduction(maj)
        Case "AGB": res = ImporterEmpreinteCarbone(maj)
        Case "FAM": res = ImporterPrixFranceAgriMer(maj)
        Case "RNM": res = ImporterPrixRNM(maj)
        Case "FAO": res = ImporterPrixFaostat(maj)
        Case "EUS": res = ImporterPrixEurostat(maj)
    End Select
    Application.StatusBar = False

    If Left$(res, 6) = "Annulé" Then
        EcrireStatut cleSource, "Annulé", res
        ExecuterSource = NomSource(cleSource) & " : annulé"
    Else
        EcrireStatut cleSource, "OK", res
        ExecuterSource = NomSource(cleSource) & " : OK"
    End If
    Exit Function

Echec:
    res = Err.Description
    Application.StatusBar = False
    EcrireStatut cleSource, "ERREUR", res
    ExecuterSource = NomSource(cleSource) & " : ERREUR"
End Function

Private Function ExecuterConsolidation() As String
    On Error GoTo Echec
    Application.StatusBar = "Construction des prix consolidés..."
    ExecuterConsolidation = "Taux USD : " & MettreAJourTauxInsee() & vbLf & _
                            "Prix consolidés : " & ConstruirePrixConsolides()
    Application.StatusBar = False
    Exit Function
Echec:
    Application.StatusBar = False
    ExecuterConsolidation = "Prix consolidés : ERREUR - " & Err.Description
End Function

' Date et résultat dans les colonnes G et H de la ligne de la source
Private Sub EcrireStatut(ByVal cleSource As String, ByVal etat As String, ByVal texte As String)
    Dim rg As Range
    Set rg = PlageNommee("statut_" & cleSource)
    If rg Is Nothing Then Exit Sub
    rg.Value = Now
    rg.NumberFormat = "dd/mm/yyyy hh:mm"
    rg.Offset(0, 1).Value = etat & " : " & texte
    Select Case etat
        Case "OK": rg.Offset(0, 1).Font.Color = RGB(0, 110, 0)
        Case "ERREUR": rg.Offset(0, 1).Font.Color = RGB(192, 0, 0)
        Case Else: rg.Offset(0, 1).Font.Color = RGB(128, 128, 128)
    End Select
End Sub

Private Function NomSource(ByVal cleSource As String) As String
    Dim d As Variant
    For Each d In DefinitionSources()
        If d(0) = cleSource Then NomSource = d(1): Exit Function
    Next d
    NomSource = cleSource
End Function

Private Function EstChoisie(ByVal choisies As Collection, ByVal cleSource As String) As Boolean
    Dim c As Variant
    For Each c In choisies
        If c = cleSource Then EstChoisie = True: Exit Function
    Next c
End Function

' ======================================================================
' INSTALLATION DES FEUILLES
' ======================================================================

Public Sub InstallerClasseur()
    Application.ScreenUpdating = False
    ConstruireParametres
    ConstruireAccueil
    ConstruireCorrespondances
    ConstruirePrixManuels
    FeuilleCible F_CONSOLIDES
    OrdonnerFeuilles
    Application.ScreenUpdating = True
    ThisWorkbook.Worksheets(F_ACCUEIL).Activate
    MsgBox "Classeur prêt. Suivez le mode d'emploi de la feuille Accueil." & vbLf & _
           "Pensez à enregistrer au format .xlsm.", vbInformation
End Sub

' Accueil : reconstruite à chaque installation, en gardant les choix et statuts
Private Sub ConstruireAccueil()
    Dim ws As Worksheet, d As Variant, r As Long, i As Long
    Dim anciens As Object, mode As String, conso As String
    Dim anDebut As Variant, anFin As Variant
    Dim consignes As Variant

    ' Mémorise les réglages existants avant de tout effacer
    Set anciens = CreateObject("Scripting.Dictionary")
    For Each d In DefinitionSources()
        anciens("choix_" & d(0)) = Param("choix_" & d(0), d(6))
        anciens("statut_" & d(0)) = Param("statut_" & d(0), Empty)
        If Not PlageNommee("statut_" & d(0)) Is Nothing Then
            anciens("res_" & d(0)) = PlageNommee("statut_" & d(0)).Offset(0, 1).Value
        End If
    Next d
    mode = CStr(Param("p_Mode", MODE_MAJ))
    conso = CStr(Param("p_ConsoAuto", "Oui"))
    anDebut = Param("p_ConsoAnneeDebut", Empty)
    anFin = Param("p_ConsoAnneeFin", Empty)

    Set ws = FeuilleCible(F_ACCUEIL, True)
    ws.Buttons.Delete
    ws.Hyperlinks.Delete
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 11

    ws.Range("A1").Value = "Données agricoles France : production, empreinte carbone, prix"
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = "Chaque source alimente sa propre feuille ; la feuille « " & F_CONSOLIDES & _
                           " » regroupe les prix selon la hiérarchie des sources (feuille « " & F_PARAMETRES & " »)."
    ws.Range("A2").Font.Italic = True

    consignes = Array( _
        "Mode d'emploi", _
        "1. Si un bandeau jaune apparaît en haut d'Excel, cliquez sur « Activer le contenu » (sinon les boutons ne fonctionnent pas).", _
        "2. Dans le tableau ci-dessous, choisissez « Oui » ou « Non » pour chaque source (colonne « Importer ? »). « Non » : la source n'est pas rechargée, ses données déjà présentes restent utilisées pour les prix consolidés.", _
        "3. Choisissez le mode : « " & MODE_MAJ & " » (années récentes, plus rapide) ou « " & MODE_COMPLET & " » (tout l'historique).", _
        "4. Préparez ce qu'indique la colonne « À préparer » (fichier à télécharger, compte FAOSTAT).", _
        "5. Cliquez sur « Lancer l'import ». La progression s'affiche en bas à gauche d'Excel ; ne touchez pas au classeur pendant l'import.", _
        "6. Prix consolidés : remplissez une fois la feuille « " & F_CORRESP & " » (aide : bouton « Lister les produits par source »), " & _
            "ajoutez si besoin des prix dans « " & F_MANUELS & " », puis cliquez sur « Construire les prix consolidés ».", _
        "7. Enregistrez le classeur. En cas d'erreur, lisez la colonne « Résultat » puis relancez la source concernée.")
    For i = 0 To UBound(consignes)
        ws.Cells(4 + i, 1).Value = consignes(i)
    Next i
    ws.Range("A4").Font.Bold = True
    ws.Range("A4").Font.Size = 13

    ' Réglages
    ws.Range("A13").Value = "Mode"
    ws.Range("B13").Value = mode
    ws.Range("B13").Name = "p_Mode"
    ListeDeroulante ws.Range("B13"), "l_Mode"
    ws.Range("C13").Value = MODE_MAJ & " : seul le RNM (long) recharge uniquement les années récentes ; les autres sources, rapides, sont rechargées en entier."
    ws.Range("A14").Value = "Prix consolidés"
    ws.Range("B14").Value = conso
    ws.Range("B14").Name = "p_ConsoAuto"
    ListeDeroulante ws.Range("B14"), "l_OuiNon"
    ws.Range("C14").Value = "Oui : les prix consolidés sont recalculés à la fin de chaque import."
    ws.Range("A15").Value = "Prix consolidés : de"
    ws.Range("B15").Value = anDebut
    ws.Range("B15").Name = "p_ConsoAnneeDebut"
    ws.Range("A16").Value = "Prix consolidés : à"
    ws.Range("B16").Value = anFin
    ws.Range("B16").Name = "p_ConsoAnneeFin"
    ws.Range("C15").Value = "Années gardées dans « Prix consolidés » (vide = toutes). Après un changement, cliquer sur « Construire les prix consolidés »."
    ws.Range("A13:A16").Font.Bold = True
    StyleSaisie ws.Range("B13:B16")
    ws.Range("C13:C15").Font.Italic = True

    ' Tableau des sources
    r = LIGNE_TABLE
    ws.Cells(r, 1).Resize(1, 8).Value = Array("Source", "Données", "Feuille(s)", "À préparer", _
                                             "Lien", "Importer ?", "Dernier import", "Résultat")
    StyleEntete ws.Cells(r, 1).Resize(1, 8)
    For Each d In DefinitionSources()
        r = r + 1
        ws.Cells(r, 1).Value = d(1)
        ws.Cells(r, 2).Value = d(2)
        ws.Cells(r, 3).Value = d(3)
        ws.Cells(r, 4).Value = d(4)
        If Len(d(5)) > 0 Then ws.Hyperlinks.Add Anchor:=ws.Cells(r, 5), Address:=d(5), TextToDisplay:="Ouvrir"
        ws.Cells(r, 6).Value = anciens("choix_" & d(0))
        ws.Cells(r, 6).Name = "choix_" & d(0)
        ListeDeroulante ws.Cells(r, 6), "l_OuiNon"
        StyleSaisie ws.Cells(r, 6)
        ws.Cells(r, 7).Name = "statut_" & d(0)
        If Not IsEmpty(anciens("statut_" & d(0))) Then
            ws.Cells(r, 7).Value = anciens("statut_" & d(0))
            ws.Cells(r, 7).NumberFormat = "dd/mm/yyyy hh:mm"
            ws.Cells(r, 8).Value = anciens("res_" & d(0))
        End If
        ws.Cells(r, 1).Font.Bold = True
    Next d
    With ws.Range(ws.Cells(LIGNE_TABLE, 1), ws.Cells(r, 8))
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(191, 191, 191)
        .VerticalAlignment = xlTop
    End With

    ws.Columns("A").ColumnWidth = 30
    ws.Columns("B").ColumnWidth = 34
    ws.Columns("C").ColumnWidth = 26
    ws.Columns("D").ColumnWidth = 48
    ws.Columns("E").ColumnWidth = 9
    ws.Columns("F").ColumnWidth = 11
    ws.Columns("G").ColumnWidth = 16
    ws.Columns("H").ColumnWidth = 60
    ws.Range(ws.Cells(LIGNE_TABLE + 1, 2), ws.Cells(r, 4)).WrapText = True
    ws.Range(ws.Cells(LIGNE_TABLE + 1, 8), ws.Cells(r, 8)).WrapText = True
    ws.Range("F:F").HorizontalAlignment = xlCenter

    ' Boutons (sous le tableau)
    r = r + 2
    AjouterBouton ws, ws.Cells(r, 1), 150, "Lancer l'import", "LancerImport"
    AjouterBouton ws, ws.Cells(r, 2), 180, "Construire les prix consolidés", "ConstruirePrix"
    AjouterBouton ws, ws.Cells(r, 4), 200, "Lister les produits par source", "ListerProduits"
End Sub

' Paramètres : créés une seule fois ; les valeurs saisies ne sont jamais écrasées
' (un paramètre manquant est ajouté en bas de la liste).
Private Sub ConstruireParametres()
    Dim ws As Worksheet, r As Long, nouvelle As Boolean

    nouvelle = TrouverFeuille(F_PARAMETRES) Is Nothing
    Set ws = FeuilleCible(F_PARAMETRES)

    If nouvelle Then
        ws.Range("A1").Value = "Paramètres"
        ws.Range("A1").Font.Size = 16
        ws.Range("A1").Font.Bold = True
        ws.Range("A2").Value = "Modifiez seulement les cellules jaunes. Ne renommez pas les feuilles du classeur."
        ws.Range("A2").Font.Italic = True
        ws.Range("A4:C4").Value = Array("Paramètre", "Valeur", "Explication")
        StyleEntete ws.Range("A4:C4")
        ws.Columns("A").ColumnWidth = 38
        ws.Columns("B").ColumnWidth = 16
        ws.Columns("C").ColumnWidth = 70
    End If

    r = 5
    AjouterParam ws, r, "p_AnneeDebutRNM", "RNM : année de début", 2020, _
        "Import complet : première année demandée (données depuis 1995 ; chaque année ajoute une requête par produit)."
    AjouterParam ws, r, "p_NbAnneesMaj", "Mise à jour : nombre d'années", 2, _
        "Mode « " & MODE_MAJ & " » : nombre d'années récentes rechargées (2 = année en cours et précédente)."
    AjouterParam ws, r, "p_RnmMaxProduits", "RNM : nombre max de produits", 0, _
        "0 = tous les produits. Mettre par exemple 10 pour un essai rapide."
    AjouterParam ws, r, "p_AnneeDebutFAO", "FAOSTAT : année de début", 2010, ""
    AjouterParam ws, r, "p_FaoUtilisateur", "FAOSTAT : identifiant (e-mail)", "", _
        "Identifiant du compte FAOSTAT. Le mot de passe est demandé à chaque import et n'est jamais enregistré."
    AjouterParam ws, r, "p_AnneeDebutEurostat", "Eurostat : année de début", 2015, ""
    AjouterParam ws, r, "p_RnmMinSeries", "Consolidation : RNM, séries minimum", 2, _
        "Prix RNM retenu seulement s'il repose sur au moins N séries de prix (sinon jugé non représentatif). Valeur provisoire, à confirmer."
    AjouterParam ws, r, "p_RnmMinMois", "Consolidation : RNM, mois minimum", 1, _
        "Prix RNM retenu seulement s'il a des prix sur au moins N mois de l'année."
    AjouterParam ws, r, "p_FaoZone", "Consolidation : zone FAOSTAT", "France", _
        "Zone FAOSTAT utilisée pour les prix consolidés (valeur de la colonne « Zone »)."
    AjouterParam ws, r, "p_FacteurRNM", "Facteur par défaut : RNM", 1000, _
        "Multiplie le prix pour l'exprimer en " & ChrW(8364) & "/t (prix en " & ChrW(8364) & "/kg : 1000). Remplacé par le facteur de la feuille Correspondances s'il est rempli."
    AjouterParam ws, r, "p_FacteurFAM", "Facteur par défaut : FranceAgriMer", 1, "Déjà en " & ChrW(8364) & "/t."
    AjouterParam ws, r, "p_FacteurFAO", "Facteur par défaut : FAOSTAT", 1, _
        "USD/t : converti ensuite en euros avec le tableau des taux INSEE ci-dessous."
    AjouterParam ws, r, "p_FacteurEurostat", "Facteur par défaut : Eurostat", 10, _
        "Prix Eurostat en " & ChrW(8364) & " pour 100 kg : 10. À vérifier selon le produit."
    AjouterParam ws, r, "p_UniteCible", "Unité des prix consolidés", ChrW(8364) & "/t", _
        "Libellé seulement. Pour changer d'unité (ex. " & ChrW(8364) & "/kg), modifier aussi les facteurs ci-dessus et ceux de « " & F_CORRESP & " »."

    ' Les listes d'abord : la hiérarchie utilise la liste l_Sources
    If PlageNommee("l_Sources") Is Nothing Then ConstruireListes ws
    If PlageNommee("t_Hierarchie") Is Nothing Then ConstruireHierarchie ws, 22
    If PlageNommee("t_TauxUSD") Is Nothing Then ConstruireTaux ws, 22
End Sub

' Ajoute un paramètre en ligne r s'il n'existe pas encore (r avance d'une ligne)
Private Sub AjouterParam(ByVal ws As Worksheet, ByRef r As Long, ByVal nom As String, _
                        ByVal libelle As String, ByVal defaut As Variant, ByVal explication As String)
    Dim ligne As Long
    If PlageNommee(nom) Is Nothing Then
        ligne = r
        Do While Len(ws.Cells(ligne, 1).Value) > 0     ' première ligne libre
            ligne = ligne + 1
        Loop
        ws.Cells(ligne, 1).Value = libelle
        ws.Cells(ligne, 2).Value = defaut
        ws.Cells(ligne, 2).Name = nom
        ws.Cells(ligne, 3).Value = explication
        ws.Cells(ligne, 3).WrapText = True
        StyleSaisie ws.Cells(ligne, 2)
        ws.Cells(ligne, 2).HorizontalAlignment = xlLeft
    End If
    r = r + 1
End Sub

' Hiérarchie des sources par famille (d'après la note de priorité des sources)
Private Sub ConstruireHierarchie(ByVal ws As Worksheet, ByVal r As Long)
    Dim lignes As Variant, i As Long

    ws.Cells(r - 1, 1).Value = "Hiérarchie des sources pour les prix consolidés (rang 1 = prioritaire)"
    ws.Cells(r - 1, 1).Font.Bold = True
    ws.Cells(r, 1).Resize(1, 5).Value = Array("Famille", "Rang 1", "Rang 2", "Rang 3", "Rang 4")
    StyleEntete ws.Cells(r, 1).Resize(1, 5)

    lignes = Array( _
        Array("Élevage", "Manuel", "FranceAgriMer", "", ""), _
        Array("Céréales", "FranceAgriMer", "Manuel", "", ""), _
        Array("Fruits et légumes", "RNM", "FAOSTAT", "Eurostat", ""), _
        Array("Produits exotiques", "Manuel", "", "", ""), _
        Array("Autres", "Manuel", "", "", ""))
    For i = 0 To UBound(lignes)
        ws.Cells(r + 1 + i, 1).Resize(1, 5).Value = lignes(i)
    Next i
    ' 5 lignes libres pour de nouvelles familles
    ws.Range(ws.Cells(r + 1, 1), ws.Cells(r + 10, 5)).Name = "t_Hierarchie"
    ws.Range(ws.Cells(r + 1, 1), ws.Cells(r + 10, 1)).Name = "t_Familles"
    StyleSaisie ws.Range(ws.Cells(r + 1, 1), ws.Cells(r + 10, 5))
    ListeDeroulante ws.Range(ws.Cells(r + 1, 2), ws.Cells(r + 10, 5)), "l_Sources"

    ws.Cells(r + 12, 1).Value = "Sources possibles : RNM, FranceAgriMer, FAOSTAT, Eurostat, Manuel (feuille « " & F_MANUELS & " » : Idele, " & _
                                "barèmes fourrages des Chambres d'agriculture, Agreste-DAAF, presse, interprofessions...)."
    ws.Cells(r + 13, 1).Value = "Élevage : FranceAgriMer élevage n'est pas encore importé automatiquement ; saisir ces prix dans « " & F_MANUELS & " »."
    ws.Range(ws.Cells(r + 12, 1), ws.Cells(r + 13, 1)).Font.Italic = True
End Sub

' Taux de change USD -> EUR (moyenne annuelle), pour convertir FAOSTAT
Private Sub ConstruireTaux(ByVal ws As Worksheet, ByVal r As Long)
    Dim a As Long, n As Long
    ws.Cells(r - 1, 7).Value = "Taux de change USD (INSEE), pour FAOSTAT"
    ws.Cells(r - 1, 7).Font.Bold = True
    ws.Cells(r, 7).Resize(1, 4).Value = Array("Année", ChrW(8364) & " pour 1 USD", "Nb mois", "Origine")
    StyleEntete ws.Cells(r, 7).Resize(1, 4)
    n = 0
    For a = 2000 To Year(Date) + 5
        n = n + 1
        ws.Cells(r + n, 7).Value = a
    Next a
    ws.Range(ws.Cells(r + 1, 7), ws.Cells(r + n, 8)).Name = "t_TauxUSD"
    StyleSaisie ws.Range(ws.Cells(r + 1, 8), ws.Cells(r + n, 8))
    ws.Columns("G:J").ColumnWidth = 14
    ws.Cells(r + n + 1, 7).Value = "Rempli automatiquement (moyenne des cours mensuels INSEE, série 010002053) à chaque construction des prix consolidés. " & _
                                   "Une valeur saisie à la main est remplacée si l'INSEE a des données pour cette année. Vide = prix FAOSTAT non utilisé."
    ws.Cells(r + n + 1, 7).Font.Italic = True
End Sub

' Listes des menus déroulants (en cellules : indépendant de la langue d'Excel)
Private Sub ConstruireListes(ByVal ws As Worksheet)
    ws.Range("K4").Value = "Listes (ne pas modifier)"
    ws.Range("K4").Font.Bold = True
    ws.Range("K5:K6").Value = Application.Transpose(Array("Oui", "Non"))
    ws.Range("K5:K6").Name = "l_OuiNon"
    ws.Range("L5:L6").Value = Application.Transpose(Array(MODE_MAJ, MODE_COMPLET))
    ws.Range("L5:L6").Name = "l_Mode"
    ws.Range("M5:M9").Value = Application.Transpose(Array("RNM", "FranceAgriMer", "FAOSTAT", "Eurostat", "Manuel"))
    ws.Range("M5:M9").Name = "l_Sources"
    ws.Range("K4:M9").Font.Color = RGB(128, 128, 128)
End Sub

' Correspondances : une ligne par produit consolidé (créée une seule fois)
Private Sub ConstruireCorrespondances()
    Dim ws As Worksheet
    If Not TrouverFeuille(F_CORRESP) Is Nothing Then Exit Sub
    Set ws = FeuilleCible(F_CORRESP)

    ws.Range("A1").Value = "Correspondances des produits entre sources"
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = "Une ligne par produit du tableau consolidé. Pour chaque source, écrire le nom ou le code exact du produit " & _
                           "(voir « " & F_PRODUITS_SOURCES & " ») ; laisser vide si la source n'a pas ce produit. " & _
                           "Facteur = multiplicateur vers " & ChrW(8364) & "/t (vide = facteur par défaut de « " & F_PARAMETRES & " »)."
    ws.Range("A2").Font.Italic = True
    ws.Range("A4:L4").Value = Array("Produit", "Famille", "RNM : produit", "RNM : unité", "RNM : facteur", _
                                    "FranceAgriMer : produit", "FranceAgriMer : facteur", _
                                    "FAOSTAT : code produit", "FAOSTAT : facteur", _
                                    "Eurostat : code produit", "Eurostat : facteur", "Commentaire")
    StyleEntete ws.Range("A4:L4")
    ws.Range("A4:L4").WrapText = True
    ws.Range("H5:H2000").NumberFormat = "@"     ' codes : garder les zéros initiaux
    ws.Range("J5:J2000").NumberFormat = "@"
    ListeDeroulante ws.Range("B5:B2000"), "t_Familles"
    ws.Columns("A").ColumnWidth = 28
    ws.Columns("B").ColumnWidth = 18
    ws.Columns("C:L").ColumnWidth = 16
    ws.Columns("L").ColumnWidth = 40
    FigerEntete ws, 5
End Sub

' Prix manuels : sources sans import automatique (créée une seule fois)
Private Sub ConstruirePrixManuels()
    Dim ws As Worksheet
    If Not TrouverFeuille(F_MANUELS) Is Nothing Then Exit Sub
    Set ws = FeuilleCible(F_MANUELS)

    ws.Range("A1").Value = "Prix saisis à la main"
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = "Prix trouvés hors macros : Idele (bovins), barèmes fourrages des Chambres d'agriculture, Agreste-DAAF " & _
                           "(produits exotiques), interprofessions, presse... Le produit doit être écrit comme dans « " & F_CORRESP & " ». " & _
                           "Si plusieurs lignes existent pour un même produit et une même année, la première est retenue."
    ws.Range("A2").Font.Italic = True
    ws.Range("A4:H4").Value = Array("Produit", "Année", "Prix", "Unité", "Facteur vers " & ChrW(8364) & "/t", _
                                    "Source", "Lien ou référence", "Date de saisie")
    StyleEntete ws.Range("A4:H4")
    ws.Columns("A").ColumnWidth = 28
    ws.Columns("B:E").ColumnWidth = 12
    ws.Columns("F").ColumnWidth = 24
    ws.Columns("G").ColumnWidth = 50
    ws.Columns("H").ColumnWidth = 14
    FigerEntete ws, 5
End Sub

' Ordre : Accueil, Prix consolidés, Correspondances, Prix manuels, Paramètres, puis le reste
Private Sub OrdonnerFeuilles()
    Dim noms As Variant, i As Long, ws As Worksheet
    noms = Array(F_ACCUEIL, F_CONSOLIDES, F_CORRESP, F_MANUELS, F_PARAMETRES)
    For i = UBound(noms) To 0 Step -1
        Set ws = TrouverFeuille(CStr(noms(i)))
        If Not ws Is Nothing Then ws.Move Before:=ThisWorkbook.Sheets(1)
    Next i
End Sub

' ======================================================================
' MISE EN FORME
' ======================================================================

Private Sub StyleEntete(ByVal rg As Range)
    rg.Font.Bold = True
    rg.Font.Color = RGB(255, 255, 255)
    rg.Interior.Color = RGB(55, 86, 35)
End Sub

' Cellules à remplir par l'utilisateur : fond jaune clair
Private Sub StyleSaisie(ByVal rg As Range)
    rg.Interior.Color = RGB(255, 242, 204)
End Sub

' Menu déroulant à partir d'une plage nommée (ex. "l_OuiNon")
Private Sub ListeDeroulante(ByVal rg As Range, ByVal nomListe As String)
    rg.Validation.Delete
    rg.Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=" & nomListe
End Sub

Private Sub AjouterBouton(ByVal ws As Worksheet, ByVal cellule As Range, ByVal largeur As Double, _
                          ByVal texte As String, ByVal macro As String)
    Dim b As Object
    Set b = ws.Buttons.Add(cellule.Left, cellule.Top, largeur, 30)
    b.Caption = texte
    b.OnAction = macro
    b.Font.Bold = True
End Sub

' Fige les lignes au-dessus de ligne (en-têtes toujours visibles)
Private Sub FigerEntete(ByVal ws As Worksheet, ByVal ligne As Long)
    Dim actif As Object
    Set actif = ActiveSheet
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Cells(ligne, 1).Select
    ActiveWindow.FreezePanes = True
    ws.Range("A1").Select
    If Not actif Is Nothing Then actif.Activate
End Sub
