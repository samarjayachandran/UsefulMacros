Attribute VB_Name = "ImportEmpreinteCarbone"

Option Explicit
Option Private Module

'==============================================================
' Module : ImportEmpreinteCarbone (ex-ImportAPI)
' Import AGRIBALYSE - produits agricoles bruts conventionnels
' 1) Interroge Recherche Data Gouv (Dataverse) pour trouver le fichier
'    dont le nom contient "agriculture_conv"
' 2) Le telecharge si absent ou different (comparaison des tailles)
' 3) Cherche la feuille de donnees (celle qui contient tous les en-tetes
'    voulus) et importe les colonnes dans la feuille fournie (wsDest)
' Mise a jour et import complet : meme traitement (le fichier n'est
' retelecharge que si une nouvelle version est publiee).
' Les en-tetes sont sur deux lignes dans le fichier source : le libelle
' d'une colonne = ligne au-dessus + ligne d'en-tete
' (ex. "Changement climatique" + "kg CO2 eq/kg").
' Reseau : API Windows URLDownloadToFile (meme pile que le navigateur)
'==============================================================

' --- Configuration a adapter ---------------------------------
Private Const URL_DATASET As String = "https://entrepot.recherche.data.gouv.fr/api/datasets/:persistentId/?persistentId=doi:10.57745/XTENSJ"
Private Const URL_FICHIER As String = "https://entrepot.recherche.data.gouv.fr/api/access/datafile/"
Private Const MOTIF_NOM As String = "agriculture_conv"          ' identifie le bon fichier dans le depot
Private Const NOM_FICHIER As String = "AGRIBALYSE_agricole_conventionnel.xlsx"   ' nom local fixe
Private Const NB_LIGNES_RECHERCHE_ENTETE As Long = 30

#If VBA7 Then
    Private Declare PtrSafe Function URLDownloadToFileW Lib "urlmon" ( _
        ByVal pCaller As LongPtr, ByVal szURL As LongPtr, ByVal szFileName As LongPtr, _
        ByVal dwReserved As Long, ByVal lpfnCB As LongPtr) As Long
#Else
    Private Declare Function URLDownloadToFileW Lib "urlmon" ( _
        ByVal pCaller As Long, ByVal szURL As Long, ByVal szFileName As Long, _
        ByVal dwReserved As Long, ByVal lpfnCB As Long) As Long
#End If

' Debut des libelles de colonnes a extraire (insensible a la casse).
' Libelle = ligne du dessus + ligne d'en-tete. L'ordre ci-dessous est l'ordre
' des colonnes dans la feuille AGRIBALYSE. Le PREMIER element sert aussi a
' ignorer les lignes vides.
Private Function EntetesVoulus() As Variant
    EntetesVoulus = Array("Nom du produit", "LCI name", "Type de production", "Changement climatique kg")
End Function

'--------------------------------------------------------------
' Point d'entree
'--------------------------------------------------------------
' Renvoie le bilan de l'import ; leve une erreur en cas d'echec.
Public Function ImporterEmpreinteCarbone(ByVal majSeulement As Boolean) As String
    Dim wbSource As Workbook, wsSource As Worksheet, wsDest As Worksheet
    Dim donnees As Variant, resultat() As Variant, motsCles As Variant
    Dim colonnes() As Long
    Dim chemin As String, msgErreur As String, recap As String, avertissement As String
    Dim ligneEntete As Long, r As Long, i As Long, n As Long, nbCols As Long

    chemin = cheminLocal()

    ' Mise a jour automatique ; un echec n'est bloquant que s'il n'y a aucun fichier local
    On Error Resume Next
    MettreAJourFichierLocal
    If Err.Number <> 0 Then avertissement = Err.Description: Err.Clear
    On Error GoTo 0

    If Dir(chemin) = "" Then
        Err.Raise vbObjectError + 1, "EmpreinteCarbone", "Telechargement impossible et aucun fichier local : " & _
                  avertissement & " (fichier attendu : " & chemin & ")"
    End If

    Application.ScreenUpdating = False
    On Error GoTo Gestion

    ' Ouverture en lecture seule, sans mise a jour des liens
    Set wbSource = Workbooks.Open(chemin, UpdateLinks:=0, ReadOnly:=True)

    motsCles = EntetesVoulus()
    nbCols = UBound(motsCles) - LBound(motsCles) + 1
    ReDim colonnes(0 To nbCols - 1)

    ' Premiere feuille dont une ligne contient tous les en-tetes voulus
    Set wsSource = TrouverFeuilleDonnees(wbSource, motsCles, donnees, ligneEntete)
    If wsSource Is Nothing Then
        Err.Raise vbObjectError + 2, , "En-tetes introuvables (" & NB_LIGNES_RECHERCHE_ENTETE & _
            " premieres lignes de chaque feuille). Lancez ListerEntetes puis verifiez EntetesVoulus()."
    End If

    For i = 0 To nbCols - 1
        colonnes(i) = TrouverColonne(donnees, ligneEntete, CStr(motsCles(LBound(motsCles) + i)))
    Next i

    ' Extraction (on ignore les lignes sans valeur dans la 1re colonne retenue)
    ReDim resultat(1 To UBound(donnees, 1), 1 To nbCols)
    For r = ligneEntete + 1 To UBound(donnees, 1)
        If Normaliser(donnees(r, colonnes(0))) <> "" Then
            n = n + 1
            For i = 0 To nbCols - 1
                resultat(n, i + 1) = donnees(r, colonnes(i))
            Next i
        End If
    Next r
    If n = 0 Then Err.Raise vbObjectError + 3, , "Aucune ligne de donnees trouvee."

    Set wsDest = FeuilleCible(F_EMPREINTE, True)
    For i = 0 To nbCols - 1
        wsDest.Cells(1, i + 1).Value2 = Libelle(donnees, ligneEntete, colonnes(i))
    Next i
    wsDest.Range("A2").Resize(n, nbCols).Value2 = resultat
    wsDest.Rows(1).Font.Bold = True
    wsDest.Columns.AutoFit

    recap = n & " lignes (fichier " & NOM_FICHIER & ", feuille """ & wsSource.Name & """)."
    If avertissement <> "" Then
        recap = recap & vbLf & "Attention : ancien fichier local utilise, mise a jour impossible : " & avertissement
    End If

sortie:
    On Error Resume Next
    If Not wbSource Is Nothing Then wbSource.Close SaveChanges:=False
    Application.ScreenUpdating = True
    On Error GoTo 0
    If msgErreur <> "" Then Err.Raise vbObjectError + 2, "EmpreinteCarbone", msgErreur
    ImporterEmpreinteCarbone = recap
    Exit Function

Gestion:
    msgErreur = "Erreur " & (Err.Number And &HFFFF&) & " : " & Err.Description
    Resume sortie
End Function

'--------------------------------------------------------------
' Telechargement
'--------------------------------------------------------------
Private Sub MettreAJourFichierLocal()
    Dim json As String, idFichier As String, taille As Long
    Dim cible As String, tmpJson As String, tmpXlsx As String

    cible = cheminLocal()
    tmpJson = Environ$("TEMP") & "\agribalyse_meta.json"
    tmpXlsx = cible & ".tmp"

    ' Etape 1 : liste des fichiers du depot (parametre horaire = contourne le cache WinINet)
    Telecharger URL_DATASET & "&t=" & Format$(Now, "yyyymmddhhnnss"), tmpJson, "Etape 1/3 (liste des fichiers)"
    json = LireFichierBrut(tmpJson)
    Kill tmpJson

    ' Etape 2 : reperage du fichier conventionnel
    If Not ExtraireFichierConv(json, idFichier, taille) Then
        Err.Raise vbObjectError + 20, , "Etape 2/3 : aucun fichier '" & MOTIF_NOM & _
            "' dans la reponse. Debut de la reponse : " & Left$(json, 200)
    End If

    ' Deja a jour ? (meme taille que la derniere version publiee)
    If Dir(cible) <> "" Then
        If FileLen(cible) = taille Then Exit Sub
    End If

    ' Etape 3 : telechargement dans un .tmp puis remplacement (pas de fichier a moitie ecrit)
    Telecharger URL_FICHIER & idFichier, tmpXlsx, "Etape 3/3 (fichier " & idFichier & ")"
    If FileLen(tmpXlsx) <> taille Then
        Kill tmpXlsx
        Err.Raise vbObjectError + 21, , "Etape 3/3 : fichier tronque (taille recue differente de " & taille & " octets)."
    End If
    If Dir(cible) <> "" Then Kill cible
    Name tmpXlsx As cible
End Sub

' Telecharge url vers destination ; leve une erreur etiquetee avec le code retour
Private Sub Telecharger(ByVal url As String, ByVal destination As String, ByVal etape As String)
    Dim hr As Long
    If Dir(destination) <> "" Then Kill destination
    hr = URLDownloadToFileW(0, StrPtr(url), StrPtr(destination), 0, 0)
    If hr <> 0 Then
        Err.Raise vbObjectError + 10, , etape & " : echec reseau (code 0x" & Hex$(hr) & ")."
    End If
End Sub

' Dossier du classeur ; si c'est une URL (OneDrive/SharePoint) ou vide -> dossier temporaire
Private Function cheminLocal() As String
    Dim dossier As String
    dossier = ThisWorkbook.Path
    If dossier = "" Or LCase$(Left$(dossier, 4)) = "http" Then dossier = Environ$("TEMP")
    cheminLocal = dossier & "\" & NOM_FICHIER
End Function

' Lit un fichier en binaire (le JSON est utilise pour ses champs ASCII : pas besoin d'UTF-8)
Private Function LireFichierBrut(ByVal chemin As String) As String
    Dim f As Integer, octets() As Byte
    f = FreeFile
    Open chemin For Binary Access Read As #f
    If LOF(f) > 0 Then
        ReDim octets(0 To LOF(f) - 1)
        Get #f, , octets
        LireFichierBrut = StrConv(octets, vbUnicode)
    End If
    Close #f
End Function

' Extrait l'id (dataFile.id, PAS rootDataFileId) et la taille du fichier dont le nom contient MOTIF_NOM
Public Function ExtraireFichierConv(ByVal json As String, ByRef idFichier As String, _
                                    ByRef tailleOctets As Long) As Boolean
    Dim re As Object, m As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True
    re.Pattern = Replace("'dataFile'\s*:\s*\{\s*'id'\s*:\s*(\d+)[^}]*?'filename'\s*:\s*'[^']*" & _
                         MOTIF_NOM & "[^']*'[^}]*?'filesize'\s*:\s*(\d+)", "'", """")
    If Not re.Test(json) Then Exit Function
    Set m = re.Execute(json)(0)
    idFichier = CStr(m.SubMatches(0))   ' uniquement des chiffres : sur pour l'URL
    tailleOctets = CLng(m.SubMatches(1))
    ExtraireFichierConv = True
End Function

'--------------------------------------------------------------
' Diagnostic : liste les en-tetes (fenetre Execution, Ctrl+G)
'--------------------------------------------------------------
Public Sub ListerEntetes()
    Dim wb As Workbook, ws As Worksheet, v As Variant
    Dim r As Long, c As Long, ligne As String, DerniereLigne As Long, derniereCol As Long
    Set wb = Workbooks.Open(cheminLocal(), UpdateLinks:=0, ReadOnly:=True)
    For Each ws In wb.Worksheets
        Debug.Print "=== Feuille : " & ws.Name & " (" & ws.UsedRange.Address(False, False) & ")"
        v = ws.UsedRange.Value2
        If IsArray(v) Then
            DerniereLigne = UBound(v, 1): If DerniereLigne > 12 Then DerniereLigne = 12
            derniereCol = UBound(v, 2): If derniereCol > 25 Then derniereCol = 25
            For r = 1 To DerniereLigne
                ligne = ""
                For c = 1 To derniereCol
                    ' Cellules vides ignorees, texte tronque a 30 car.
                    If Normaliser(v(r, c)) <> "" Then ligne = ligne & Left$(Normaliser(v(r, c)), 30) & " | "
                Next c
                Debug.Print "L" & r & " : " & ligne
            Next r
        End If
    Next ws
    wb.Close SaveChanges:=False
End Sub

'--------------------------------------------------------------
' Fonctions utilitaires
'--------------------------------------------------------------

' Texte d'une cellule : sans retour a la ligne ni espaces parasites (cellule en erreur -> "")
Private Function texte(ByVal valeur As Variant) As String
    If IsError(valeur) Then Exit Function
    texte = Trim$(Replace(Replace(CStr(valeur), vbLf, " "), vbCr, " "))
End Function

Private Function Normaliser(ByVal valeur As Variant) As String
    Normaliser = LCase$(texte(valeur))
End Function

' Libelle d'une colonne = cellule de la ligne au-dessus + cellule de la ligne d'en-tete
' (ex. "Changement climatique" + "kg CO2 eq/kg"). Pour la 1re ligne : la cellule seule.
Private Function Libelle(ByRef donnees As Variant, ByVal ligne As Long, ByVal c As Long) As String
    Libelle = texte(donnees(ligne, c))
    If ligne > LBound(donnees, 1) Then
        Libelle = Trim$(texte(donnees(ligne - 1, c)) & " " & Libelle)
    End If
End Function

' Premiere colonne (depuis la gauche) dont le libelle COMMENCE par motCle ; 0 si absente
Private Function TrouverColonne(ByRef donnees As Variant, ByVal ligne As Long, _
                               ByVal motCle As String) As Long
    Dim c As Long, cible As String
    cible = Normaliser(motCle)
    For c = LBound(donnees, 2) To UBound(donnees, 2)
        If Left$(LCase$(Libelle(donnees, ligne, c)), Len(cible)) = cible Then
            TrouverColonne = c
            Exit Function
        End If
    Next c
End Function

' Premiere ligne dont les libelles contiennent TOUS les mots-cles ; 0 si absente
Private Function TrouverLigneEntete(ByRef donnees As Variant, ByRef motsCles As Variant) As Long
    Dim r As Long, i As Long, ok As Boolean, derniere As Long
    derniere = LBound(donnees, 1) + NB_LIGNES_RECHERCHE_ENTETE - 1
    If derniere > UBound(donnees, 1) Then derniere = UBound(donnees, 1)
    For r = LBound(donnees, 1) To derniere
        ok = True
        For i = LBound(motsCles) To UBound(motsCles)
            If TrouverColonne(donnees, r, CStr(motsCles(i))) = 0 Then ok = False: Exit For
        Next i
        If ok Then TrouverLigneEntete = r: Exit Function
    Next r
End Function

' Premiere feuille du classeur contenant une ligne d'en-tetes complete.
' Renvoie la feuille, ses donnees (UsedRange.Value2) et le numero de ligne d'en-tete.
Private Function TrouverFeuilleDonnees(ByVal wb As Workbook, ByRef motsCles As Variant, _
                                       ByRef donnees As Variant, ByRef ligneEntete As Long) As Worksheet
    Dim ws As Worksheet, v As Variant, l As Long
    For Each ws In wb.Worksheets
        v = ws.UsedRange.Value2
        If IsArray(v) Then
            l = TrouverLigneEntete(v, motsCles)
            If l > 0 Then
                Set TrouverFeuilleDonnees = ws
                donnees = v
                ligneEntete = l
                Exit Function
            End If
        End If
    Next ws
End Function

'--------------------------------------------------------------
' Tests unitaires (fonctions pures, sans reseau) : lancer LancerTests (F5)
'--------------------------------------------------------------
Public Sub LancerTestsEmpreinte()
    Test_TrouverColonne
    Test_TrouverColonne_DeuxLignes
    Test_ExtraireFichierConv
    Debug.Print "Empreinte carbone : tous les tests sont passes"
End Sub

Private Sub Test_TrouverColonne()
    Dim d(1 To 1, 1 To 3) As Variant
    d(1, 1) = "  Nom du proc" & ChrW(233) & "d" & ChrW(233) & vbLf & "(FR)"   ' retour a la ligne + espaces
    d(1, 2) = "TYPE"
    d(1, 3) = "Changement climatique (kg CO2 eq)"
    Debug.Assert TrouverColonne(d, 1, "Nom du proc") = 1
    Debug.Assert TrouverColonne(d, 1, "type") = 2
    Debug.Assert TrouverColonne(d, 1, "Changement climatique") = 3
    Debug.Assert TrouverColonne(d, 1, "Inexistant") = 0
End Sub

' En-tetes sur deux lignes : indicateur (ligne 1) + unite (ligne 2), comme dans le fichier reel
Private Sub Test_TrouverColonne_DeuxLignes()
    Dim d(1 To 2, 1 To 4) As Variant
    d(1, 2) = "Score unique EF3.1"
    d(1, 3) = "Changement climatique"
    d(1, 4) = "Changement climatique - emissions fossiles"
    d(2, 1) = "Nom du produit en francais"
    d(2, 2) = "mPt/kg"
    d(2, 3) = "kg CO2 eq/kg"
    d(2, 4) = "kg CO2 eq/kg"
    Debug.Assert TrouverColonne(d, 2, "Nom du produit") = 1
    Debug.Assert TrouverColonne(d, 2, "Changement climatique kg") = 3   ' pas la colonne 4 (sous-indicateur)
    Debug.Assert TrouverColonne(d, 1, "Nom du produit") = 0            ' ligne 1 : pas d'en-tete complet
End Sub

Private Sub Test_ExtraireFichierConv()
    Dim json As String, id As String, taille As Long
    json = Replace("{'files':[" & _
        "{'label':'bio','dataFile':{'id':576869,'filename':'AGB_agriculture_bio.xlsx','filesize':10,'checksum':{'type':'MD5'}}}," & _
        "{'label':'conv','dataFile':{'id':666339,'filename':'AGB_partie agriculture_conv_NOV25.xlsx'," & _
        "'filesize':2146830,'rootDataFileId':576868,'checksum':{'type':'MD5'}}}]}", "'", """")
    Debug.Assert ExtraireFichierConv(json, id, taille)
    Debug.Assert id = "666339"          ' l'id du fichier, pas rootDataFileId
    Debug.Assert taille = 2146830

    ' Aucun fichier correspondant -> False
    json = Replace("{'files':[{'dataFile':{'id':1,'filename':'autre.pdf','filesize':5}}]}", "'", """")
    Debug.Assert Not ExtraireFichierConv(json, id, taille)
End Sub


