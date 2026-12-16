Attribute VB_Name = "ImportProduitsRNM"
Option Explicit
Option Private Module

' ============================================================
' Module : ImportProduitsRNM
' Objectif : extraire la liste des produits proposes par
'            https://rnm.franceagrimer.fr/prix?SAINOMPRODUIT
'            (tableau JavaScript "var produits = new Array(...)")
' ============================================================

Private Const URL_PRIX As String = "https://rnm.franceagrimer.fr/prix?SAINOMPRODUIT"
' Si les accents sont abimes (ex. "Clémentine"), essayer "iso-8859-1"
Private Const ENCODAGE_PAGE As String = "utf-8"

' Liste des produits du RNM (telechargement + extraction)
' Utilisee par le module ImportPrixRNM.
Public Function ObtenirListeProduits() As Collection
    Set ObtenirListeProduits = ExtraireProduits(TelechargerHtml(URL_PRIX))
End Function

' Extrait les noms de produits du bloc "var produits = new Array(...)"
' Fonction pure (sans reseau), donc facilement testable.
Public Function ExtraireProduits(ByVal html As String) As Collection
    Dim reBloc As Object, reNom As Object
    Dim blocs As Object, noms As Object, nom As Object
    Dim resultat As New Collection

    ' 1) Isoler le contenu entre les parentheses de new Array( ... )
    Set reBloc = CreateObject("VBScript.RegExp")
    reBloc.Pattern = "var\s+produits\s*=\s*new\s+Array\s*\(([\s\S]*?)\)\s*;"
    Set blocs = reBloc.Execute(html)
    If blocs.Count = 0 Then
        Err.Raise vbObjectError + 1, , "Tableau 'produits' introuvable dans la page."
    End If

    ' 2) Recuperer chaque chaine entre guillemets doubles
    Set reNom = CreateObject("VBScript.RegExp")
    reNom.Pattern = """([^""]+)"""
    reNom.Global = True
    Set noms = reNom.Execute(blocs(0).SubMatches(0))

    For Each nom In noms
        resultat.Add Trim$(nom.SubMatches(0))
    Next nom

    If resultat.Count = 0 Then
        Err.Raise vbObjectError + 2, , "Le tableau 'produits' est vide."
    End If
    Set ExtraireProduits = resultat
End Function

' Telecharge une page et la decode avec l'encodage voulu
Private Function TelechargerHtml(ByVal url As String) As String
    Dim http As Object, flux As Object

    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.SetTimeouts 5000, 5000, 15000, 30000
    http.Open "GET", url, False
    ' http.setProxy 1   ' a decommenter si le proxy systeme est requis
    http.send

    If http.Status <> 200 Then
        Err.Raise vbObjectError + 3, , "HTTP " & http.Status & " " & http.statusText
    End If

    ' Decodage explicite (responseText devine parfois mal l'encodage)
    Set flux = CreateObject("ADODB.Stream")
    flux.Type = 1                 ' adTypeBinary
    flux.Open
    flux.Write http.responseBody
    flux.Position = 0
    flux.Type = 2                 ' adTypeText
    flux.charset = ENCODAGE_PAGE
    TelechargerHtml = flux.ReadText
    flux.Close
End Function
