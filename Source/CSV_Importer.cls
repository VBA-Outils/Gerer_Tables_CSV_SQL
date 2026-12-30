VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CSV_Importer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'
' https://github.com/VBA-Outils/Gerer-Tables-Parametrage
'
' Fonctions génériques VBA
'
' @license MIT (http://www.opensource.org/licenses/mit-license.php)
'' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '
'
' Copyright (c) 2026, Vincent ROSSET
' All rights reserved.
'
' Redistribution and use in source and binary forms, with or without
' modification, are permitted provided that the following conditions are met:
'     * Redistributions of source code must retain the above copyright
'       notice, this list of conditions and the following disclaimer.
'     * Redistributions in binary form must reproduce the above copyright
'       notice, this list of conditions and the following disclaimer in the
'       documentation and/or other materials provided with the distribution.
'     * Neither the name of the <organization> nor the
'       names of its contributors may be used to endorse or promote products
'       derived from this software without specific prior written permission.
'
' THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS "AS IS" AND
' ANY EXPRESS OR IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE IMPLIED
' WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE ARE
' DISCLAIMED. IN NO EVENT SHALL <COPYRIGHT HOLDER> BE LIABLE FOR ANY
' DIRECT, INDIRECT, INCIDENTAL, SPECIAL, EXEMPLARY, OR CONSEQUENTIAL DAMAGES
' (INCLUDING, BUT NOT LIMITED TO, PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES;
' LOSS OF USE, DATA, OR PROFITS; OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND
' ON ANY THEORY OF LIABILITY, WHETHER IN CONTRACT, STRICT LIABILITY, OR TORT
' (INCLUDING NEGligneCE OR OTHERWISE) ARISING IN ANY WAY OUT OF THE USE OF THIS
' SOFTWARE, EVEN IF ADVISED OF THE POSSIBILITY OF SUCH DAMAGE.
' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '

' +---------+------------+-----------------------------------------------------------------------------------------------+
' | Version | Date       | Description                                                                                   |
' +----------------------+-----------------------------------------------------------------------------------------------+
' |  1.00   | 02/12/2026 | Création de la version 1.00                                                                   |
' |  1.01   | 03/12/2026 | Message d'avertissement si aucune colonne n'est sélectionnée en raison de l'absence de        |
' |         |            | contrôles                                                                                     |
' |  1.02   | 16/12/2026 | Supprimer les indicateurs de texte présents dans les en-têtes lors de l'importation d'un      |
' |         |            | fichier CSV.                                                                                  |
' |  1.03   | 20/12/2026 | Ajout de la méthode d'importation dans le compte-rendu de la console                          |
' |  1.04   | 22/12/2026 | Correctif : dernière ligne du fichier CSV non importée avec OpenText car Resize incorrect.    |
' |         |            | Sécurisation partielle de l'importation : les données sont effacées après l'importation       |
' |         |            | complète du fichier CSV. Aucune sauvegarde n'est faite avant suppression des données.         |
' |         |            | Lecture par avance des enregistrements afin de gérer correctement les erreurs dans les        |
' |         |            | en-têtes, la fin de fichier, les fichiers vides.                                              |
' +---------+------------+-----------------------------------------------------------------------------------------------+
'
' +----------------------------------------------------------------------------------------------------------------------+
' | Module de classe : CSV_Importer                                                                                      |
' | Descritpion      : Importer un fichier CSV dans une table (tableau structuré)                                        |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+-------------------------+-----------------------------------------------------------+
' | Nom                            | Type                    | Description                                               |
' +--------------------------------+-------------------------+-----------------------------------------------------------+
' | NomClasseur                    | String                  | Nom du classeur Excel dans lequel sera importé les        |
' |                                |                         | données                                                   |
' | NomClasseurContratInterface    | String                  | Nom du classeur Excel dans lequel se trouve le contrat    |
' |                                |                         | d'interface                                               |
' | NomTable                       | String                  | Nom de la table à importer                                |
' | Encodage                       | CharsetEnum             | Encodage du fichier CSV                                   |
' | SeparateurLigne                | LineSeparatorsEnum      | Séparateur de lignes dans le fichier                      |
' | SeparateurCsv                  | SeparateurCsvEnum       | Séparateur du fichier CSV                                 |
' | SeparateurCsvAutre             | String                  | Autre séparateur CSV                                      |
' | EnteteFichierCSV               | EnteteFichierEnum       | En-tête du fichier CSV                                    |
' | SeparateurDecimales            | SeparateurDecimalesEnum | Séparateur des décimales (nombres)                        |
' | SeparDecimalesHorodatage       | SeparateurDecimalesEnum | Séparateur des décimales (horodatage)                     |
' | IndicateurTexte                | IndicateurTexteEnum     | Indicateur de texte : ' ou " ou aucun                     |
' | NomFichierCsv                  | String                  | Nom du fichier à importer                                 |
' | SupprimerEspacesInutilesGauche | Boolean                 | Suppression des espaces inutiles à gauche                 |
' | SupprimerEspacesInutilesDroite | Boolean                 | Suppression des espaces inutiles à droite                 |
' | Alias                          | String                  | Alias écrit à la place du nom de la table                 |
' +--------------------------------+-------------------------+-----------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | ImporterFichierCSV             | Importer un fichier CSV dans une feuille Excel avec Split                           |
' |                                | Lecture ligne à ligne du fichier CSV, avec découpage des colonnes par Split et sans |
' |                                | gestion des délimiteurs de texte                                                    |
' | OpenTextFile                   | Importer un fichier CSV dans une feuille Excel avec openText                        |
' |                                | Ouverture du fichier CSV avec OpenText qui va parser les lignes en fonction des     |
' |                                | paramètres (délimiteurs, format des colonnes, etc)                                  |
' +--------------------------------+-------------------------------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -530   | Le classeur dont le nom est & NomClasseur & n'est pas ouvert.                                               |
' | -531   | Le classeur dont le nom est & NomClasseur & n'est pas ouvert.                                               |
' | -532   | Le nom du fichier à importer n'est pas renseigné.                                                           |
' | -534   | Le nom du classeur où importer le fichier n'est pas renseigné.                                              |
' | -535   | Le nom du classeur qui contient le contrat d'interface n'est pas renseigné.                                 |
' | -536   | Le séparateur des données CSV n'est pas renseigné.                                                          |
' | -537   | L'encodage du fichier n'est pas renseigné.                                                                  |
' | -538   | Le type d'en-tête n'est pas renseigné.                                                                      |
' | -539   | Le nom de la table & sEnrNomTable & à importer dans le fichier & CSV_Caracteristiques.NomFichierCsv &       |
' |        | ne correspond pas à & CSV_Caracteristiques.NomTable                                                         |
' | -540   | Le fichier CSV ne contient pas le même nombre de colonnes que le contrat d'interface.                       |
' | -541   | La Colonne & aNomCol(IcCol) & n'existe pas dans le contrat d'interface.                                     |
' | -543   | Le fichier CSV est vide : & CSV_Caracteristiques.NomFichierCsv                                              |
' | -544   | Le fichier CSV ne contient pas la liste des colonnes.                                                       |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

' Caractéristiques d'un fichier CSV
Private CSV_Caracteristiques As CSV_Caracteristiques

' Classeur qui contient la table à mettre à jour
Private pWbClasseur As Workbook
Private pWbClasseurCI As Workbook

' Tableau structuré qui contient la table
Private tsTable As New TS_Tableau
' Contrat d'interface de la structure du fichier CSV
Private pContratInterfaceCSV As New CSV_Contrat_Interface
' Première exécution de l'importation => afficher une seule fois les caractéristiques du fichier
Private pPremiereExecImport As Boolean
' Compte-rendu de l'exportation
Private pCompteRendu As CompteRendu
' Vérification de la liste des colonnes
Public VerificationListeColonnes As Boolean

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomClasseur
' Rôle      : Nom du classeur Excel dans lequel sera importé le fichier CSV
' Paramètre : NomClasseur (string)
' Erreurs   : -530 Classeur non ouvert
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomClasseur(NomClasseur As String)
    
    Dim bClasseurExiste As Boolean, wbClasseur As Workbook
        
    For Each wbClasseur In Workbooks
        If StrComp(wbClasseur.Name, NomClasseur) = 0 Then
            CSV_Caracteristiques.NomClasseur = NomClasseur
            Set pWbClasseur = wbClasseur
            ' Par défaut, les 2 classeurs sont identiques (sauf pour l'importation dans un autre classeur)
            CSV_Caracteristiques.NomClasseurContratInterface = NomClasseur
            Set pWbClasseurCI = wbClasseur
            bClasseurExiste = True
            Exit For
        End If
    Next wbClasseur
    If Not bClasseurExiste Then
        Err.Raise -530, "CSV_Importer.NomClasseur", "Le classeur dont le nom est """ & NomClasseur & """ n'est pas ouvert."
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomClasseurContratInterface
' Rôle      : Nom du classeur Excel dans lequel se trouve le contrat d'interface
' Paramètre : NomClasseur (string)
' Erreurs   : -531 Classeur non ouvert
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomClasseurContratInterface(NomClasseur As String)
    
    Dim bClasseurExiste As Boolean, wbClasseur As Workbook
        
    For Each wbClasseur In Workbooks
        If StrComp(wbClasseur.Name, NomClasseur) = 0 Then
            CSV_Caracteristiques.NomClasseurContratInterface = NomClasseur
            Set pWbClasseurCI = wbClasseur
            bClasseurExiste = True
            Exit For
        End If
    Next wbClasseur
    If Not bClasseurExiste Then
        Err.Raise -531, "CSV_Importer.NomClasseur", "Le classeur dont le nom est """ & NomClasseur & """ n'est pas ouvert."
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomTable
' Rôle      : Charge le contrat d'interface de la table à importer dans un dictionnaire
' Paramètre : NomTable (string)
' Erreurs   : -250 Classeur non défini
'             -251 Nom de table non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomTable(NomTable As String)

    CSV_Caracteristiques.NomTable = NomTable
    Call ChargerTable(CSV_Caracteristiques.NomTable)
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Alias
' Rôle      : Définit un alias pour le nom de la table qui sera écrit dans le fichier CSV
' Paramètre : Alias (string)
'-------------------------------------------------------------------------------------------------------------------------
Property Let Alias(Alias As String)

    CSV_Caracteristiques.Alias = Trim$(Alias)
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : CommencePar
' Rôle      : Nom générique des tables à importer
' Paramètre : CommencePar (string)
' Erreurs   : -252 Classeur non défini
'-------------------------------------------------------------------------------------------------------------------------
Property Let CommencePar(CommencePar As String)

    CSV_Caracteristiques.CommencePar = LCase$(CommencePar)
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : InitaliseNomTable
' Rôle      : Réinitialise le nom de la table lors d'un chargement de masse de fichiers CSV
'             Le nom de la table est uniquement présent dans le fichier CSV, le contrat d'interface sera initialisé lors de la lecture du nom de la table dans le fichier
'-------------------------------------------------------------------------------------------------------------------------
Public Sub InitaliserNomTable()

    CSV_Caracteristiques.InitialiserNomTable

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ChargerTable
' Rôle      : Charge le contrat d'interface dans un dictionnaire
' Paramètre : NomTable (string)
' Erreurs   : -250 Classeur non défini
'             -251 Nom de table non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Private Sub ChargerTable(NomTable As String)

    Dim wsFeuille As Worksheet, bTableExiste As Boolean

    CSV_Caracteristiques.NomTable = NomTable
    ' Rechercher le tableau structuré qui contient la table
    tsTable.Init CSV_Caracteristiques.NomTable, "", pWbClasseur
    
    ' Charger le contrat d'interface
    With pContratInterfaceCSV
        .Classeur = pWbClasseurCI
        .NomTableauStructureCI = TS_CTR_INTERFACE_NOM
        .NomTable = CSV_Caracteristiques.NomTable
    End With

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : EncodageAdodb
' Rôle      : Encodage du fichier CSV
' Paramètre : Encodage (CharsetEnum)
' Erreurs   : -253 encodage invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let EncodageAdodb(Encodage As CharsetEnum)

    CSV_Caracteristiques.EncodageAdodb = Encodage

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurLigne
' Rôle      : Séparateur de lignes dans le fichier CSV
' Paramètre : SeparateurLigne (LineSeparatorsEnum)
' Erreurs   : -254 séparateur de ligne invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparateurLigne(SeparateurLigne As LineSeparatorsEnum)

    CSV_Caracteristiques.SeparateurLigne = SeparateurLigne

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurCsv
' Rôle      : Séparateur du fichier CSV
' Paramètre : SeparateurCsv (SeparateurCsvEnum)
' Erreurs   : -255 séparateur CSV invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparateurCSV(SeparateurCSV As SeparateurCsvEnum)

    CSV_Caracteristiques.SeparateurCSV = SeparateurCSV
    pContratInterfaceCSV.SeparateurCSV = SeparateurCSV

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurCsvAutre
' Rôle      : Autre séparateur du fichier CSV
' Paramètre : SeparateurCsvAutre (String)
' Erreurs   : -256 autre séparateur CSV non renseigné
'             -257 le type de séparateur CSV n'est pas "Autre"
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparateurCsvAutre(SeparateurCsvAutre As String)

    CSV_Caracteristiques.SeparateurCsvAutre = SeparateurCsvAutre
    pContratInterfaceCSV.SeparateurCsvAutre = SeparateurCsvAutre
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : EnteteFichierCSV
' Rôle      : En-tête du fichier CSV
' Paramètre : Entete (EnteteFichierEnum)
' Erreurs   : -258 en-tête invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let EnteteFichierCSV(EnteteFichierCSV As EnteteFichierEnum)

    CSV_Caracteristiques.EnteteFichierCSV = EnteteFichierCSV
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurDecimales
' Rôle      : Séparateur des décimales des nombres
' Paramètre : SeparateurDecimales (SeparateurDecimalesEnum)
' Erreurs   : -259 séparateur de décimales invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparateurDecimales(SeparateurDecimales As SeparateurDecimalesEnum)

    pContratInterfaceCSV.SeparateurDecimales = SeparateurDecimales
    CSV_Caracteristiques.SeparateurDecimales = SeparateurDecimales
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparDecimalesHorodatage
' Rôle      : Séparateur des décimales des horodatages
' Paramètre : SeparateurDecimales (SeparateurDecimalesEnum)
' Erreurs   : -260 séparateur de décimales invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparDecimalesHorodatage(SeparDecimalesHorodatage As SeparateurDecimalesEnum)

    pContratInterfaceCSV.SeparDecimalesHorodatage = SeparDecimalesHorodatage

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : IndicateurTexte
' Rôle      : Indicateur de texte CSV (délimiteur)
' Paramètre : IndicateurTexte (IndicateurTexteEnum)
' Erreurs   : -261 indicateur de texte invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let IndicateurTexte(IndicateurTexte As IndicateurTexteEnum)

    CSV_Caracteristiques.IndicateurTexte = IndicateurTexte
    pContratInterfaceCSV.IndicateurTexte = IndicateurTexte

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomFichierCsv
' Rôle      : Nom du fichier à importer
' Paramètre : NomFichierCsv (string)
' Erreurs   : -262 nom du fichier non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomFichierCsv(NomFichierCsv As String)
    
    CSV_Caracteristiques.NomFichierCsvImport = NomFichierCsv
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SupprimerEspacesInutilesGauche
' Rôle      : Suppression des espaces inutiles à gauche
' Paramètre : SupprimerEspacesInutilesGauche (Boolean)
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Property Let SupprimerEspacesInutilesGauche(SupprimerEspacesInutilesGauche As Boolean)

    pContratInterfaceCSV.SupprimerEspacesInutilesGauche = SupprimerEspacesInutilesGauche

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SupprimerEspacesInutilesDroite
' Rôle      : Suppression des espaces inutiles à droite
' Paramètre : SupprimerEspacesInutilesDroite(Boolean)
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Property Let SupprimerEspacesInutilesDroite(SupprimerEspacesInutilesDroite As Boolean)

    pContratInterfaceCSV.SupprimerEspacesInutilesDroite = SupprimerEspacesInutilesDroite

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : GenererCompteRendu
' Rôle      : Active la génération d'un compte-rendu de la comparaison
' Paramètre : GenererCompteRendu (Boolean)
'-------------------------------------------------------------------------------------------------------------------------
Property Let GenererCompteRendu(GenererCompteRendu As Boolean)

    CSV_Caracteristiques.GenererCompteRendu = GenererCompteRendu
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ImporterFichierCSV
' Rôle      : Importer un fichier CSV dans un tableau structuré
' Propriétés obligatoires :
'   - NomClasseur
'   - NomTable
'   - Encodage
'   - SeparateurLigne
'   - SeparateurCsvStr
'   - EnteteFichierCSV
'   - NomFichierCsv
' Paramètre : N/A
' Résultat  : fichier CSV créé avec le contenu de la table
' Erreurs   : -532 nom du fichier non renseigné
'             -534 nom du classeur d'importation non renseigné
'             -535 nom du classeur avec le CI non renseigné
'             -539 nom de la table différent entre le classeur et le fichier CSV
'             -540 nbre de colonnes différent entre le fichier et le CI
'             -541 colonne non trouvée dans le CI
'             -536 Le séparateur des données CSV n'est pas renseigné
'             -537 L'encodage du fichier n'est pas renseigné
'             -538 Le type d'en-tête n'est pas renseigné
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ImporterFichierCSV()
    
    ' Déclaration d'un nouveau fichier et des enregistrements
    Dim FichierAdodb As ADODB, sEnrNomTable As String, sEnregLu As String, sEnrColonnes As String, sEncodage As String, sSeparateurLigne As String, sEntete As String
    ' Donnée à importer et son format dans Excel
    Dim vDataExcel As Variant, sNumberFormatLocal As String, lAlignementHoriz As Long, sDescriptionErreur As String, bErreurTrouvee As Boolean
    ' Découpage du nom des colonnes à partir de l'enregistrement lu
    Dim aNomCol() As String, IcCol As Long, IcDernCol As Long, bColonneExiste() As Boolean
    ' Découpage des données d'un enregistrement au format CSV
    Dim aDataCsv() As String, IcCsv As Long, IcDernCsv As Long
    ' Ligne d'un tableau structuré
    Dim xlRow As TS_Ligne
    ' Suivi de l'avancement du traitement
    Dim LngTotaleFichier As Double, iProgression As Integer, iProgressionPrec As Integer
    ' Liste des colonnes dans le contrat d'interface
    Dim ListeColonnes As Collection
    Dim iNbCol As Long
    ' Feuille temporaire de travail
    Dim wsFeuilleTemp As Worksheet, tsTableTemp As TS_Tableau
    Dim bDisplayAlerts As Boolean
    
    ' Vérifier que les paramètres obligatoires sont renseignés
    Select Case True
        Case CSV_Caracteristiques.NomFichierCsv = ""
            Err.Raise -532, "CSV_Importer.ImporterFichierCSV", "Le nom du fichier à importer n'est pas renseigné."
        Case CSV_Caracteristiques.NomClasseur = ""
            Err.Raise -534, "CSV_Importer.ImporterFichierCSV", "Le nom du classeur où importer le fichier n'est pas renseigné."
        Case CSV_Caracteristiques.NomClasseurContratInterface = ""
            Err.Raise -535, "CSV_Importer.ImporterFichierCSV", "Le nom du classeur qui contient le contrat d'interface n'est pas renseigné."
        Case CSV_Caracteristiques.SeparateurCsvStr = ""
            Err.Raise -536, "CSV_Importer.ImporterFichierCSV", "Le séparateur des données CSV n'est pas renseigné."
        Case CSV_Caracteristiques.EncodageAdodb = 0
            Err.Raise -537, "CSV_Importer.ImporterFichierCSV", "L'encodage du fichier n'est pas renseigné."
        Case CSV_Caracteristiques.EnteteFichierCSV = 0
            Err.Raise -538, "CSV_Importer.ImporterFichierCSV", "Le type d'en-tête n'est pas renseigné."
    End Select
    
    ' Afficher les caractéristiques attendues du fichier
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Ouverture du fichier """ & CSV_Caracteristiques.NomFichierCsv & """.")
    If Not pPremiereExecImport Then
        pPremiereExecImport = True
        sEncodage = ConvertirEncodage(CSV_Caracteristiques.EncodageAdodb)
        sSeparateurLigne = ConvertirSeparateurLigne(CSV_Caracteristiques.SeparateurLigne)
        sEntete = ConvertirEnteteCSV(CSV_Caracteristiques.EnteteFichierCSV)
        Formulaire.AfficherTexte ("+-----------------------------------------------------------------------------------------------+")
        Formulaire.AfficherTexte ("| Encodage du fichier             : " & sEncodage & Application.WorksheetFunction.Rept(" ", 60 - Len(sEncodage)) & "|")
        Formulaire.AfficherTexte ("| Séparateur de lignes du fichier : " & sSeparateurLigne & Application.WorksheetFunction.Rept(" ", 60 - Len(sSeparateurLigne)) & "|")
        Formulaire.AfficherTexte ("| En-tête du fichier CSV          : " & sEntete & Application.WorksheetFunction.Rept(" ", 60 - Len(sEntete)) & "|")
        Formulaire.AfficherTexte ("| Méthode d'importation           : Fonction VBA Split                                          |")
        Formulaire.AfficherTexte ("+-----------------------------------------------------------------------------------------------+")
        Formulaire.AfficherTexte ("| Si l'importation des données est erratique, vérifier l'encodage, les séparateurs de ligne du  |")
        Formulaire.AfficherTexte ("| fichier, le type d'en-tête défini dans les Préférences.                                       |")
        Formulaire.AfficherTexte ("+-----------------------------------------------------------------------------------------------+")
    End If
    
    ' Ouvrir le fichier CSV à importer
    Set FichierAdodb = New ADODB
    With FichierAdodb
        .NomFichier = CSV_Caracteristiques.NomFichierCsv
        .TypeFichier = AD_STREAM_TYPE_TEXT
        .Encodage = CSV_Caracteristiques.EncodageAdodb
        .ModeAcces = AD_CONNECT_MODE_READ
        .SeparateurLigne = CSV_Caracteristiques.SeparateurLigne
        .Ouvrir
        ' Récupérer la longueur du fichier pour afficher l'avancement du traitement
        LngTotaleFichier = .LongueurFichier
        sEnregLu = .LireEnregistrement
    End With
    
    ' Créer le classeur de rapport s'il n'existe pas déjà
    If CSV_Caracteristiques.GenererCompteRendu Then
        If pCompteRendu Is Nothing Then
            Set pCompteRendu = New CompteRendu
            pCompteRendu.CompteRenduType = CR_TYPE_IMPORTATION
            pCompteRendu.CreerCompteRenduImportation
        End If
    End If
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Importer le fichier """ & CSV_Caracteristiques.NomFichierCsv & """ dans le classeur """ & CSV_Caracteristiques.NomClasseur & """" & _
        IIf(CSV_Caracteristiques.NomTable = "", ".", " et la table """ & CSV_Caracteristiques.NomTable & """."))
    
    ' Lecture du nom de la table dans la première ligne du fichier ?
    If CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_NOM_TABLE Or CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES Then
        ' Si le séparateur CSV est présent alors on le supprime afin de pouvoir comparer les noms de table
        sEnrNomTable = Replace$(Replace$(Replace$(LCase$(Trim$(sEnregLu)), CSV_Caracteristiques.SeparateurCsvStr, ""), vbTab, ""), CSV_Caracteristiques.IndicateurTexteStr, "")
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Nom de la table dans l'en-tête du fichier : """ & sEnrNomTable & """")
        If CSV_Caracteristiques.NomTable = "" And (CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES Or CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_NOM_TABLE) Then
            ' Vérifie le filtre sur le nom de la table
            If sEnrNomTable Like CSV_Caracteristiques.CommencePar & "*" And CSV_Caracteristiques.CommencePar <> "" Then
                ' Récupérer le nom de la table dans le fichier (si importation de masse)
                Call ChargerTable(sEnrNomTable)
            Else
                ' Nom de table ignoré, fin du traitement
                FichierAdodb.Fermer
                If CSV_Caracteristiques.GenererCompteRendu Then
                    pCompteRendu.AjouterLigne
                    pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_TABLE, Valeur:=Left$(sEnrNomTable, 64)
                    pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:=" Table non importée car ne commence pas par """ & CSV_Caracteristiques.CommencePar & """."
                    ' Ajuster le contenu du tableau structuré (l'ajustement ne sera pas fait en fin d'importation car le traitement se termine ici)
                    pCompteRendu.AutoFit
                End If
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Fichier non importé car le nom de la table """ & sEnrNomTable & """ ne commence pas par """ & CSV_Caracteristiques.CommencePar & """.")
                Set FichierAdodb = Nothing
                Set ListeColonnes = Nothing
                Exit Sub
            End If
        Else
            If StrComp(sEnrNomTable, CSV_Caracteristiques.NomTable) <> 0 And _
               StrComp(sEnrNomTable, CSV_Caracteristiques.Alias) <> 0 Or _
               sEnrNomTable = "" Then
                If CSV_Caracteristiques.GenererCompteRendu Then
                    pCompteRendu.AjouterLigne
                    pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                    pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:="Le nom de la table """ & Left$(sEnrNomTable, 64) & """ à importer dans le fichier " & CSV_Caracteristiques.NomFichierCsv & " ne correspond pas à """ & CSV_Caracteristiques.NomTable & """."
                    ' Ajuster le contenu du tableau structuré (l'ajustement ne sera pas fait en fin d'importation car le traitement se termine ici)
                    pCompteRendu.AutoFit
                End If
                Err.Raise -539, "CSV_Importer.ImporterFichierCSV", "Le nom de la table """ & Left$(sEnrNomTable, 64) & """ à importer dans le fichier " & CSV_Caracteristiques.NomFichierCsv & " ne correspond pas à """ & CSV_Caracteristiques.NomTable & """."
            End If
        End If
        sEnregLu = FichierAdodb.LireEnregistrement
    End If
    
    ' Lecture du nom des colonnes dans la 2ème ligne du fichier
    If CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_LISTE_COLONNES Or CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES Then
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Comparer le nom des colonnes dans l'en-tête du fichier CSV avec le Contrat d'interface.")
        ' Lire l'enregistrement qui contient le nom des colonnes en supprimant les espaces inutiles
        ' Le nom des colonnes doit être en minuscules afin de correspondre au contrat d'interface et éviter les erreurs lors de la recherche du nom dans une collection (qui respecte la casse)
        sEnrColonnes = Replace$(Replace$(LCase$(Trim$(sEnregLu)), " ", ""), CSV_Caracteristiques.IndicateurTexteStr, "")
        If CSV_Caracteristiques.SeparateurCsvStr <> " " Then
            ' Si la fin de de la ligne contient le séparateur CSV alors on le supprime afin de ne pas créer une colonne fictive lors du Split
            If StrComp(Right$(sEnrColonnes, CSV_Caracteristiques.LngSeparateurCsvStr), CSV_Caracteristiques.SeparateurCsvStr) = 0 Then
                sEnrColonnes = Left$(sEnrColonnes, Len(sEnrColonnes) - CSV_Caracteristiques.LngSeparateurCsvStr)
            End If
        End If
        ' Découpe l'enregistrement afin de récupérer la liste des noms de colonne
        aNomCol = Split(sEnrColonnes, CSV_Caracteristiques.SeparateurCsvStr)
        IcDernCol = UBound(aNomCol)
        ' Vérifier la présence de toutes les colonnes dans le contrat d'interface
        If IcDernCol + 1 <> pContratInterfaceCSV.NombreColonnes And VerificationListeColonnes Or IcDernCol = -1 Then
            If CSV_Caracteristiques.GenererCompteRendu Then
                pCompteRendu.AjouterLigne
                pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:="Le fichier CSV ne contient pas le même nombre de colonnes que le contrat d'interface."
                pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:="Seules les colonnes présentes dans la table et le fichier seront importées."
                ' Ajuster le contenu du tableau structuré (l'ajustement ne sera pas fait en fin d'importation car le traitement se termine ici)
                pCompteRendu.AutoFit
            End If
            Err.Raise -540, "CSV_Importer.ImporterFichierCSV", "Le fichier CSV ne contient pas le même nombre de colonnes que le contrat d'interface."
        End If
        ReDim bColonneExiste(IcDernCol) As Boolean
        ' Pour chaque colonne trouvée dans le fichier, on vérifie sa présence dans le contrat d'interface
        ' Vérifier si au moins une colonne existe dans la feuille afin d'afficher un avertissement
        iNbCol = 0
        For IcCol = LBound(aNomCol) To IcDernCol
            If Not pContratInterfaceCSV.NomColonneExiste(aNomCol(IcCol)) Then
                bColonneExiste(IcCol) = False
                If VerificationListeColonnes Then
                    If CSV_Caracteristiques.GenererCompteRendu Then
                        pCompteRendu.AjouterLigne
                        pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                        pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_COL, Valeur:=aNomCol(IcCol)
                        pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:="La Colonne """ & aNomCol(IcCol) & """ n'existe pas dans le contrat d'interface."
                        ' Ajuster le contenu du tableau structuré (l'ajustement ne sera pas fait en fin d'importation car le traitement se termine ici)
                        pCompteRendu.AutoFit
                    End If
                    Err.Raise -541, "CSV_Importer.ImporterFichierCSV", "La Colonne """ & aNomCol(IcCol) & """ n'existe pas dans le contrat d'interface."
                End If
            Else
                iNbCol = iNbCol + 1
                bColonneExiste(IcCol) = True
            End If
        Next IcCol
        If iNbCol = 0 Then
            If CSV_Caracteristiques.GenererCompteRendu Then
                pCompteRendu.AjouterLigne
                pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:="Aucune colonne du fichier importé n'existe dans la table " & CSV_Caracteristiques.NomTable & " du classeur " & CSV_Caracteristiques.NomClasseur
                ' Ajuster le contenu du tableau structuré (l'ajustement ne sera pas fait en fin d'importation car le traitement se termine ici)
                pCompteRendu.AutoFit
            End If
            Err.Raise -542, "CSV_Importer.ImporterFichierCSV", "Aucune colonne du fichier importé n'existe dans la table " & CSV_Caracteristiques.NomTable & " du classeur " & CSV_Caracteristiques.NomClasseur & vbCrLf & _
                "Vérifier si l'en-tête sélectionné correspond au fichier importé."
        End If
        sEnregLu = FichierAdodb.LireEnregistrement
    Else
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Charger le nom des colonnes à partir du Contrat d'interface.")
        ' Récupère la liste des colonnes dans le contrat d'interface (on suppose que le fichier respecte l'ordre des colonnes du contrat d'interface)
        Set ListeColonnes = pContratInterfaceCSV.ListeColonnes
        IcDernCol = ListeColonnes.Count - 1
        ReDim aNomCol(IcDernCol) As String
        ReDim bColonneExiste(IcDernCol) As Boolean
        For IcCol = 0 To IcDernCol
            aNomCol(IcCol) = ListeColonnes.Item(IcCol + 1)
            bColonneExiste(IcCol) = True
        Next IcCol
    End If
    
    ' Créer un espace temporaire de travail
    If EstFeuilleExistante(pWbClasseur, IMPORT_NOM_FEUILLE_TRAVAIL) Then
        pWbClasseur.Worksheets(IMPORT_NOM_FEUILLE_TRAVAIL).Delete
    End If
    ' Ajout d'une nouvelle feuille de travail
    Set wsFeuilleTemp = pWbClasseur.Worksheets.Add
    wsFeuilleTemp.Name = IMPORT_NOM_FEUILLE_TRAVAIL
    ' Ajout des colonnes dns la feuille de travail
    For IcCol = 0 To IcDernCol
        wsFeuilleTemp.Cells(1, IcCol + 1).Value = aNomCol(IcCol)
    Next IcCol
    ' Créer un tableau structuré de travail
    Call CreerTS(wsFeuilleTemp, 1, IcDernCol + 1, IMPORT_NOM_TS_TRAVAIL)
    ' Initialiser le tableau structuré
    Set tsTableTemp = New TS_Tableau
    tsTableTemp.Init IMPORT_NOM_TS_TRAVAIL, "", pWbClasseur, IMPORT_NOM_FEUILLE_TRAVAIL
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Lecture des données dans le fichier.")
    
    ' Tant que la fin de fichier n'est pas atteinte
    While Not FichierAdodb.FinFichier Or sEnregLu <> ""
        
        ' Réactualise la progression du traitement (barre horizontale d'avancement)
        iProgression = CInt(FichierAdodb.NbreOctectsLus / LngTotaleFichier * 100)
        If iProgression <> iProgressionPrec Then
            iProgressionPrec = iProgression
            Formulaire.ActualiserTauxProgres (iProgression)
        End If
        
        ' Ajout d'une nouvelle ligne vide dans le tableau structuré
        Set xlRow = tsTableTemp.AjouterLigne
        
        ' Parser les données de l'enregistrement lu
        aDataCsv = Split(sEnregLu, CSV_Caracteristiques.SeparateurCsvStr)
        IcDernCsv = UBound(aDataCsv)
        ' Si un ligne contient des colonnes supplémentaires
        If IcDernCsv > IcDernCol Then
            ' Si la dernière colonne n'est pas vide alors une erreur est retournée
            If aDataCsv(IcDernCsv) <> "" Then
                Err.Raise -542, "CSV_Importer.ImporterFichierCSV", "La ligne " & FichierAdodb.NbreEnregLus & " contient plus de colonnes que l'en-tête."
            End If
            ' Les colonnes supplémentaires sont ignorées
            IcDernCsv = IcDernCol
        End If
        
        For IcCsv = LBound(aDataCsv) To IcDernCsv
            ' Pour chaque colonne, vérifier le format des données et retourner la valeur convertie et son format Excel
            If bColonneExiste(IcCsv) Then
                If Not pContratInterfaceCSV.ConvertirDonneeVersExcel(aDataCsv(IcCsv), aNomCol(IcCsv), vDataExcel, sNumberFormatLocal, lAlignementHoriz, sDescriptionErreur) Then
                    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Ligne : " & FichierAdodb.NbreEnregLus & ", Valeur invalide : """ & Left$(CStr(aDataCsv(IcCsv)), 20) & IIf(Len(CStr(aDataCsv(IcCsv))) > 20, "...", "") & """, Colonne : """ & aNomCol(IcCsv) & """, Description : " & sDescriptionErreur & ".")
                    vDataExcel = CStr(aDataCsv(IcCsv))
                    sNumberFormatLocal = "@"
                    bErreurTrouvee = True
                    If CSV_Caracteristiques.GenererCompteRendu Then
                        pCompteRendu.AjouterLigne
                        pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                        pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_COL, Valeur:=aNomCol(IcCsv)
                        pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NUM_LIG, Valeur:=FichierAdodb.NbreEnregLus
                        pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:="Valeur invalide : """ & Left$(CStr(aDataCsv(IcCsv)), 20) & IIf(Len(CStr(aDataCsv(IcCsv))) > 20, "...", "") & """, Colonne : """ & aNomCol(IcCsv) & """, Description : " & sDescriptionErreur
                    End If
                End If
                ' ECriture de la valeur dans la colonne adéquate, et formattage de la donnée
                With xlRow.ColumnByName(aNomCol(IcCsv))
                    .NumberFormatLocal = sNumberFormatLocal
                    .Value = vDataExcel
                    .HorizontalAlignment = lAlignementHoriz
                End With
            End If
        Next IcCsv
        
        ' Lecture de l'enregistrement avec les données au format CSV
        sEnregLu = FichierAdodb.LireEnregistrement
    
    Wend
    
    ' Si une erreur a été trouvée pendant les contrôles
    If bErreurTrouvee Then
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Erreur(s) trouvée(s) lors de l'importation du fichier CSV. Vérifier le contenu des colonnes citées dans le rapport ci-dessus afin de corriger les erreurs.")
    Else
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Compte-rendu du traitement : " & FichierAdodb.NbreEnregLus & IIf(FichierAdodb.NbreEnregLus = 1, " enregistrement lu", " enregistrements lus") & ".")
    End If
    Formulaire.ActualiserTauxProgres (100)
    
    ' Si aucune erreur n'a été trouvée pendant les contrôles
    If Not bErreurTrouvee Then
        If CSV_Caracteristiques.GenererCompteRendu Then
            pCompteRendu.AjouterLigne
            pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
            pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:="Aucune erreur n'a été détectée."
        End If
    End If
    
    ' Ajuster le contenu du tableau structuré
    If CSV_Caracteristiques.GenererCompteRendu Then
        pCompteRendu.AutoFit
    End If
    
    ' Recopier le tableau temporaire dans le définitif
    With tsTable
        .Delete
        .AjouterLigne
    End With
    If Not tsTableTemp.ListObject.DataBodyRange Is Nothing Then
        tsTableTemp.CopierColonnesVers tsTable
    End If
    
    ' Ajuster les colonne du tableau structuré
    tsTable.AutoFit
    
    ' Fermer le fichier
    FichierAdodb.Fermer
    
    Set FichierAdodb = Nothing
    Set ListeColonnes = Nothing
    Set tsTableTemp = Nothing
    
    ' Supprimer l'espace temporaire de travail
    bDisplayAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    pWbClasseur.Worksheets(IMPORT_NOM_FEUILLE_TRAVAIL).Delete
    Application.DisplayAlerts = bDisplayAlerts
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : OpenTextFile
' Rôle      : Importer une table depuis un fichier CSV
' Propriétés obligatoires :
'   - NomClasseur
'   - NomTable
'   - Encodage
'   - SeparateurLigne
'   - SeparateurCsvStr
'   - EnteteFichierCSV
'   - NomFichierCsv
' Paramètre : N/A
' Résultat  : fichier CSV créé avec le contenu de la table
' Erreurs   : -532 nom du fichier non renseigné
'             -534 nom du classeur d'importation non renseigné
'             -535 nom du classeur avec le CI non renseigné
'             -539 nom de la table différent entre le classeur et le fichier CSV
'             -540 nbre de colonnes différent entre le fichier et le CI
'             -541 colonne non trouvée dans le CI
'             -536 Le séparateur des données CSV n'est pas renseigné
'             -537 L'encodage du fichier n'est pas renseigné
'             -538 Le type d'en-tête n'est pas renseigné
'-------------------------------------------------------------------------------------------------------------------------
Public Sub OpenTextFile()
    
    ' Déclaration d'un nouveau fichier et des enregistrements
    Dim FichierAdodb As ADODB, sEnrNomTable As String, sEnregLu As String, sEnrColonnes As String, sEncodage As String, sSeparateurLigne As String, sEntete As String
    ' Donnée à importer et son format dans Excel
    Dim vDataExcel As Variant, sNumberFormatLocal As String, lAlignementHoriz As Long
    ' Découpage du nom des colonnes à partir de l'enregistrement lu
    Dim aNomCol() As String, IcCol As Long, IcDernCol As Long, bColonneExiste() As Boolean
    ' Découpage des données d'un enregistrement au format CSV
    Dim sDataCsv As String
    ' Ligne d'un tableau structuré
    Dim xlRow As TS_Ligne
    ' Suivi de l'avancement du traitement
    Dim LngTotaleFichier As Double, iProgression As Integer, iProgressionPrec As Integer
    ' Liste des colonnes dans le contrat d'interface
    Dim ListeColonnes As Collection
    Dim iNbCol As Long
    ' Tableau des colonnes pour OpenText
    Dim aInfoColonnes() As Variant, lTypeDonnee As Long, sLettreCol As String
    Dim wbFichierCsv As Workbook, wsFeuille As Worksheet, IcLig As Long, IcDernLig As Long
    Dim rDerniereCellule As Range
    ' Fichier Texte temporaire
    Dim fso As Object, sCheminTemp As String
    ' Définir les paramètres de OpenText
    Dim lOrigin As Long, lStartRow As Long, bSemiColon As Boolean, bComma As Boolean, bSpace As Boolean, bTab As Boolean, bOther As Boolean, sOther As String, lTextQualifier As Long
    
    ' Vérifier que les paramètres obligatoires sont renseignés
    Select Case True
        Case CSV_Caracteristiques.NomFichierCsv = ""
            Err.Raise -532, "CSV_Importer.OpenTextFile", "Le nom du fichier à importer n'est pas renseigné."
        Case CSV_Caracteristiques.NomClasseur = ""
            Err.Raise -534, "CSV_Importer.OpenTextFile", "Le nom du classeur où importer le fichier n'est pas renseigné."
        Case CSV_Caracteristiques.NomClasseurContratInterface = ""
            Err.Raise -535, "CSV_Importer.OpenTextFile", "Le nom du classeur qui contient le contrat d'interface n'est pas renseigné."
        Case CSV_Caracteristiques.SeparateurCsvStr = ""
            Err.Raise -536, "CSV_Importer.OpenTextFile", "Le séparateur des données CSV n'est pas renseigné."
        Case CSV_Caracteristiques.EncodageAdodb = 0
            Err.Raise -537, "CSV_Importer.OpenTextFile", "L'encodage du fichier n'est pas renseigné."
        Case CSV_Caracteristiques.EnteteFichierCSV = 0
            Err.Raise -538, "CSV_Importer.OpenTextFile", "Le type d'en-tête n'est pas renseigné."
    End Select
    
    ' Afficher les caractéristiques attendues du fichier
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Ouverture du fichier """ & CSV_Caracteristiques.NomFichierCsv & """.")
    If Not pPremiereExecImport Then
        pPremiereExecImport = True
        sEncodage = ConvertirEncodage(CSV_Caracteristiques.EncodageAdodb)
        sSeparateurLigne = ConvertirSeparateurLigne(CSV_Caracteristiques.SeparateurLigne)
        sEntete = ConvertirEnteteCSV(CSV_Caracteristiques.EnteteFichierCSV)
        Formulaire.AfficherTexte ("+-----------------------------------------------------------------------------------------------+")
        Formulaire.AfficherTexte ("| Encodage du fichier             : " & sEncodage & Application.WorksheetFunction.Rept(" ", 60 - Len(sEncodage)) & "|")
        Formulaire.AfficherTexte ("| Séparateur de lignes du fichier : " & sSeparateurLigne & Application.WorksheetFunction.Rept(" ", 60 - Len(sSeparateurLigne)) & "|")
        Formulaire.AfficherTexte ("| En-tête du fichier CSV          : " & sEntete & Application.WorksheetFunction.Rept(" ", 60 - Len(sEntete)) & "|")
        Formulaire.AfficherTexte ("| Méthode d'importation           : Fonction intégrée Open Text                                 |")
        Formulaire.AfficherTexte ("+-----------------------------------------------------------------------------------------------+")
        Formulaire.AfficherTexte ("| Si l'importation des données est erratique, vérifier l'encodage, les séparateurs de ligne du  |")
        Formulaire.AfficherTexte ("| fichier, le type d'en-tête défini dans les Préférences.                                       |")
        Formulaire.AfficherTexte ("+-----------------------------------------------------------------------------------------------+")
    End If
    
    ' Ouvrir le fichier CSV à importer
    Set FichierAdodb = New ADODB
    With FichierAdodb
        .NomFichier = CSV_Caracteristiques.NomFichierCsv
        .TypeFichier = AD_STREAM_TYPE_TEXT
        .Encodage = CSV_Caracteristiques.EncodageAdodb
        .ModeAcces = AD_CONNECT_MODE_READ
        .SeparateurLigne = CSV_Caracteristiques.SeparateurLigne
        .Ouvrir
        ' Récupérer la longueur du fichier pour afficher l'avancement du traitement
        LngTotaleFichier = .LongueurFichier
        sEnregLu = .LireEnregistrement
    End With
    
    ' Créer le classeur de rapport s'il n'existe pas déjà
    If CSV_Caracteristiques.GenererCompteRendu Then
        If pCompteRendu Is Nothing Then
            Set pCompteRendu = New CompteRendu
            pCompteRendu.CompteRenduType = CR_TYPE_IMPORTATION
            pCompteRendu.CreerCompteRenduImportation
        End If
    End If
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Importer le fichier """ & CSV_Caracteristiques.NomFichierCsv & """ dans le classeur """ & CSV_Caracteristiques.NomClasseur & """" & _
        IIf(CSV_Caracteristiques.NomTable = "", ".", " et la table """ & CSV_Caracteristiques.NomTable & """."))
    
    ' Lecture du nom de la table dans la première ligne du fichier ?
    If CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_NOM_TABLE Or CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES Then
        ' Si le séparateur CSV est présent alors on le supprime afin de pouvoir comparer les noms de table
        sEnrNomTable = Trim$(Replace$(Replace$(Replace$(LCase$(sEnregLu), CSV_Caracteristiques.SeparateurCsvStr, ""), vbTab, ""), CSV_Caracteristiques.IndicateurTexteStr, ""))
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Nom de la table dans l'en-tête du fichier : """ & sEnrNomTable & """")
        If CSV_Caracteristiques.NomTable = "" And (CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES Or CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_NOM_TABLE) Then
            ' Vérifie le filtre sur le nom de la table
            If sEnrNomTable Like CSV_Caracteristiques.CommencePar & "*" And CSV_Caracteristiques.CommencePar <> "" Then
                ' Récupérer le nom de la table dans le fichier (si importation de masse)
                Call ChargerTable(sEnrNomTable)
            Else
                ' Nom de table ignoré, fin du traitement
                FichierAdodb.Fermer
                If CSV_Caracteristiques.GenererCompteRendu Then
                    pCompteRendu.AjouterLigne
                    pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_TABLE, Valeur:=sEnrNomTable
                    pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:=" Table non importée car ne commence pas par """ & CSV_Caracteristiques.CommencePar & """."
                    ' Ajuster le contenu du tableau structuré (l'ajustement ne sera pas fait en fin d'importation car le traitement se termine ici)
                    pCompteRendu.AutoFit
                End If
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Fichier non importé car le nom de la table """ & sEnrNomTable & """ ne commence pas par """ & CSV_Caracteristiques.CommencePar & """.")
                Set FichierAdodb = Nothing
                Set ListeColonnes = Nothing
                Exit Sub
            End If
        Else
            If StrComp(sEnrNomTable, CSV_Caracteristiques.NomTable) <> 0 And _
               StrComp(sEnrNomTable, CSV_Caracteristiques.Alias) <> 0 Or _
               sEnrNomTable = "" Then
                If CSV_Caracteristiques.GenererCompteRendu Then
                    pCompteRendu.AjouterLigne
                    pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                    pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:="Le nom de la table """ & sEnrNomTable & """ à importer dans le fichier " & CSV_Caracteristiques.NomFichierCsv & " ne correspond pas à """ & CSV_Caracteristiques.NomTable & """."
                    ' Ajuster le contenu du tableau structuré (l'ajustement ne sera pas fait en fin d'importation car le traitement se termine ici)
                    pCompteRendu.AutoFit
                End If
                Err.Raise -539, "CSV_Importer.OpenTextFile", "Le nom de la table """ & sEnrNomTable & """ à importer dans le fichier " & CSV_Caracteristiques.NomFichierCsv & " ne correspond pas à """ & CSV_Caracteristiques.NomTable & """."
            End If
        End If
        sEnregLu = FichierAdodb.LireEnregistrement
    End If
    
    ' Lecture du nom des colonnes dans la 2ème ligne du fichier
    If CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_LISTE_COLONNES Or CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES Then
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Comparer le nom des colonnes dans l'en-tête du fichier CSV avec le Contrat d'interface.")
        ' Lire l'enregistrement qui contient le nom des colonnes en supprimant les espaces inutiles
        ' Le nom des colonnes doit être en minuscules afin de correspondre au contrat d'interface et éviter les erreurs lors de la recherche du nom dans une collection (qui respecte la casse)
        sEnrColonnes = Trim$(Replace$(Replace$(LCase$(sEnregLu), " ", ""), CSV_Caracteristiques.IndicateurTexteStr, ""))
        If sEnrColonnes = "" Then
            If CSV_Caracteristiques.GenererCompteRendu Then
                pCompteRendu.AjouterLigne
                pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:="Le fichier CSV ne contient pas la liste des colonnes dans la 2ème ligne."
                ' Ajuster le contenu du tableau structuré (l'ajustement ne sera pas fait en fin d'importation car le traitement se termine ici)
                pCompteRendu.AutoFit
            End If
            Err.Raise -544, "CSV_Importer.OpenTextFile", "Le fichier CSV ne contient pas la liste des colonnes."
        End If
        If CSV_Caracteristiques.SeparateurCsvStr <> " " Then
            ' Si la fin de de la ligne contient le séparateur CSV alors on le supprime afin de ne pas créer une colonne fictive lors du Split
            If StrComp(Right$(sEnrColonnes, CSV_Caracteristiques.LngSeparateurCsvStr), CSV_Caracteristiques.SeparateurCsvStr) = 0 Then
                sEnrColonnes = Left$(sEnrColonnes, Len(sEnrColonnes) - CSV_Caracteristiques.LngSeparateurCsvStr)
            End If
        End If
        ' Découpe l'enregistrement afin de récupérer la liste des noms de colonne
        aNomCol = Split(sEnrColonnes, CSV_Caracteristiques.SeparateurCsvStr)
        IcDernCol = UBound(aNomCol)
        ' Vérifier la présence de toutes les colonnes dans le contrat d'interface
        If IcDernCol + 1 <> pContratInterfaceCSV.NombreColonnes And VerificationListeColonnes Or IcDernCol = -1 Then
            If CSV_Caracteristiques.GenererCompteRendu Then
                pCompteRendu.AjouterLigne
                pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:="Le fichier CSV ne contient pas le même nombre de colonnes que le contrat d'interface."
                ' Ajuster le contenu du tableau structuré (l'ajustement ne sera pas fait en fin d'importation car le traitement se termine ici)
                pCompteRendu.AutoFit
            End If
            Err.Raise -540, "CSV_Importer.OpenTextFile", "Le fichier CSV ne contient pas le même nombre de colonnes que le contrat d'interface."
        End If
        ReDim bColonneExiste(IcDernCol) As Boolean
        ' <V1.1> Vérifier si au moins une colonne existe dans la feuille afin d'afficher un avertissement
        iNbCol = 0
        ' </V1.1>
        ' Pour chaque colonne trouvée dans le fichier, on vérifie sa présence dans le contrat d'interface
        For IcCol = LBound(aNomCol) To IcDernCol
            If Not pContratInterfaceCSV.NomColonneExiste(aNomCol(IcCol)) Then
                bColonneExiste(IcCol) = False
                If VerificationListeColonnes Then
                    If CSV_Caracteristiques.GenererCompteRendu Then
                        pCompteRendu.AjouterLigne
                        pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                        pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_COL, Valeur:=aNomCol(IcCol)
                        pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:="La Colonne """ & aNomCol(IcCol) & """ n'existe pas dans le contrat d'interface."
                        ' Ajuster le contenu du tableau structuré (l'ajustement ne sera pas fait en fin d'importation car le traitement se termine ici)
                        pCompteRendu.AutoFit
                    End If
                    Err.Raise -541, "CSV_Importer.OpenTextFile", "La Colonne """ & aNomCol(IcCol) & """ n'existe pas dans le contrat d'interface."
                End If
            Else
                bColonneExiste(IcCol) = True
                iNbCol = iNbCol + 1
            End If
        Next IcCol
        If iNbCol = 0 Then
            If CSV_Caracteristiques.GenererCompteRendu Then
                pCompteRendu.AjouterLigne
                pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                pCompteRendu.ModifierColonneImportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:="Aucune colonne du fichier importé n'existe dans la table " & CSV_Caracteristiques.NomTable & " du classeur " & CSV_Caracteristiques.NomClasseur
                ' Ajuster le contenu du tableau structuré (l'ajustement ne sera pas fait en fin d'importation car le traitement se termine ici)
                pCompteRendu.AutoFit
            End If
            Err.Raise -542, "CSV_Importer.ImporterFichierCSV", "Aucune colonne du fichier importé n'existe dans la table " & CSV_Caracteristiques.NomTable & " du classeur " & CSV_Caracteristiques.NomClasseur & vbCrLf & _
                "Vérifier si l'en-tête sélectionné correspond au fichier importé."
        End If
        sEnregLu = FichierAdodb.LireEnregistrement
    Else
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Charger le nom des colonnes à partir du Contrat d'interface.")
        ' Récupère la liste des colonnes dans le contrat d'interface (on suppose que le fichier respecte l'ordre des colonnes du contrat d'interface)
        Set ListeColonnes = pContratInterfaceCSV.ListeColonnes
        IcDernCol = ListeColonnes.Count - 1
        ReDim aNomCol(IcDernCol) As String
        ReDim bColonneExiste(IcDernCol) As Boolean
        For IcCol = 0 To IcDernCol
            aNomCol(IcCol) = ListeColonnes.Item(IcCol + 1)
            bColonneExiste(IcCol) = True
        Next IcCol
    End If
    
    ' Si fichier vide ou sans enregistrements de détail
    If FichierAdodb.FinFichier And sEnregLu = "" Then
        ' Fermer le fichier
        FichierAdodb.Fermer
        tsTable.Delete
        ' Si aucune erreur n'a été trouvée pendant les contrôles
        If CSV_Caracteristiques.GenererCompteRendu Then
            pCompteRendu.AjouterLigne
            pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
            pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:="Importation d'un fichier vide."
        End If
        Set wbFichierCsv = Nothing
        Set FichierAdodb = Nothing
        Set ListeColonnes = Nothing
        Exit Sub
    End If
    
    ' Fermer le fichier
    FichierAdodb.Fermer
    
    ' Créer un tableau avec toutes les colonnes du fichier CSV et leur format XlColumnDataType
    ReDim aInfoColonnes(IcDernCol)
    For IcCol = 0 To IcDernCol
        If bColonneExiste(IcCol) Then
            lTypeDonnee = pContratInterfaceCSV.TypeDonneesColonne(aNomCol(IcCol))
        Else
            ' Valeur par défaut pour les colonnes inexistantes dans le contrat d'interface
            lTypeDonnee = xlGeneralFormat
        End If
        aInfoColonnes(IcCol) = Array(IcCol + 1, lTypeDonnee)
    Next IcCol
    
    ' Conversion de l'encodage du fichier depuis l'encodage ADODB vers celui d'OpenText
    Select Case CSV_Caracteristiques.EncodageAdodb
        Case AD_CHARSET_UTF_8, AD_CHARSET_UTF_8_BOM
            lOrigin = CSV_ENCODAGE_OPEN_TEXT_UTF8
        Case AD_CHARSET_UTF_7
            lOrigin = CSV_ENCODAGE_OPEN_TEXT_UTF7
        Case AD_CHARSET_CP_1250
            lOrigin = CSV_ENCODAGE_OPEN_TEXT_EUROPE_CENTRALE_WINDOWS
        Case AD_CHARSET_CP_1251
            lOrigin = CSV_ENCODAGE_OPEN_TEXT_CYRILLIQUE_WINDOWS
        Case AD_CHARSET_CP_1252
            lOrigin = CSV_ENCODAGE_OPEN_TEXT_ALPHA_OCCID_WINDOWS
    End Select
    
    ' Nombre de lignes à ignorer (en-tête) afin de n'avoir que les données à insérer dans le tableau structuré
    Select Case CSV_Caracteristiques.EnteteFichierCSV
        Case CSV_ENTETE_FICHIER_LISTE_COLONNES
            lStartRow = 2
        Case CSV_ENTETE_FICHIER_NOM_TABLE
            lStartRow = 2
        Case CSV_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES
            lStartRow = 3
        Case Else
            lStartRow = 1
    End Select
    
    ' Séparateur du fichier CSV, par défaut à False
    bSemiColon = False
    bComma = False
    bSpace = False
    bTab = False
    bOther = False
    sOther = ""
    ' Seul le séparateur CSV est basculé à True
    Select Case CSV_Caracteristiques.SeparateurCSV
        Case CSV_SEPARATEUR_AUTRE
            bOther = True
            sOther = CSV_Caracteristiques.SeparateurCsvStr
        Case CSV_SEPARATEUR_TABULATION
            bTab = True
        Case CSV_SEPARATEUR_ESPACE
            bSpace = True
        Case CSV_SEPARATEUR_VIRGULE
            bComma = True
        Case CSV_SEPARATEUR_POINT_VIRGULE
            bSemiColon = True
    End Select
    
    ' Délimiteur de texte
    Select Case CSV_Caracteristiques.IndicateurTexte
        Case CSV_INDIC_TXT_GUILLEMET
            lTextQualifier = xlTextQualifierDoubleQuote
        Case CSV_INDIC_TXT_APOSTROPHE
            lTextQualifier = xlTextQualifierSingleQuote
        Case Else
            lTextQualifier = xlTextQualifierNone
    End Select
    
    ' Créer un nom de fichier temporaire
    Set fso = CreateObject("Scripting.FileSystemObject")
    sCheminTemp = GetDirectory(CSV_Caracteristiques.NomFichierCsv) & fso.GetTempName & ".txt"
    ' Renommer le fichier CSV en fichier Texte afin de l'ouvrir avec OpenText (sinon Excel ouvre le fichier CSV sans tenir compte des paramètres)
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Fichier """ & CSV_Caracteristiques.NomFichierCsv & """ renommé en """ & sCheminTemp & """.")
    Name CSV_Caracteristiques.NomFichierCsv As sCheminTemp
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Chargement du fichier CSV.")
    Workbooks.OpenText Filename:=sCheminTemp, DataType:=xlDelimited, _
                       Origin:=lOrigin, _
                       StartRow:=lStartRow, _
                       Semicolon:=bSemiColon, Comma:=bComma, Tab:=bTab, Space:=bSpace, Other:=bOther, OtherChar:=sOther, _
                       TextQualifier:=lTextQualifier, _
                       DecimalSeparator:=CSV_Caracteristiques.SeparateurDecimalesStr, _
                       TrailingMinusNumbers:=False, _
                       FieldInfo:=aInfoColonnes
    Set wbFichierCsv = ActiveWorkbook
    Set wsFeuille = wbFichierCsv.Worksheets(1)
    ' Compte le nombre de lignes dans le fichier CSV
    Set rDerniereCellule = wsFeuille.Cells.Find(What:="*", LookIn:=xlValues, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False, SearchFormat:=False)
    If rDerniereCellule Is Nothing Then
        IcDernLig = 0
    Else
        IcDernLig = rDerniereCellule.Row
    End If
    
    ' Effacer le contenu du tableau structuré cible
    With tsTable
        .Delete
        ' Redimensionner le tableau structuré cible
        .ListObject.Resize tsTable.ListObject.Range.Resize(IcDernLig + 1)
        ' Si la table est vide alors on ajoute une ligne fictive afin de pouvoir la remplir
        If .IsEmpty Then
            .AjouterLigne
        End If
    End With
    
    If IcDernLig > 0 Then
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Copie des données.")
        For IcCol = 0 To IcDernCol
            
            ' Réactualise la progression du traitement (barre horizontale d'avancement)
            iProgression = CInt(IcCol / IcDernCol * 100)
            If iProgression <> iProgressionPrec Then
                iProgressionPrec = iProgression
                Formulaire.ActualiserTauxProgres (iProgression)
            End If
            
            ' Si la colonne existe dans le tableau structuré
            If bColonneExiste(IcCol) Then
                ' Rechercher le format de la colonne
                Call pContratInterfaceCSV.FormatColonne(aNomCol(IcCol), sNumberFormatLocal, lAlignementHoriz)
                ' Appliquer le format à toute la colonne
                With tsTable.ListObject.ListColumns(aNomCol(IcCol)).DataBodyRange
                    .NumberFormatLocal = sNumberFormatLocal
                    .HorizontalAlignment = lAlignementHoriz
                End With
                ' Convertir le numéro de colonne en lettre
                sLettreCol = LettreColonne(IcCol + 1)
                ' Recopier le contenu de toute la colonne depuis le fichier CSV vers le tableau structuré (table cible)
                tsTable.ListObject.ListColumns(aNomCol(IcCol)).DataBodyRange.Value2 = wsFeuille.Range(sLettreCol & "1:" & sLettreCol & IcDernLig).Value2
            End If
            
        Next IcCol
    End If
    
    ' Fermer le classeur
    wbFichierCsv.Close
    
    ' Renommer le fichier temporaire avec le nom d'origine
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Fichier """ & sCheminTemp & """ renommé en """ & CSV_Caracteristiques.NomFichierCsv & """.")
    Name sCheminTemp As CSV_Caracteristiques.NomFichierCsv
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Compte-rendu du traitement : " & IcDernLig & IIf(IcDernLig = 1, " enregistrement lu", " enregistrements lus") & ".")
    Formulaire.ActualiserTauxProgres (100)
    
    ' Si aucune erreur n'a été trouvée pendant les contrôles
    If CSV_Caracteristiques.GenererCompteRendu Then
        pCompteRendu.AjouterLigne
        pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_IMPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
        pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_IMPORT_NUM_COL_DESCRIPTION, Valeur:="Aucune erreur n'a été détectée."
    End If
    
    ' Ajuster le contenu du tableau structuré
    If CSV_Caracteristiques.GenererCompteRendu Then
        pCompteRendu.AutoFit
    End If
    
    ' Ajuster les colonne du tableau structuré
    tsTable.AutoFit
    
    Set wbFichierCsv = Nothing
    Set FichierAdodb = Nothing
    Set ListeColonnes = Nothing
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : Class_Initialize
' Rôle      : Initialise les valeurs par défaut
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Class_Initialize()

    ' Initier les caractéristiques du fichier CSV
    Set CSV_Caracteristiques = New CSV_Caracteristiques
    pPremiereExecImport = False
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : Class_Terminate
' Rôle      : Libère proprement les objets internes.
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Class_Terminate()

    Set pContratInterfaceCSV = Nothing
    Set tsTable = Nothing
    Set pCompteRendu = Nothing
    Set CSV_Caracteristiques = Nothing
    
End Sub
