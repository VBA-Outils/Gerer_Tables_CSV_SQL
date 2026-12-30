VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CSV_Exporter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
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
' +---------+------------+-----------------------------------------------------------------------------------------------+
'
' +----------------------------------------------------------------------------------------------------------------------+
' | Module de classe : CSV_Exporter                                                                                      |
' | Descritpion      : Exporter le contenu d'une table dans un fichier CSV                                               |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+-------------------------+-----------------------------------------------------------+
' | Nom                            | Type                    | Description                                               |
' +--------------------------------+-------------------------+-----------------------------------------------------------+
' | NomClasseur                    | String                  | Nom du classeur avec la table                             |
' | NomTable                       | String                  | Nom de la table à exporter                                |
' | Encodage                       | CharsetEnum             |                                                           |
' | SeparateurLigne                | LineSeparatorsEnum      | Séparateur de lignes dans le fichier                      |
' | SeparateurCsv                  | SeparateurCsvEnum       | Séparateur du fichier CSV                                 |
' | SeparateurCsvAutre             | String                  |                                                           |
' | EnteteFichierCSV               | EnteteFichierEnum       | En-tête du fichier CSV                                    |
' | SeparateurDecimales            | SeparateurDecimalesEnum | Séparateur des décimales (nombres)                        |
' | SeparDecimalesHorodatage       | SeparateurDecimalesEnum | Séparateur des décimales (horodatage)                     |
' | IndicateurTexte                | IndicateurTexteEnum     | Indicateur de texte : ' ou " ou aucun                     |
' | NomFichierCsv                  | String                  | Nom du fichier à exporter                                 |
' | SupprimerEspacesInutilesGauche | Boolean                 | Suppression des espaces inutiles à gauche                 |
' | SupprimerEspacesInutilesDroite | Boolean                 | Suppression des espaces inutiles à droite                 |
' | EcrireTexteCsv                 | EcritureFluxEnum       | Sortie du texte CSV (fichier ou presse-papiers)           |
' | Alias                          | String                  | Alias écrit à la place du nom de la table                 |
' +--------------------------------+-------------------------+-----------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | ExporterFichierCSV             | Exporter le contenu d'une table dans un fichier CSV                                 |
' +--------------------------------+-------------------------------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -510   | Le classeur dont le nom est & NomClasseur & n'est pas ouvert.                                               |
' | -511   | Valeur invalide.                                                                                            |
' | -512   | Le nom du fichier exporté n'est pas renseigné.                                                              |
' | -513   | Le nom du classeur source n'est pas renseigné.                                                              |
' | -514   | Le nom de la table à exporter n'est pas renseigné.                                                          |
' | -515   | L'encodage du fichier n'est pas renseigné.                                                                  |
' | -516   | Le type d'en-tête du fichier n'est pas renseigné.                                                           |
' | -517   | Le séparateur de lignes n'est pas renseigné.                                                                |
' | -518   | La colonne & sNomCol & n'existe pas dans le contrat d'interface de la table & NomTable                      |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text
Option Base 1

' Classeur qui contient la table à mettre à jour
Private pWbClasseur As Workbook
' Nom de la feuille qui contient le tableau structuré
Private pNomFeuille As String
' Tableau structuré qui contient la table
Private ptsTable As New TS_Tableau
' Contrat d'interface de la structure du fichier CSV
Private pContratInterfaceCSV As New CSV_Contrat_Interface
' Ecriture du contenu CSV dans le presse-papiers ou un fichier
Private pEcrireTexteCsv As EcritureFluxEnum
' Compte-rendu de l'exportation
Private pCompteRendu As CompteRendu
' Première exécution de l'exportation => afficher une seule fois les caractéristiques du fichier
Private pPremiereExecImport As Boolean
' Caractéristiques d'un fichier CSV
Private CSV_Caracteristiques As CSV_Caracteristiques

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomClasseur
' Rôle      : Nom du classeur Excel depuis lequel sera exporté le fichier CSV
' Paramètre : NomClasseur (string)
' Erreurs   : -510 Classeur non ouvert
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomClasseur(NomClasseur As String)
    
    Dim bClasseurExiste As Boolean, wbClasseur As Workbook
        
    For Each wbClasseur In Workbooks
        If StrComp(wbClasseur.Name, NomClasseur) = 0 Then
            CSV_Caracteristiques.NomClasseur = NomClasseur
            Set pWbClasseur = wbClasseur
            bClasseurExiste = True
            Exit For
        End If
    Next wbClasseur
    If Not bClasseurExiste Then
        Err.Raise -510, "CSV_Exporter.NomClasseur", "Le classeur dont le nom est """ & NomClasseur & """ n'est pas ouvert."
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomTable
' Rôle      : charge le contrat d'interface de la table à exporter dans un dictionnaire
' Paramètre : NomTable (string)
' Erreurs   : -250 Classeur non défini
'             -251 Nom de table non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomTable(NomTable As String)

    Dim wsFeuille As Worksheet, bTableExiste As Boolean
    
    CSV_Caracteristiques.NomTable = Trim$(NomTable)
    
    ' Rechercher le tableau structuré qui contient la table
    ptsTable.Init CSV_Caracteristiques.NomTable, "", pWbClasseur
    pNomFeuille = ptsTable.ListObject.Range.Worksheet.Name
    
    ' Charger le contrat d'interface
    With pContratInterfaceCSV
        .Classeur = pWbClasseur
        .NomTableauStructureCI = TS_CTR_INTERFACE_NOM
        .NomTable = CSV_Caracteristiques.NomTable
    End With
    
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
' Propriété : Encodage
' Rôle      : Encodage du fichier CSV
' Paramètre : Encodage (CharsetEnum)
' Erreurs   : -253 encodage invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let Encodage(Encodage As CharsetEnum)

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
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparDecimalesHorodatage
' Rôle      : Séparateur des décimales des horodatages
' Paramètre : SeparDecimalesHorodatage (SeparateurDecimalesEnum)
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

    pContratInterfaceCSV.IndicateurTexte = IndicateurTexte
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomFichierCsv
' Rôle      : Nom du fichier à exporter
' Paramètre : NomFichierCsv (string)
' Erreurs   : -263 nom du fichier non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomFichierCsv(NomFichierCsv As String)
    
    CSV_Caracteristiques.NomFichierCsvExport = NomFichierCsv
    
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
' Propriété : EcrireTexteCsv
' Rôle      : Sortie du texte CSV (fichier ou presse-papiers)
' Paramètre : EcrireTexteCsv (EcritureFluxEnum)
' Erreurs   : -511 valeur invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let EcrireTexteCsv(EcrireTexteCsv As EcritureFluxEnum)
    
    Select Case EcrireTexteCsv
        Case ECRIRE_FLUX_FICHIER, ECRIRE_FLUX_PRESSE_PAPIERS, ECRIRE_FLUX_FICHIER_NOM_A_SAISIR
            pEcrireTexteCsv = EcrireTexteCsv
        Case Else
            Err.Raise -511, "CSV_Contrat_Interface.EcrireTexteCsv", "Valeur invalide."
    End Select
        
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
' Méthode   : ExporterFichierCSV
' Rôle      : Exporte une table vers un fichier CSV
' Propriétés obligatoires :
'   - NomClasseur
'   - NomTable
'   - Encodage
'   - SeparateurLigne
'   - SeparateurCsv
'   - SeparateurCsvAutre
'   - EnteteFichierCSV
'   - SeparateurDecimales
'   - SeparDecimalesHorodatage
'   - IndicateurTexte
'   - NomFichierCsv
'   - SupprimerEspacesInutilesGauche
'   - SupprimerEspacesInutilesDroite
'   - EcrireTexteCsv
' Paramètre : N/A
' Résultat  : fichier CSV créé avec le contenu de la table
' Erreurs   : -512 nom du fichier non renseigné
'             -513 nom du classeur non renseigné
'             -514 nom de la table non renseigné
'             -515 Encodage non renseigné
'             -516 En-tête non défini
'             -517 Séparateur de lignes non défini
'             -518 colonne de la table inexistante dans le contrat d'interface
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ExporterFichierCSV()
    
    ' Déclaration d'un nouveau fichier et des enregistrements
    Dim FichierAdodb As ADODB, sEnregistrement As String, lNbreEnregTraites As Long, sNomFichier As String, sEncodage As String, sSeparateurLigne As String, sEntete As String
    ' Données à écrire dans le presse-papiers
    Dim sPressePapiers As String
    ' Suivi de l'avancement du traitement
    Dim iProgression As Integer, iProgressionPrec As Integer
    ' Ligne d'un tableau structuré
    Dim xlRowTsSrc As TS_Ligne
    ' Indices sur les lignes et colonne du tableau structuré qui contient les données
    Dim IcLig As Long, IcDernLig As Long, IcCol As Long, IcDernCol As Long, sListeCol As String, sNomCol As String
    ' Adresse d'une colonne pour le CR
    Dim sAdrCol As String
    ' Donnée formattée (Excel ou CSV)
    Dim vDataExcel As Variant, vDataExcel2 As Variant, sDataCsv As String, bErreurTrouvee As Boolean, sDescriptionErreur As String
    ' Dictionnaire des clés primaires afin de détecter les doublons
    Dim dClePrimaire As Dictionary, bClePrimaire As Boolean, sClePrimaire As String
    ' Liste des colonnes dans le contrat d'interface
    Dim ListeColonnes As Collection, sListeColCP As String, bTableSansCP As Boolean
    
    ' Vérifier que les paramètres obligatoires sont renseignés
    Select Case True
        Case CSV_Caracteristiques.NomFichierCsv = "" And pEcrireTexteCsv = ECRIRE_FLUX_FICHIER
            Err.Raise -512, "CSV_Exporter.ExporterFichierCSV", "Le nom du fichier exporté n'est pas renseigné."
        Case CSV_Caracteristiques.NomClasseur = ""
            Err.Raise -513, "CSV_Exporter.ExporterFichierCSV", "Le nom du classeur source n'est pas renseigné."
        Case CSV_Caracteristiques.NomTable = ""
            Err.Raise -514, "CSV_Exporter.ExporterFichierCSV", "Le nom de la table à exporter n'est pas renseigné."
        Case CSV_Caracteristiques.EncodageAdodb = 0 And pEcrireTexteCsv <> ECRIRE_FLUX_PRESSE_PAPIERS
            Err.Raise -515, "CSV_Exporter.ExporterFichierCSV", "L'encodage du fichier n'est pas renseigné."
        Case CSV_Caracteristiques.EnteteFichierCSV = 0
            Err.Raise -516, "CSV_Exporter.ExporterFichierCSV", "Le type d'en-tête du fichier n'est pas renseigné."
        Case CSV_Caracteristiques.SeparateurLigneStr = ""
            Err.Raise -517, "CSV_Exporter.ExporterFichierCSV", "Le séparateur de lignes n'est pas renseigné."
    End Select
    
    Select Case pEcrireTexteCsv
        Case ECRIRE_FLUX_FICHIER_NOM_A_SAISIR
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Exporter la table """ & CSV_Caracteristiques.NomTable & """ du classeur """ & CSV_Caracteristiques.NomClasseur & """.")
        Case ECRIRE_FLUX_FICHIER
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Exporter la table """ & CSV_Caracteristiques.NomTable & """ du classeur """ & CSV_Caracteristiques.NomClasseur & """ dans le fichier """ & CSV_Caracteristiques.NomFichierCsv & """.")
        Case ECRIRE_FLUX_PRESSE_PAPIERS
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Exporter la table """ & CSV_Caracteristiques.NomTable & """ du classeur """ & CSV_Caracteristiques.NomClasseur & """ dans le presse-papiers.")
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
        Formulaire.AfficherTexte ("+-----------------------------------------------------------------------------------------------+")
    End If
    
    ' Ouverture du flux AdoDB si le résultat doit être écrit dans un fichier
    If pEcrireTexteCsv <> ECRIRE_FLUX_PRESSE_PAPIERS Then
        Set FichierAdodb = New ADODB
        With FichierAdodb
            .TypeFichier = AD_STREAM_TYPE_TEXT
            .Encodage = CSV_Caracteristiques.EncodageAdodb
            .ModeAcces = AD_CONNECT_MODE_WRITE
            .Ouvrir
        End With
    End If
    
    ' Si le tableau est vide (bien qu'il y ait une ligne affichée à l'écran)
    If ptsTable.IsEmpty Then
        IcDernLig = 0
    Else
        IcDernLig = ptsTable.ListObject.ListRows.Count
    End If
    lNbreEnregTraites = 0
    
    ' Ajout du nom de la table dans la première ligne du fichier
    If CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_NOM_TABLE Or CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES Then
        ' Nom de la table
        sEnregistrement = IIf(CSV_Caracteristiques.Alias = "", CSV_Caracteristiques.NomTable, CSV_Caracteristiques.Alias)
        lNbreEnregTraites = lNbreEnregTraites + 1
    End If
    
    ' Récupère la liste des colonnes
    Set ListeColonnes = pContratInterfaceCSV.ListeColonnes
    IcDernCol = ListeColonnes.Count
    ' Vérifie si la table contient au moins une colonne clé primaire
    If pContratInterfaceCSV.ListeClesPrimaires.Count = 0 Then
        bTableSansCP = True
    Else
        bTableSansCP = False
    End If
    
    ' Créer le classeur de rapport s'il n'existe pas déjà
    If CSV_Caracteristiques.GenererCompteRendu Then
        If pCompteRendu Is Nothing Then
            Set pCompteRendu = New CompteRendu
            pCompteRendu.CompteRenduType = CR_TYPE_EXPORTATION
            pCompteRendu.CreerCompteRenduExportation
        End If
    End If
    
    ' Ajout du nom des colonnes dans la 2ème ligne du fichier
    If CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_LISTE_COLONNES Or CSV_Caracteristiques.EnteteFichierCSV = CSV_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES Then
        sListeCol = ""
        For IcCol = 1 To IcDernCol
            sListeCol = sListeCol & IIf(sListeCol = "", "", CSV_Caracteristiques.SeparateurCsvStr) & ListeColonnes.Item(IcCol)
        Next IcCol
        sEnregistrement = sEnregistrement & IIf(sEnregistrement = "", "", CSV_Caracteristiques.SeparateurLigneStr) & sListeCol
        lNbreEnregTraites = lNbreEnregTraites + 1
        ' Vérifier que toutes les colonnes du tableau structuré sont présentes dans le contrat d'interface
        For IcCol = 1 To ptsTable.ListObject.ListColumns.Count
            sNomCol = ptsTable.ListObject.ListColumns(IcCol).Name
            If InStr(1, CSV_Caracteristiques.SeparateurCsvStr & sListeCol & CSV_Caracteristiques.SeparateurCsvStr, CSV_Caracteristiques.SeparateurCsvStr & sNomCol & CSV_Caracteristiques.SeparateurCsvStr) = 0 Then
                If CSV_Caracteristiques.GenererCompteRendu Then
                    pCompteRendu.AjouterLigne
                    pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                    pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_NOM_COL, Valeur:=sNomCol
                    pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_DESCRIPTION, Valeur:="La colonne """ & sNomCol & """ n'existe pas dans le contrat d'interface de la table """ & CSV_Caracteristiques.NomTable & """."
                    ' Ajuster le contenu du tableau structuré (l'ajustement ne sera pas fait en fin d'importation car le traitement se termine ici)
                    pCompteRendu.AutoFit
                End If
                Err.Raise -518, "CSV_Exporter.ExporterFichierCSV", "La colonne """ & sNomCol & """ n'existe pas dans le contrat d'interface de la table """ & CSV_Caracteristiques.NomTable & """."
            End If
        Next IcCol
    End If
    
    ' Si un en-tête est présent
    If sEnregistrement <> "" Then
        If pEcrireTexteCsv = ECRIRE_FLUX_PRESSE_PAPIERS Then
            sPressePapiers = sEnregistrement
        Else
            FichierAdodb.EcrireEnregistrement (sEnregistrement)
        End If
    End If
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Contrôler les données et préparer le fichier CSV.")
    
    For IcLig = 1 To IcDernLig
    
        ' Réactualiser le formulaire de progression du traitement
        iProgression = CInt(IcLig / IcDernLig * 100)
        If iProgression <> iProgressionPrec Then
            iProgressionPrec = iProgression
            Formulaire.ActualiserTauxProgres (iProgression)
        End If
        
        ' Pointer sur la ligne à traiter
        Set xlRowTsSrc = ptsTable.LigneParPosition(IcLig)
        ' Si un en-tête ou une autre ligne de détail a été écrit alors on commence avec un saut de ligne
        If sEnregistrement <> "" Then
            sEnregistrement = CSV_Caracteristiques.SeparateurLigneStr
        End If
        lNbreEnregTraites = lNbreEnregTraites + 1
        ' Réinitialise la clé primaire
        sClePrimaire = ""
        sListeColCP = ""
        
        ' Parcourir toutes les colonnes
        For IcCol = 1 To IcDernCol
            ' Lecture de la valeur de la colonne (format Excel et brute)
            With xlRowTsSrc.ColumnByName(ListeColonnes.Item(IcCol))
                vDataExcel = .Value
                vDataExcel2 = .Value2
            End With
            ' Vérifier la valeur par rapport au type de donnée, et récupérer l'information si la colonne est une clé primaire
            If Not pContratInterfaceCSV.ConvertirDonneeVersCsv(vDataExcel, vDataExcel2, ListeColonnes.Item(IcCol), sDataCsv, bClePrimaire, sDescriptionErreur) Then
                bErreurTrouvee = True
                ' Si une erreur a été détectée lors des contrôles précédents
                If CSV_Caracteristiques.GenererCompteRendu Then
                    pCompteRendu.AjouterLigne
                    sAdrCol = xlRowTsSrc.ColumnByName(ListeColonnes.Item(IcCol)).Address
                    pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                    pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_NOM_COL, Valeur:=ListeColonnes.Item(IcCol)
                    pCompteRendu.CreerLienHyperTexteExportation NumeroColonne:=CR_EXPORT_NUM_COL_ADRESSE, _
                        Adresse:=pWbClasseur.FullName, _
                        SousAdresse:="'" & pNomFeuille & "'!" & sAdrCol, _
                        TexteAffiche:=sAdrCol
                    pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_VALEUR, Valeur:=vDataExcel
                    pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_DESCRIPTION, Valeur:=sDescriptionErreur
                End If
            End If
            ' Si la colonne fait partie de la clé primaire alors on concatène sa valeur à la clé primaire afin de vérifier l'unicité
            If bClePrimaire Then
                sClePrimaire = sClePrimaire & IIf(sClePrimaire = "", "", ";") & "[" & Len(vDataExcel2) & "]" & ":" & vDataExcel2
                sListeColCP = sListeColCP & IIf(sListeColCP = "", "", " / ") & ListeColonnes.Item(IcCol)
            End If
            sEnregistrement = sEnregistrement & IIf(IcCol = 1, "", CSV_Caracteristiques.SeparateurCsvStr) & sDataCsv
        Next IcCol
        
        ' Ecriture de l'enregistrement dans le flux AdoDB ou le presse-papiers en fonction du choix de l'utilisateur
        If pEcrireTexteCsv = ECRIRE_FLUX_PRESSE_PAPIERS Then
            sPressePapiers = sPressePapiers & sEnregistrement
        Else
            FichierAdodb.EcrireEnregistrement (sEnregistrement)
        End If

        ' Si la table n'a pas de clé primaire alors on ne vérifie pas l'unicité des clés primaires
        If Not bTableSansCP Then
            ' Vérifie l'unicité des clés primaires
            If dClePrimaire Is Nothing Then
                Set dClePrimaire = New Dictionary
            End If
            If dClePrimaire.Exists(sClePrimaire) Then
                bErreurTrouvee = True
                ' Clé primaire en double
                If CSV_Caracteristiques.GenererCompteRendu Then
                    pCompteRendu.AjouterLigne
                    pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_EXPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                    pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_EXPORT_NUM_COL_NOM_COL, Valeur:=sListeColCP
                    pCompteRendu.CreerLienHyperTexteVerification NumeroColonne:=CR_EXPORT_NUM_COL_ADRESSE, _
                        Adresse:=pWbClasseur.FullName, _
                        SousAdresse:="'" & pNomFeuille & "'!$A$" & (IcLig + CI_NUMERO_LIGNE_NOM_COLONNE), _
                        TexteAffiche:="$A$" & (IcLig + CI_NUMERO_LIGNE_NOM_COLONNE)
                    pCompteRendu.CreerLienHyperTexteVerification NumeroColonne:=CR_EXPORT_NUM_COL_ADRESSE2, _
                        Adresse:=pWbClasseur.FullName, _
                        SousAdresse:="'" & pNomFeuille & "'!$A$" & (dClePrimaire(sClePrimaire) + CI_NUMERO_LIGNE_NOM_COLONNE), _
                        TexteAffiche:="$A$" & (dClePrimaire(sClePrimaire) + CI_NUMERO_LIGNE_NOM_COLONNE)
                    pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_EXPORT_NUM_COL_VALEUR, Valeur:=sClePrimaire
                    pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_EXPORT_NUM_COL_DESCRIPTION, Valeur:="La clé primaire est en doublon aux lignes " & dClePrimaire(sClePrimaire) + CI_NUMERO_LIGNE_NOM_COLONNE & " et " & IcLig + CI_NUMERO_LIGNE_NOM_COLONNE & "."
                End If
            Else
                ' Ajout d'une nouvelle clé primaire dans le dictionnaire
                dClePrimaire.Add sClePrimaire, IcLig
            End If
        End If
        
    Next IcLig
    
    ' Si une erreur a été trouvée pendant les contrôles
    If bErreurTrouvee Then
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Echec de l'exportation vers un fichier CSV.")
        If CSV_Caracteristiques.GenererCompteRendu Then
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Consulter le compte-rendu afin de corriger les erreurs.")
        Else
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Faire une vérification des tables afin d'obtenir la liste des erreurs.")
        End If
    Else
        Select Case pEcrireTexteCsv
            ' Le résultat (texte au format CSV) doit être écrit dans un fichier CSV
            Case ECRIRE_FLUX_FICHIER_NOM_A_SAISIR
                ' Si le nom du fichier n'est pas renseigné alors une boite de dialogue est affichée afin de le saisir
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Sélectionner le nom du fichier CSV.")
                sNomFichier = OuvrirBoiteDialogueFichier(TypeBoiteDialogue:=BOITE_DIALOGUE_ENREGISTRER_SOUS, _
                    Chemin:=CSV_Caracteristiques.NomFichierCsv & CSV_Caracteristiques.NomTable & ".csv", _
                    FileDialogSaveAsFilter:=AD_SAVE_OPTION_AS_FILTER_CSV_SEMICOLON)
                ' Si un nom de fichier a été sélectionné alors on initialise le nom du fichier dans les caractéristiques CSV
                If sNomFichier = "" Then
                    FichierAdodb.Fermer
                    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Aucun fichier n'a été sélectionné. Traitement annulé.")
                    If CSV_Caracteristiques.GenererCompteRendu Then
                        pCompteRendu.AjouterLigne
                        pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                        pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_DESCRIPTION, Valeur:="Exportation du fichier CSV annulée."
                    End If
                    bErreurTrouvee = True
                Else
                    CSV_Caracteristiques.NomFichierCsvExport = sNomFichier
                    With Formulaire
                        .AfficherTexte (Format$(Now, "hh:mm:ss") & " Ecriture des données dans le fichier CSV """ & CSV_Caracteristiques.NomFichierCsv & """")
                        .TextBoxNomFichier.Value = sNomFichier
                    End With
                    ' Ecriture des enregistrements dans un fichier
                    With FichierAdodb
                        .NomFichier = CSV_Caracteristiques.NomFichierCsv
                        .EnregistrerSous
                        .Fermer
                    End With
                    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Compte-rendu du traitement : " & lNbreEnregTraites & IIf(lNbreEnregTraites = 1, " enregistrement écrit", " enregistrements écrits") & " dans le fichier """ & _
                        CSV_Caracteristiques.NomFichierCsv & """.")
                End If
            ' Le résultat (texte au format CSV) doit être écrit dans un fichier CSV
            Case ECRIRE_FLUX_FICHIER
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Ecriture des données dans le fichier CSV """ & CSV_Caracteristiques.NomFichierCsv & """")
                ' Ecriture des enregistrements dans un fichier
                With FichierAdodb
                    .NomFichier = CSV_Caracteristiques.NomFichierCsv
                    .EnregistrerSous
                    .Fermer
                End With
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Compte-rendu du traitement : " & lNbreEnregTraites & IIf(lNbreEnregTraites = 1, " enregistrement écrit", " enregistrements écrits") & " dans le fichier """ & _
                    CSV_Caracteristiques.NomFichierCsv & """.")
            ' Le résultat (texte au format CSV) doit être recopié dans le presse-papiers
            Case ECRIRE_FLUX_PRESSE_PAPIERS
                ' Copie des enregistrements dans le presse-papiers
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Copier les données au format CSV dans le presse-papiers.")
                Call EcrirePressePapiers(sPressePapiers)
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Compte-rendu du traitement : " & lNbreEnregTraites & IIf(lNbreEnregTraites = 1, " enregistrement écrit", " enregistrements écrits") & " dans le presse-papiers.")
        End Select
    End If
    
    ' Si aucune erreur n'a été trouvée pendant les contrôles
    If Not bErreurTrouvee Then
        If CSV_Caracteristiques.GenererCompteRendu Then
            pCompteRendu.AjouterLigne
            pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
            pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_DESCRIPTION, Valeur:=lNbreEnregTraites & _
                IIf(lNbreEnregTraites <= 1, " enregistrement écrit", " enregistrements écrits") & " dans le " & _
                IIf(pEcrireTexteCsv = ECRIRE_FLUX_PRESSE_PAPIERS, "presse-papiers", " fichier """ & CSV_Caracteristiques.NomFichierCsv & """.")
        End If
    End If
    
    ' Ajuster le contenu du tableau structuré
    If CSV_Caracteristiques.GenererCompteRendu Then
        pCompteRendu.AutoFit
    End If
    
    ' Libérer les objets
    Set FichierAdodb = Nothing
    Set dClePrimaire = Nothing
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
    Set ptsTable = Nothing
    Set pCompteRendu = Nothing
    Set CSV_Caracteristiques = Nothing

End Sub
