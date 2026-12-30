Attribute VB_Name = "Formulaire_CSV"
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
' |  1.01   | 05/12/2026 | Ajout de la fonctionnalité OpnText pour le chargement d'un fichier CSV                        |
' |  1.04   | 24/12/2026 | Vérifier que le contrat d'interface existe dans le classeur de travail                        |
' |         |            | Séparation de la restauration des filtres et la protection de la feuille.                     |
' +---------+------------+-----------------------------------------------------------------------------------------------+

'-------------------------------------------------------------------------------------------------------------------------
' Gestion des fonctionnalités qui concernent les fichiers CSV et présentes sur le formulaire
'-------------------------------------------------------------------------------------------------------------------------

' +--------------------------------+-------------------------------------------------------------------------------------+
' | Fonction / Procédure           | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | FormImporterFichierCSV         | Importer un fichier CSV dans un fichier Excel                                       |
' | FormChargerFichierCSV          | Charger un fichier CSV dans un nouveau classeur (afin de le comparer avec une autre |
' |                                | table)                                                                              |
' | FormExporterFichierCSV         | Exporter une table d'un classeur vers un fichier CSV                                |
' | FormVerifierFichierCSV         | Vérifier le contenu d'une table (format des données, unicité des clés primaires,    |
' |                                | existence des clés étrangères)                                                      |
' | FormComparerFichiersCSV        | Comparer le contenu d'une table présente dans 2 fichiers CSV                        |
' +--------------------------------+-------------------------------------------------------------------------------------+

' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -459   | Le contrat d'interface n'existe pas dans le classeur.                                                       |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

' Nom de la feuille de travail
Global Const IMPORT_NOM_FEUILLE_TRAVAIL = "FeuilleTemporaireTravail"
Global Const IMPORT_NOM_TS_TRAVAIL = "tTableTemporaire"

'-------------------------------------------------------------------------------------------------------------------------
' Zone de communication du formulaire vers les modules
'-------------------------------------------------------------------------------------------------------------------------
Public Type ZoneCommFormCSV
    ' Nom du classeur 1
    NomClasseur1 As String
    ' Nom du classeur 2
    NomClasseur2 As String
    ' Nom de la table à traiter
    NomTable As String
    ' Nom du fichier ou répertoire à traiter
    NomFichierRepertoire As String
    ' Saisie du champ "Commence par" afin de traiter plusieurs tables
    CommencePar As String
    ' Séparateur de fichier CSV
    SeparateurCSV As SeparateurCsvEnum
    SeparateurCsvAutre As String
    ' En-tête du fichier CSV
    EnteteFichierCSV As EnteteFichierEnum
    ' Encodage du fichier
    EncodageAdodb As CharsetEnum
    ' Séparateur de lignes dans le fichier
    SeparateurLigne As LineSeparatorsEnum
    ' Indicateur de texte du fichier CSV
    IndicateurTexte As IndicateurTexteEnum
    ' Supprimer les espaces inutiles
    SupprimerEspacesInutilesDroite As Boolean
    SupprimerEspacesInutilesGauche As Boolean
    ' Séparateur des décimales des nombres
    SeparateurDecimales As SeparateurDecimalesEnum
    ' Séparateur des décimales des horodatages
    SeparDecimalesHorodatage As SeparateurDecimalesEnum
    ' Copier le résultat dans le presse-papiers ou un fichier
    EcrireContenu As EcritureFluxEnum
    ' Parser CSV
    ParserCsv As ParserCsvEnum
    ' Insérer les nouvelles ligne
    ComparaisonInserer As Boolean
    ComparaisonModifier As Boolean
    ComparaisonSupprimer As Boolean
    ComparaisonColorier As Boolean
    ' Couleur de surlignage des différences lors d'une comparaison
    CouleurSurlignage As Long
    ' Générer un compte-rendu
    GenererCompteRendu As Boolean
    ' Vérification de la liste des colonnes lors de l'importation
    VerificationListeColonnes As Boolean
End Type

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : FormImporterFichierCSV
' Rôle      : Importer un fichier CSV ou un répertoire qui contient des fichiers CSV
' Paramètre : ZoneComm -> zone de communication entre le formulaire et les modules afin de transmettre l'ensemble des saisies
' Résultat  : Fichier chargé dans le tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Public Sub FormImporterFichierCSV(ZoneComm As ZoneCommFormCSV)

    ' Tableau structuré avec le contrat d'interface
    Dim tsContratInterface As New TS_Tableau
    Dim tsListeTables As New TS_Tableau
    ' Classe pour importer un fichier CSV
    Dim ImporterCSV As New CSV_Importer
    ' Système de fichiers : permet de récupérer la liste des fichiers dans un répertoire
    Dim oSystFichiers As Scripting.FileSystemObject
    Dim sfRepertSrc As Scripting.Folder
    Dim sfFichier As Scripting.File
    ' Nom du fichier à traiter
    Dim sNomFichier As String, dListeFichier As New Dictionary, IcFichier As Long
    ' Protection de la feuille
    Dim ProtectionCI As New ProtectionState
    ' Filtres sauvegardés afin de les restaurer en fin de traitement ou si une erreur se produit
    Dim bFiltresSauvegardes As Boolean, bFeuilleDeprotegee As Boolean

    bFiltresSauvegardes = False
    bFeuilleDeprotegee = False
    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    Call InitialiserTraitement
    
    ' Vérifie que le classeur contient un onglet avec le contrat d'interface
    If Not ClasseurAvecContratInterface(Workbooks(ZoneComm.NomClasseur1)) Then
        Err.Raise -459, "Formulaire_CSV.FormExporterFichierCSV", "Le contrat d'interface n'existe pas dans le classeur """ & ZoneComm.NomClasseur1 & """."
    End If
    
    ' Déprotéger la feuille afin de pouvoir restaurer les filtres
    With ProtectionCI
        .LoadFromWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE)
        .UnprotectWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End With
    bFeuilleDeprotegee = True
    
    ' Sauvegarder les filtres de la feuille du contrat d'interface, les supprimer pendant le traitement, puis les restaurer
    With tsContratInterface
        .Init TS_CTR_INTERFACE_NOM, TS_CTR_INTERFACE_NOM_TABLE, Workbooks(ZoneComm.NomClasseur1), TS_CTR_INTERFACE_NOM_FEUILLE
        ' Sauvegarder les filtres, puis les supprimer. Si des filtres sont appliqués alors les mauvaises cellules seront modifiées
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    With tsListeTables
        .Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, Workbooks(ZoneComm.NomClasseur1), TS_CTR_INTERFACE_NOM_FEUILLE
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    bFiltresSauvegardes = True
    
    ' Préparer l'importation
    With ImporterCSV
        ' Nom du classeur cible
        .NomClasseur = ZoneComm.NomClasseur1
        ' Nom de table commence par ...
        If ZoneComm.CommencePar <> "" Then
            .CommencePar = ZoneComm.CommencePar
        End If
        ' Séparateur du fichier CSV
        .SeparateurCSV = ZoneComm.SeparateurCSV
        If ZoneComm.SeparateurCSV = CSV_SEPARATEUR_AUTRE Then
            .SeparateurCsvAutre = ZoneComm.SeparateurCsvAutre
        End If
        ' En-tête présent (avec le nom de la table, le nom des colonnes, les 2)
        .EnteteFichierCSV = ZoneComm.EnteteFichierCSV
        ' Encodage du fichier CSV
        .EncodageAdodb = ZoneComm.EncodageAdodb
        ' Séparateur de fin de ligne
        .SeparateurLigne = ZoneComm.SeparateurLigne
        ' Indicateur de texte
        .IndicateurTexte = ZoneComm.IndicateurTexte
        ' Suppression des espaces inutiles
        .SupprimerEspacesInutilesDroite = ZoneComm.SupprimerEspacesInutilesDroite
        .SupprimerEspacesInutilesGauche = ZoneComm.SupprimerEspacesInutilesGauche
        ' Séparateur des décimales
        .SeparateurDecimales = ZoneComm.SeparateurDecimales
        .SeparDecimalesHorodatage = ZoneComm.SeparDecimalesHorodatage
        ' Générer un compte-rendu d'exécution
        .GenererCompteRendu = ZoneComm.GenererCompteRendu
        ' Vérifier la liste des colonnes (si oui alors au premier écart trouvé le traitement s'arrête)
        .VerificationListeColonnes = ZoneComm.VerificationListeColonnes
        If ZoneComm.CommencePar <> "" Then
            ' Rechercher tous les fichiers du répertoire
            ' Déclaration des objets
            Set oSystFichiers = CreateObject("Scripting.FileSystemObject")
            Set sfRepertSrc = oSystFichiers.GetFolder(ZoneComm.NomFichierRepertoire)
            ' Boucle sur tous les fichiers du répertoire
            IcFichier = 0
            For Each sfFichier In sfRepertSrc.Files
                sNomFichier = sfFichier.path
                ' si l'extension correspond à un Fichier CSV
                If StrComp(ExtensionFichier(sNomFichier), "csv") = 0 Then
                    IcFichier = IcFichier + 1
                    dListeFichier.Add IcFichier, sNomFichier
                End If
            Next sfFichier
            If dListeFichier.Count = 0 Then
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Le répertoire """ & ZoneComm.NomFichierRepertoire & """ ne contient pas de fichiers CSV.")
            Else
                For IcFichier = 1 To dListeFichier.Count
                    Formulaire.AfficherTexte ("-------------------------------------------------------------------------------------------------")
                    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Traitement du fichier " & dListeFichier(IcFichier) & " [" & IcFichier & "/" & dListeFichier.Count & "].")
                    ' Nom du fichier à importer
                    .NomFichierCsv = dListeFichier(IcFichier)
                    ' Réinitialise le nom de la table (qui est présent dans le fichier CSV et par conséquent pas connu d'avance)
                    .InitaliserNomTable
                    ' Traitement d'importation
                    On Error Resume Next
                    If ZoneComm.ParserCsv = CSV_PARSER_SPLIT Then
                        .ImporterFichierCSV
                    Else
                        .OpenTextFile
                    End If
                    ' Afficher une erreur si le tableau structuré ou le contrat d'interface de la table n'existe pas dans le classeur
                    ' Le traitement doit se poursuivre si une erreur se produit pendant l'importation d'un fichier CSV.
                    Select Case Err.Number
                        Case 0
                        ' La table présente dans le fichier CSV n'existe pas dans le classeur (soit absente du contrat d'interface, soit table non créée)
                        Case -400, -504, -542
                            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " " & Err.Description)
                        ' Autre erreur, le message est affiché
                        Case Else
                            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
                                " Un grain de sable s'est glissé dans la mécanique bien huilée d'importation d'un fichier CSV." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
                                "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description)
                    End Select
                    Err.Clear
                    On Error GoTo 0
                Next IcFichier
            End If
        Else
            ' Nom du fichier à importer
            .NomFichierCsv = ZoneComm.NomFichierRepertoire
            .NomTable = ZoneComm.NomTable
            .Alias = AliasTable(ZoneComm.NomTable, ZoneComm.NomClasseur1)
            ' Traitement d'importation
            If ZoneComm.ParserCsv = CSV_PARSER_SPLIT Then
                .ImporterFichierCSV
            Else
                .OpenTextFile
            End If
        End If
    End With

    ' Restaurer les filtres
    tsContratInterface.RestaurerFiltres
    tsListeTables.RestaurerFiltres
    
    ' Protéger de nouveau la feuille
    ProtectionCI.ApplyToWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    
    Call TerminerTraitement
    ' Libère proprement les objets internes
    Set ImporterCSV = Nothing
    Set dListeFichier = Nothing
    Set tsContratInterface = Nothing
    Set tsListeTables = Nothing
    
    Exit Sub
    
    ' Gestion des erreurs
Dysfonctionnement:
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
        " Un grain de sable s'est glissé dans la mécanique bien huilée d'importation d'un fichier CSV." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
        "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description)
    Formulaire.AfficherTexteComplet
        
    ' Désactiver l'interception des erreurs afin d'éviter une boucle infinie, le traitement doit se poursuivre jusqu'à sa fin
    On Error Resume Next

    ' Restaurer les filtres
    If bFiltresSauvegardes Then
        tsContratInterface.RestaurerFiltres
        tsListeTables.RestaurerFiltres
    End If
    If bFeuilleDeprotegee Then
        ' Protéger de nouveau la feuille
        ProtectionCI.ApplyToWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End If
    
    ' Si une feuille temporaire de travail a été créée
    If EstFeuilleExistante(Workbooks(ZoneComm.NomClasseur1), IMPORT_NOM_FEUILLE_TRAVAIL) Then
        Dim bDisplayAlerts As Boolean
        bDisplayAlerts = Application.DisplayAlerts
        Application.DisplayAlerts = False
        Workbooks(ZoneComm.NomClasseur1).Worksheets(IMPORT_NOM_FEUILLE_TRAVAIL).Delete
        Application.DisplayAlerts = bDisplayAlerts
    End If
    
    Call TerminerTraitement
    
    Set ImporterCSV = Nothing
    Set dListeFichier = Nothing
    Set tsContratInterface = Nothing
    Set tsListeTables = Nothing
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : AliasTable
' Rôle      : Retourne l'alias d'une table
' Paramètre : NomTable -> Nom de la table dont on veut connaitre l'alias
' Résultat  : Alias de la table s'il existe sinon blanc
'-------------------------------------------------------------------------------------------------------------------------
Private Function AliasTable(NomTable As String, NomClasseur As String) As String

    Dim tsListeTables As New TS_Tableau, xlRow As TS_Ligne
    
    tsListeTables.Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, Workbooks(NomClasseur), TS_CTR_INTERFACE_NOM_FEUILLE
    Set xlRow = tsListeTables.LigneParIndex(NomTable)
    If tsListeTables.LigneNonTrouvee Then
        AliasTable = ""
    Else
        AliasTable = xlRow.ColumnByName(TS_LISTE_TABLES_ALIAS).Value
    End If
    Set tsListeTables = Nothing
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : FormChargerFichierCSV
' Rôle      : Charger un fichier CSV dans un nouveau classeur
' Paramètre : ZoneComm -> zone de communication entre le formulaire et les modules afin de transmettre l'ensemble des saisies
' Résultat  : Fichier CSV chargé dans un nouveau classeur
'-------------------------------------------------------------------------------------------------------------------------
Public Sub FormChargerFichierCSV(ZoneComm As ZoneCommFormCSV)

    ' Tableau structuré avec le contrat d'interface
    Dim tsContratInterface As New TS_Tableau
    Dim tsListeTables As New TS_Tableau
    Dim ImporterCSV As New CSV_Importer, ContratInterfaceCSV As New CSV_Contrat_Interface
    Dim wbNouveauClasseur As Workbook, wsFeuilleCSV As Worksheet
    Dim sNomTable As String
    Dim ListeColonnes As Collection, IcCol As Long, IcDernCol As Long
    ' Protection de la feuille
    Dim ProtectionCI As New ProtectionState
    ' Filtres sauvegardés afin de les restaurer en fin de traitement ou si une erreur se produit
    Dim bFiltresSauvegardes As Boolean, bFeuilleDeprotegee As Boolean

    bFiltresSauvegardes = False
    bFeuilleDeprotegee = False
    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    Call InitialiserTraitement
    
    ' Vérifie que le classeur contient un onglet avec le contrat d'interface
    If Not ClasseurAvecContratInterface(Workbooks(ZoneComm.NomClasseur1)) Then
        Err.Raise -459, "Formulaire_CSV.FormExporterFichierCSV", "Le contrat d'interface n'existe pas dans le classeur """ & ZoneComm.NomClasseur1 & """."
    End If
    
    ' Déprotéger la feuille afin de pouvoir restaurer les filtres
    With ProtectionCI
        .LoadFromWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE)
        .UnprotectWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End With
    bFeuilleDeprotegee = True
    
    ' Sauvegarder les filtres de la feuille du contrat d'interface, les supprimer pendant le traitement, puis les restaurer
    With tsContratInterface
        .Init TS_CTR_INTERFACE_NOM, TS_CTR_INTERFACE_NOM_TABLE, Workbooks(ZoneComm.NomClasseur1), TS_CTR_INTERFACE_NOM_FEUILLE
        ' Sauvegarder les filtres, puis les supprimer. Si des filtres sont appliqués alors les mauvaises cellules seront modifiées
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    With tsListeTables
        .Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, Workbooks(ZoneComm.NomClasseur1), TS_CTR_INTERFACE_NOM_FEUILLE
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    bFiltresSauvegardes = True
    
    ' Récupère le nom de la table
    sNomTable = ZoneComm.NomTable
    
    ' Créer le nouveau classeur
    Set wbNouveauClasseur = Workbooks.Add
    Set wsFeuilleCSV = wbNouveauClasseur.Worksheets(1)
    With wsFeuilleCSV
        .Name = Left$(sNomTable, 31)
        ' Remplir la ligne d'en-tête de l'onglet
        .Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_LIB_TABLE).Value = CI_LIBELLE_NOM_TABLE
        .Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_NOM_TABLE).Value = sNomTable
    End With
    
    ' Ouvre le contrat d'interface afin de récupérer le nombre de colonnes
    ContratInterfaceCSV.Classeur = Workbooks(ZoneComm.NomClasseur1)
    ContratInterfaceCSV.NomTableauStructureCI = TS_CTR_INTERFACE_NOM
    ContratInterfaceCSV.NomTable = sNomTable
    
    ' Ajoute le nom des colonnes dans la feuille
    Set ListeColonnes = ContratInterfaceCSV.ListeColonnes
    IcDernCol = ListeColonnes.Count
    For IcCol = 1 To IcDernCol
        wsFeuilleCSV.Cells(CI_NUMERO_LIGNE_NOM_COLONNE, IcCol).Value = ListeColonnes.Item(IcCol)
    Next IcCol
    
    ' Crée le tableau structuré qui contiendra la table
    Call CreerTS(wsFeuilleCSV, CI_NUMERO_LIGNE_NOM_COLONNE, IcDernCol, sNomTable)
    
    ' Préparer le chargement du fichier
    With ImporterCSV
        ' Nom du classeur cible
        .NomClasseur = wbNouveauClasseur.Name
        ' Nom du classeur qui contient le contrat d'interface
        .NomClasseurContratInterface = ZoneComm.NomClasseur1
        ' Séparateur du fichier CSV
        .SeparateurCSV = ZoneComm.SeparateurCSV
        If ZoneComm.SeparateurCSV = CSV_SEPARATEUR_AUTRE Then
            .SeparateurCsvAutre = ZoneComm.SeparateurCsvAutre
        End If
        ' En-tête du fichier CSV
        .EnteteFichierCSV = ZoneComm.EnteteFichierCSV
        ' Encodage du fichier CSV
        .EncodageAdodb = ZoneComm.EncodageAdodb
        ' Séparateur de fin de ligne
        .SeparateurLigne = ZoneComm.SeparateurLigne
        ' Indicateur de texte
        .IndicateurTexte = ZoneComm.IndicateurTexte
        ' Suppression des espaces inutiles
        .SupprimerEspacesInutilesDroite = ZoneComm.SupprimerEspacesInutilesDroite
        .SupprimerEspacesInutilesGauche = ZoneComm.SupprimerEspacesInutilesGauche
        ' Séparateur des décimales
        .SeparateurDecimales = ZoneComm.SeparateurDecimales
        .SeparDecimalesHorodatage = ZoneComm.SeparDecimalesHorodatage
        ' Nom du fichier à importer
        .NomFichierCsv = ZoneComm.NomFichierRepertoire
        .NomTable = ZoneComm.NomTable
        .Alias = AliasTable(ZoneComm.NomTable, ZoneComm.NomClasseur1)
        ' Traitement d'importation
        ' <V1.01>
        If ZoneComm.ParserCsv = CSV_PARSER_SPLIT Then
            .ImporterFichierCSV
        Else
            .OpenTextFile
        End If
        ' </V1.01>
    End With
    
    ' Restaurer les filtres
    tsContratInterface.RestaurerFiltres
    tsListeTables.RestaurerFiltres
    
    ' Protéger de nouveau la feuille
    ProtectionCI.ApplyToWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    
    Call TerminerTraitement
    Set ImporterCSV = Nothing
    Set ContratInterfaceCSV = Nothing
    Set tsContratInterface = Nothing
    Set tsListeTables = Nothing
    
    Exit Sub
    
    ' Gestion des erreurs
Dysfonctionnement:
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
        " Un grain de sable s'est glissé dans la mécanique bien huilée de chargement d'un fichier CSV." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
        "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description)
    Formulaire.AfficherTexteComplet
    
    ' Désactiver l'interception des erreurs afin d'éviter une boucle infinie, le traitement doit se poursuivre jusqu'à sa fin
    On Error Resume Next

    ' Restaurer les filtres
    If bFiltresSauvegardes Then
        tsContratInterface.RestaurerFiltres
        tsListeTables.RestaurerFiltres
    End If
    If bFeuilleDeprotegee Then
        ' Protéger de nouveau la feuille
        ProtectionCI.ApplyToWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End If
    
    Call TerminerTraitement
    
    Set ImporterCSV = Nothing
    Set ContratInterfaceCSV = Nothing
    Set tsContratInterface = Nothing
    Set tsListeTables = Nothing
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : FormExporterFichierCSV
' Rôle      : Exporter un fichier CSV ou une liste de fichiers CSV qui commencent par une saisie
' Paramètre : ZoneComm -> zone de communication entre le formulaire et les modules afin de transmettre l'ensemble des saisies
' Résultat  : Contenu du tableau structuré écrit dans un fichier CSV
'-------------------------------------------------------------------------------------------------------------------------
Public Sub FormExporterFichierCSV(ZoneComm As ZoneCommFormCSV)

    ' Tableau structuré avec le contrat d'interface
    Dim tsContratInterface As New TS_Tableau
    Dim ExporterCSV As New CSV_Exporter, sRepertoire As String
    Dim tsListeTables As New TS_Tableau, lLigTs As Long, sNomTable As String
    Dim dListeTable As New Dictionary, IcTable As Long
    ' Protection de la feuille
    Dim ProtectionCI As New ProtectionState
    ' Filtres sauvegardés afin de les restaurer en fin de traitement ou si une erreur se produit
    Dim bFiltresSauvegardes As Boolean, bFeuilleDeprotegee As Boolean

    bFiltresSauvegardes = False
    bFeuilleDeprotegee = False
    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    Call InitialiserTraitement
    
    ' Vérifie que le classeur contient un onglet avec le contrat d'interface
    If Not ClasseurAvecContratInterface(Workbooks(ZoneComm.NomClasseur1)) Then
        Err.Raise -459, "Formulaire_CSV.FormExporterFichierCSV", "Le contrat d'interface n'existe pas dans le classeur """ & ZoneComm.NomClasseur1 & """."
    End If
    
    ' Déprotéger la feuille afin de pouvoir restaurer les filtres
    With ProtectionCI
        .LoadFromWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE)
        .UnprotectWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End With
    bFeuilleDeprotegee = True
    
    ' Sauvegarder les filtres de la feuille du contrat d'interface, les supprimer pendant le traitement, puis les restaurer
    With tsContratInterface
        .Init TS_CTR_INTERFACE_NOM, TS_CTR_INTERFACE_NOM_TABLE, Workbooks(ZoneComm.NomClasseur1), TS_CTR_INTERFACE_NOM_FEUILLE
        ' Sauvegarder les filtres, puis les supprimer. Si des filtres sont appliqués alors les mauvaises cellules seront modifiées
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    With tsListeTables
        .Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, Workbooks(ZoneComm.NomClasseur1), TS_CTR_INTERFACE_NOM_FEUILLE
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    bFiltresSauvegardes = True
    
    ' Préparer l'Exportation
    With ExporterCSV
        .EcrireTexteCsv = ZoneComm.EcrireContenu
        ' Nom du classeur source
        .NomClasseur = ZoneComm.NomClasseur1
        ' Séparateur du fichier CSV
        .SeparateurCSV = ZoneComm.SeparateurCSV
        If ZoneComm.SeparateurCSV = CSV_SEPARATEUR_AUTRE Then
            .SeparateurCsvAutre = ZoneComm.SeparateurCsvAutre
        End If
        ' En-tête présent (avec le nom de la table, le nom des colonnes, les 2)
        .EnteteFichierCSV = ZoneComm.EnteteFichierCSV
        ' Encodage du fichier CSV
        .Encodage = ZoneComm.EncodageAdodb
        ' Séparateur de fin de ligne
        .SeparateurLigne = ZoneComm.SeparateurLigne
        ' Indicateur de texte
        .IndicateurTexte = ZoneComm.IndicateurTexte
        ' Suppression des espaces inutiles
        .SupprimerEspacesInutilesDroite = ZoneComm.SupprimerEspacesInutilesDroite
        .SupprimerEspacesInutilesGauche = ZoneComm.SupprimerEspacesInutilesGauche
       ' Séparateur des décimales
        .SeparateurDecimales = ZoneComm.SeparateurDecimales
        .SeparDecimalesHorodatage = ZoneComm.SeparDecimalesHorodatage
        ' Générer un compte-rendu
        .GenererCompteRendu = ZoneComm.GenererCompteRendu
        If ZoneComm.CommencePar <> "" Then
            sRepertoire = ZoneComm.NomFichierRepertoire
            ' Pour chaque table présente dans la liste, on filtre le nom qui commence par la chaine saisie
            IcTable = 0
            For lLigTs = 1 To tsListeTables.ListObject.ListRows.Count
                sNomTable = tsListeTables.LigneParPosition(lLigTs).ColumnByName(TS_LISTE_TABLES_NOM_TABLE).Value
                If sNomTable Like ZoneComm.CommencePar & "*" Then
                    IcTable = IcTable + 1
                    dListeTable(IcTable) = sNomTable
                End If
            Next lLigTs
            If dListeTable.Count = 0 Then
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Aucun nom de table ne commence par """ & ZoneComm.CommencePar & """.")
            Else
                ' Pour chaque table sélectionnée
                For IcTable = 1 To dListeTable.Count
                    sNomTable = dListeTable(IcTable)
                    Formulaire.AfficherTexte ("-------------------------------------------------------------------------------------------------")
                    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Traitement de la table " & sNomTable & " [" & IcTable & "/" & dListeTable.Count & "]")
                    ' Nom du fichier CSV
                    .NomFichierCsv = sRepertoire & sNomTable & ".csv"
                    ' Traitement d'Exportation
                    On Error Resume Next
                    .NomTable = sNomTable
                    .Alias = AliasTable(sNomTable, ZoneComm.NomClasseur1)
                    ' Afficher une erreur si le tableau structuré ou le contrat d'interface de la table n'existe pas dans le classeur
                    Select Case Err.Number
                        Case 0
                            .ExporterFichierCSV
                            If Err.Number <> 0 Then
                                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
                                    " Un grain de sable s'est glissé dans la mécanique bien huilée d'exportation d'un fichier CSV." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
                                    "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description)
                            End If
                        Case -400, -504
                            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " " & Err.Description)
                        Case Else
                            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
                                " Un grain de sable s'est glissé dans la mécanique bien huilée d'exportation d'un fichier CSV." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
                                "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description)
                    End Select
                    Err.Clear
                    On Error GoTo 0
                Next IcTable
            End If
        Else
            If ZoneComm.EcrireContenu <> ECRIRE_FLUX_PRESSE_PAPIERS Then
                ' Nom du fichier CSV
                .NomFichierCsv = ZoneComm.NomFichierRepertoire
            End If
            .NomTable = ZoneComm.NomTable
            .Alias = AliasTable(ZoneComm.NomTable, ZoneComm.NomClasseur1)
            ' Traitement d'Exportation
            .ExporterFichierCSV
        End If
    End With

    ' Restaurer les filtres
    tsContratInterface.RestaurerFiltres
    tsListeTables.RestaurerFiltres
    
    ' Protéger de nouveau la feuille
    ProtectionCI.ApplyToWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    
    Call TerminerTraitement
    Set ExporterCSV = Nothing
    Set dListeTable = Nothing
    Set tsContratInterface = Nothing
    Set tsListeTables = Nothing
    
    Exit Sub
    
    ' Gestion des erreurs
Dysfonctionnement:
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
        " Un grain de sable s'est glissé dans la mécanique bien huilée d'exportation dans un fichier CSV." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
        "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description)
    Formulaire.AfficherTexteComplet
    
    ' Désactiver l'interception des erreurs afin d'éviter une boucle infinie, le traitement doit se poursuivre jusqu'à sa fin
    On Error Resume Next

    ' Restaurer les filtres
    If bFiltresSauvegardes Then
        tsContratInterface.RestaurerFiltres
        tsListeTables.RestaurerFiltres
    End If
    If bFeuilleDeprotegee Then
        ' Protéger de nouveau la feuille
        ProtectionCI.ApplyToWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End If
    
    Call TerminerTraitement
    
    Set ExporterCSV = Nothing
    Set tsContratInterface = Nothing
    Set tsListeTables = Nothing
    Set dListeTable = Nothing
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : FormVerifierFichierCSV
' Rôle      : Vérifier une table CSV
' Paramètre : ZoneComm -> zone de communication entre le formulaire et les modules afin de transmettre l'ensemble des saisies
' Résultat  : Compte Rendu de vérification généré
'-------------------------------------------------------------------------------------------------------------------------
Public Sub FormVerifierFichierCSV(ZoneComm As ZoneCommFormCSV)

    ' Tableau structuré avec le contrat d'interface
    Dim tsContratInterface As New TS_Tableau
    Dim VerifierCSV As New CSV_Verifier_Table
    Dim tsListeTables As New TS_Tableau, lLigTs As Long, sNomTable As String
    Dim dListeTable As New Dictionary, IcTable As Long
    ' Protection de la feuille
    Dim ProtectionCI As New ProtectionState
    ' Filtres sauvegardés afin de les restaurer en fin de traitement ou si une erreur se produit
    Dim bFiltresSauvegardes As Boolean, bFeuilleDeprotegee As Boolean

    bFiltresSauvegardes = False
    bFeuilleDeprotegee = False
    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    Call InitialiserTraitement
    
    ' Vérifie que le classeur contient un onglet avec le contrat d'interface
    If Not ClasseurAvecContratInterface(Workbooks(ZoneComm.NomClasseur1)) Then
        Err.Raise -459, "Formulaire_CSV.FormExporterFichierCSV", "Le contrat d'interface n'existe pas dans le classeur """ & ZoneComm.NomClasseur1 & """."
    End If
    
    ' Déprotéger la feuille afin de pouvoir restaurer les filtres
    With ProtectionCI
        .LoadFromWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE)
        .UnprotectWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End With
    bFeuilleDeprotegee = True
    
    ' Sauvegarder les filtres de la feuille du contrat d'interface, les supprimer pendant le traitement, puis les restaurer
    With tsContratInterface
        .Init TS_CTR_INTERFACE_NOM, TS_CTR_INTERFACE_NOM_TABLE, Workbooks(ZoneComm.NomClasseur1), TS_CTR_INTERFACE_NOM_FEUILLE
        ' Sauvegarder les filtres, puis les supprimer. Si des filtres sont appliqués alors les mauvaises cellules seront modifiées
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    With tsListeTables
        .Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, Workbooks(ZoneComm.NomClasseur1), TS_CTR_INTERFACE_NOM_FEUILLE
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    bFiltresSauvegardes = True
    
    ' Préparer la vérification
    With VerifierCSV
        ' Nom du classeur source
        .NomClasseur = ZoneComm.NomClasseur1
        ' Séparateur du fichier CSV
        .SeparateurCSV = ZoneComm.SeparateurCSV
        If ZoneComm.SeparateurCSV = CSV_SEPARATEUR_AUTRE Then
            .SeparateurCsvAutre = ZoneComm.SeparateurCsvAutre
        End If
        ' Suppression des espaces inutiles
        .SupprimerEspacesInutilesDroite = ZoneComm.SupprimerEspacesInutilesDroite
        .SupprimerEspacesInutilesGauche = ZoneComm.SupprimerEspacesInutilesGauche
        If ZoneComm.CommencePar <> "" Then
            ' Pour chaque table présente dans la liste, on filtre le nom qui commence par la chaine saisie
            IcTable = 0
            For lLigTs = 1 To tsListeTables.ListObject.ListRows.Count
                sNomTable = tsListeTables.LigneParPosition(lLigTs).ColumnByName(TS_LISTE_TABLES_NOM_TABLE).Value
                If sNomTable Like ZoneComm.CommencePar & "*" Then
                    IcTable = IcTable + 1
                    dListeTable(IcTable) = sNomTable
                End If
            Next lLigTs
            If dListeTable.Count = 0 Then
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Aucun nom de table ne commence par """ & ZoneComm.CommencePar & """.")
            Else
                ' Pour chaque table sélectionnée
                For IcTable = 1 To dListeTable.Count
                    sNomTable = dListeTable(IcTable)
                    Formulaire.AfficherTexte ("-------------------------------------------------------------------------------------------------")
                    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Traitement de la table " & sNomTable & " [" & IcTable & "/" & dListeTable.Count & "]")
                    ' Traitement de vérification de la table
                    .NomTable = sNomTable
                    .VerifierTable
                Next IcTable
            End If
        Else
            .NomTable = ZoneComm.NomTable
            ' Traitement de vérification
            .VerifierTable
        End If
    End With

    ' Restaurer les filtres
    tsContratInterface.RestaurerFiltres
    tsListeTables.RestaurerFiltres
    
    ' Protéger de nouveau la feuille
    ProtectionCI.ApplyToWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    
    Call TerminerTraitement
    Set VerifierCSV = Nothing
    Set tsListeTables = Nothing
    Set tsContratInterface = Nothing
    Set dListeTable = Nothing
    
    Exit Sub
    
    ' Gestion des erreurs
Dysfonctionnement:
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
        " Un grain de sable s'est glissé dans la mécanique bien huilée de vérification d'une table." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
        "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description)
    Formulaire.AfficherTexteComplet
    
    ' Désactiver l'interception des erreurs afin d'éviter une boucle infinie, le traitement doit se poursuivre jusqu'à sa fin
    On Error Resume Next

    ' Restaurer les filtres
    If bFiltresSauvegardes Then
        tsContratInterface.RestaurerFiltres
        tsListeTables.RestaurerFiltres
    End If
    If bFeuilleDeprotegee Then
        ' Protéger de nouveau la feuille
        ProtectionCI.ApplyToWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End If
    
    Call TerminerTraitement
    
    Set VerifierCSV = Nothing
    Set tsListeTables = Nothing
    Set tsContratInterface = Nothing
    Set dListeTable = Nothing
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : FormComparerFichiersCSV
' Rôle      : Comparer les contenu d'une table CSV dans 2 fichiers distincts
' Paramètre : ZoneComm -> zone de communication entre le formulaire et les modules afin de transmettre l'ensemble des saisies
' Résultat  : Compte rendu de comparaison généré
'-------------------------------------------------------------------------------------------------------------------------
Public Sub FormComparerFichiersCSV(ZoneComm As ZoneCommFormCSV)

    ' Tableau structuré avec le contrat d'interface
    Dim tsContratInterface As New TS_Tableau
    ' Liste des tables
    Dim tsListeTables As New TS_Tableau, lLigTs As Long, sNomTable As String
    Dim sNomClasseur As String
    Dim ComparerCSV As New CSV_Comparer
    Dim dListeTable As New Dictionary, IcTable As Long
    ' Protection de la feuille
    Dim ProtectionCI As New ProtectionState
    ' Filtres sauvegardés afin de les restaurer en fin de traitement ou si une erreur se produit
    Dim bFiltresSauvegardes As Boolean, bFeuilleDeprotegee As Boolean

    bFiltresSauvegardes = False
    bFeuilleDeprotegee = False
    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    Call InitialiserTraitement
    
    ' Vérifie que le classeur contient un onglet avec le contrat d'interface
    If ClasseurAvecContratInterface(Workbooks(ZoneComm.NomClasseur1)) Then
        sNomClasseur = ZoneComm.NomClasseur1
    ElseIf ClasseurAvecContratInterface(Workbooks(ZoneComm.NomClasseur2)) Then
        sNomClasseur = ZoneComm.NomClasseur2
    Else
        Err.Raise -459, "Formulaire_CSV.FormComparerFichiersCSV", "Le contrat d'interface n'existe pas dans les 2 classeurs."
    End If
    
    ' Déprotéger la feuille afin de pouvoir restaurer les filtres
    With ProtectionCI
        .LoadFromWorksheet Workbooks(sNomClasseur).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE)
        .UnprotectWorksheet Workbooks(sNomClasseur).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End With
    bFeuilleDeprotegee = True
    
    ' Sauvegarder les filtres de la feuille du contrat d'interface, les supprimer pendant le traitement, puis les restaurer
    With tsContratInterface
        .Init TS_CTR_INTERFACE_NOM, TS_CTR_INTERFACE_NOM_TABLE, Workbooks(sNomClasseur), TS_CTR_INTERFACE_NOM_FEUILLE
        ' Sauvegarder les filtres, puis les supprimer. Si des filtres sont appliqués alors les mauvaises cellules seront modifiées
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    With tsListeTables
        .Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, Workbooks(sNomClasseur), TS_CTR_INTERFACE_NOM_FEUILLE
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    bFiltresSauvegardes = True
    
    ' Préparer la vérification
    With ComparerCSV
        ' Nom du classeur source
        .NomClasseur1 = ZoneComm.NomClasseur1
        ' Nom du classeur source
        .NomClasseur2 = ZoneComm.NomClasseur2
        ' Suppression des espaces inutiles
        .SupprimerEspacesInutilesDroite = ZoneComm.SupprimerEspacesInutilesDroite
        .SupprimerEspacesInutilesGauche = ZoneComm.SupprimerEspacesInutilesGauche
        ' options de comparaison
        .ModifierValeur = ZoneComm.ComparaisonModifier
        .InsererLignesManquantes = ZoneComm.ComparaisonInserer
        .ColorierDifferences = ZoneComm.ComparaisonColorier
        .SupprimerLignesSupplementaires = ZoneComm.ComparaisonSupprimer
        .CouleurSurlignage = ZoneComm.CouleurSurlignage
        If ZoneComm.CommencePar <> "" Then
            ' Pour chaque table présente dans la liste, on filtre le nom qui commence par la chaine saisie
            IcTable = 0
            For lLigTs = 1 To tsListeTables.ListObject.ListRows.Count
                sNomTable = tsListeTables.LigneParPosition(lLigTs).ColumnByName(TS_LISTE_TABLES_NOM_TABLE).Value
                If sNomTable Like ZoneComm.CommencePar & "*" Then
                    IcTable = IcTable + 1
                    dListeTable(IcTable) = sNomTable
                End If
            Next lLigTs
            If dListeTable.Count = 0 Then
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Aucun nom de table ne commence par """ & ZoneComm.CommencePar & """.")
            Else
                ' Pour chaque table sélectionnée
                For IcTable = 1 To dListeTable.Count
                    sNomTable = dListeTable(IcTable)
                    Formulaire.AfficherTexte ("-------------------------------------------------------------------------------------------------")
                    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Traitement de la table " & sNomTable & " [" & IcTable & "/" & dListeTable.Count & "]")
                    ' Intercepter les erreurs afin de poursuivre le traitement si une table n'existe pas dans un classeur
                    On Error Resume Next
                    ' Traitement de vérification de la table
                    .NomTable = sNomTable
                    If Err.Number <> 0 Then
                        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
                            " Un grain de sable s'est glissé dans la mécanique bien huilée de comparaison de tables." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
                            "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & vbCrLf & Err.Description)
                        On Error GoTo 0
                    Else
                        On Error GoTo 0
                        .ComparerTable
                    End If
                Next IcTable
            End If
        Else
            .NomTable = ZoneComm.NomTable
            ' Traitement de comparaison
            .ComparerTable
        End If
    End With

    ' Restaurer les filtres
    tsContratInterface.RestaurerFiltres
    tsListeTables.RestaurerFiltres
    
    ' Protéger de nouveau la feuille
    ProtectionCI.ApplyToWorksheet Workbooks(sNomClasseur).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    
    Call TerminerTraitement
    Set ComparerCSV = Nothing
    Set tsContratInterface = Nothing
    Set tsListeTables = Nothing
    Set dListeTable = Nothing
    
    Exit Sub
    
    ' Gestion des erreurs
Dysfonctionnement:
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
        " Un grain de sable s'est glissé dans la mécanique bien huilée de comparaison de tables." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
        "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description)
    Formulaire.AfficherTexteComplet
    
    ' Désactiver l'interception des erreurs afin d'éviter une boucle infinie, le traitement doit se poursuivre jusqu'à sa fin
    On Error Resume Next

    ' Restaurer les filtres
    If bFiltresSauvegardes Then
        tsContratInterface.RestaurerFiltres
        tsListeTables.RestaurerFiltres
    End If
    If bFeuilleDeprotegee Then
        ' Protéger de nouveau la feuille
        ProtectionCI.ApplyToWorksheet Workbooks(sNomClasseur).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End If
    
    Call TerminerTraitement
    
    Set ComparerCSV = Nothing
    Set tsContratInterface = Nothing
    Set tsListeTables = Nothing
    Set dListeTable = Nothing
    
End Sub
