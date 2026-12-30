Attribute VB_Name = "Formulaire_SQL"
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
' |  1.04   | 24/12/2026 | Vérifier que le contrat d'interface existe dans le classeur de travail                        |
' |         |            | Séparation de la restauration des filtres et la protection de la feuille.                     |
' +---------+------------+-----------------------------------------------------------------------------------------------+

'-------------------------------------------------------------------------------------------------------------------------
' Gestion des fonctionnalités qui concernent les requêtes SQL et présentes sur le formulaire
'-------------------------------------------------------------------------------------------------------------------------

' +--------------------------------+-------------------------------------------------------------------------------------+
' | Fonction / Procédure           | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | FormExporterRequeteSQL         | Exporter une table d'un classeur vers une requête SQL                               |
' | FormVerifierRequeteSQL         | Vérifier le contenu d'une table (format des données, unicité des clés primaires,    |
' |                                | existence des clés étrangères)                                                      |
' | FormVerifierRequeteSQL         | Utilitaire de génération d'une requête SQL d'insertion à partir d'un Select         |
' +--------------------------------+-------------------------------------------------------------------------------------+

' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -459   | Le contrat d'interface n'existe pas dans le classeur.                                                       |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

'-------------------------------------------------------------------------------------------------------------------------
' Zone de communication du formulaire vers les modules
'-------------------------------------------------------------------------------------------------------------------------
Public Type ZoneCommFormSQL
    ' Nom du classeur 1
    NomClasseur1 As String
    ' Nom de la table à traiter
    NomTable As String
    ' Nom du fichier ou répertoire à traiter
    NomFichierRepertoire As String
    ' Saisie du champ "Commence par" afin de traiter plusieurs tables
    CommencePar As String
    ' Encodage du fichier
    Encodage As CharsetEnum
    ' Séparateur de lignes dans le fichier
    SeparateurLigne As LineSeparatorsEnum
    ' Supprimer les espaces inutiles
    SupprimerEspacesInutilesDroite As Boolean
    SupprimerEspacesInutilesGauche As Boolean
    ' Copier le résultat dans le presse-papiers ou un fichier
    EcrireContenu As EcritureFluxEnum
    ' Générer un compte-rendu
    GenererCompteRendu As Boolean
End Type

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : FormExporterRequeteSQL
' Rôle      : Exporter des données dans une requête SQL d'insertion
' Paramètre : ZoneComm -> zone de communication entre le formulaire et les modules afin de transmettre l'ensemble des saisies
' Résultat  : Contenu du tableau structuré écrit dans une requête SQL
'-------------------------------------------------------------------------------------------------------------------------
Public Sub FormExporterRequeteSQL(ZoneComm As ZoneCommFormSQL)

    ' Tableau structuré avec le contrat d'interface
    Dim tsContratInterface As New TS_Tableau
    Dim ExporterSQL As New SQL_Exporter, sRepertoire As String, sNomFichier As String
    Dim tsListeTables As New TS_Tableau, lLigTs As Long, sNomTable As String
    Dim IcTable As Long, dListeTable As New Dictionary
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
        Err.Raise -459, "Formulaire_SQL.FormExporterRequeteSQL", "Le contrat d'interface n'existe pas dans le classeur """ & ZoneComm.NomClasseur1 & """."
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
    
    ' Préparer l'exportation
    With ExporterSQL
        .EcrireRequeteSQL = ZoneComm.EcrireContenu
        ' Nom du classeur source
        .NomClasseur = ZoneComm.NomClasseur1
        ' Encodage du fichier
        .Encodage = ZoneComm.Encodage
        ' Séparateur de fin de ligne
        .SeparateurLigne = ZoneComm.SeparateurLigne
        ' Suppression des espaces inutiles
        .SupprimerEspacesInutilesDroite = ZoneComm.SupprimerEspacesInutilesDroite
        .SupprimerEspacesInutilesGauche = ZoneComm.SupprimerEspacesInutilesGauche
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
                    ' Nom du fichier SQL
                    .NomFichierSql = sRepertoire & sNomTable & ".sql"
                    ' Traitement d'exportation
                    .NomTable = sNomTable
                    .Alias = AliasTable(sNomTable, ZoneComm.NomClasseur1)
                    .Schema = Schema(sNomTable, ZoneComm.NomClasseur1)
                    .ExporterFichierSql
                Next IcTable
            End If
        Else
            .NomTable = ZoneComm.NomTable
            .Alias = AliasTable(ZoneComm.NomTable, ZoneComm.NomClasseur1)
            .Schema = Schema(ZoneComm.NomTable, ZoneComm.NomClasseur1)
            If ZoneComm.EcrireContenu <> ECRIRE_FLUX_PRESSE_PAPIERS Then
               ' Nom du fichier SQL
                .NomFichierSql = ZoneComm.NomFichierRepertoire
            End If
            ' Traitement d'Exportation
            .ExporterFichierSql
        End If
    End With

    ' Restaurer les filtres
    tsContratInterface.RestaurerFiltres
    tsListeTables.RestaurerFiltres
    
    ' Protéger de nouveau la feuille
    ProtectionCI.ApplyToWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    
    Call TerminerTraitement
    Set tsListeTables = Nothing
    Set ExporterSQL = Nothing
    Set dListeTable = Nothing
    Set tsContratInterface = Nothing
    
    Exit Sub
    
    ' Gestion des erreurs
Dysfonctionnement:
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
        " Un grain de sable s'est glissé dans la mécanique bien huilée d'exportation dans une requête SQL." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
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
    
    Set ExporterSQL = Nothing
    Set dListeTable = Nothing
    Set tsListeTables = Nothing
    Set tsContratInterface = Nothing
    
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
    If Not tsListeTables.LigneNonTrouvee Then
        AliasTable = xlRow.ColumnByName(TS_LISTE_TABLES_ALIAS).Value
    Else
        AliasTable = ""
    End If
    Set tsListeTables = Nothing
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : Schema
' Rôle      : Retourne le schéma d'une table
' Paramètre : NomTable -> Nom de la table dont on veut connaitre le schéma
' Résultat  : Schéma de la table s'il existe sinon blanc
'-------------------------------------------------------------------------------------------------------------------------
Private Function Schema(NomTable As String, NomClasseur As String) As String

    Dim tsListeTables As New TS_Tableau, xlRow As TS_Ligne
    
    tsListeTables.Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, Workbooks(NomClasseur), TS_CTR_INTERFACE_NOM_FEUILLE
    Set xlRow = tsListeTables.LigneParIndex(NomTable)
    If Not tsListeTables.LigneNonTrouvee Then
        Schema = xlRow.ColumnByName(TS_LISTE_TABLES_SCHEMA).Value
    Else
        Schema = ""
    End If
    Set tsListeTables = Nothing
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : FormVerifierRequeteSQL
' Rôle      : Vérifier les données avant de créer une requête SQL
' Paramètre : ZoneComm -> zone de communication entre le formulaire et les modules afin de transmettre l'ensemble des saisies
' Résultat  : Compte Rendu de vérification généré
'-------------------------------------------------------------------------------------------------------------------------
Public Sub FormVerifierRequeteSQL(ZoneComm As ZoneCommFormSQL)

    ' Tableau structuré avec le contrat d'interface
    Dim tsContratInterface As New TS_Tableau
    Dim VerifierSQL As New SQL_Verifier_Table, sRepertoire As String, sNomFichier As String
    Dim tsListeTables As New TS_Tableau, lLigTs As Long, sNomTable As String
    Dim IcTable As Long, dListeTable As New Dictionary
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
        Err.Raise -459, "Formulaire_SQL.FormVerifierRequeteSQL", "Le contrat d'interface n'existe pas dans le classeur """ & ZoneComm.NomClasseur1 & """."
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
    With VerifierSQL
        ' Nom du classeur source
        .NomClasseur = ZoneComm.NomClasseur1
        ' Suppression des espaces inutiles
        .SupprimerEspacesInutilesDroite = ZoneComm.SupprimerEspacesInutilesDroite
        .SupprimerEspacesInutilesGauche = ZoneComm.SupprimerEspacesInutilesGauche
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
                    ' Traitement de vérification
                    .NomTable = sNomTable
                    .VerifierTable
                Next IcTable
            End If
        Else
            .NomTable = ZoneComm.NomTable
            ' Traitement d'Exportation
            .VerifierTable
        End If
    End With

    ' Restaurer les filtres
    tsContratInterface.RestaurerFiltres
    tsListeTables.RestaurerFiltres
    
    ' Protéger de nouveau la feuille
    ProtectionCI.ApplyToWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    
    Call TerminerTraitement
    Set VerifierSQL = Nothing
    Set tsListeTables = Nothing
    Set dListeTable = Nothing
    Set tsContratInterface = Nothing
    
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
    
    Set VerifierSQL = Nothing
    Set tsListeTables = Nothing
    Set dListeTable = Nothing
    Set tsContratInterface = Nothing
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : FormVerifierRequeteSQL
' Rôle      : Utilitaire de génération d'une requête SQL d'insertion à partir d'un Select
'             Exemple :
'             SELECT 'INSERT INTO Table(Colonne) VALUES (Colonne)' FROM Table
' Paramètre : ZoneComm -> zone de communication entre le formulaire et les modules afin de transmettre l'ensemble des saisies
' Résultat  : requête SQL écrite dans un fichier texte
'-------------------------------------------------------------------------------------------------------------------------
Public Sub FormGenererRequeteInsertion(ZoneComm As ZoneCommFormSQL)

    ' Tableau structuré avec le contrat d'interface
    Dim tsContratInterface As New TS_Tableau
    Dim GenererRequete As New SQL_Generer_Insert, sRepertoire As String
    Dim tsListeTables As New TS_Tableau, lLigTs As Long, sNomTable As String
    Dim IcTable As Long, dListeTable As New Dictionary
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
        Err.Raise -459, "Formulaire_SQL.FormGenererRequeteInsertion", "Le contrat d'interface n'existe pas dans le classeur """ & ZoneComm.NomClasseur1 & """."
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
    With GenererRequete
        .EcrireContenu = ZoneComm.EcrireContenu
        ' Nom du classeur source
        .NomClasseur = ZoneComm.NomClasseur1
        ' Encodage du fichier
        .Encodage = ZoneComm.Encodage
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
                    ' Nom du fichier SQL
                    .NomFichierSql = sRepertoire & sNomTable & ".sql"
                    ' Traitement d'extraction
                    .NomTable = sNomTable
                    .GenererRequeteExtraction
                Next IcTable
            End If
        Else
            If ZoneComm.EcrireContenu = ECRIRE_FLUX_FICHIER Then
                ' Nom du fichier SQL
                .NomFichierSql = ZoneComm.NomFichierRepertoire
            End If
            .NomTable = ZoneComm.NomTable
            ' Traitement d'extraction
            .GenererRequeteExtraction
        End If
    End With
    
    ' Restaurer les filtres
    tsContratInterface.RestaurerFiltres
    tsListeTables.RestaurerFiltres
    
    ' Protéger de nouveau la feuille
    ProtectionCI.ApplyToWorksheet Workbooks(ZoneComm.NomClasseur1).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    
    Call TerminerTraitement
    Set GenererRequete = Nothing
    Set tsListeTables = Nothing
    Set dListeTable = Nothing
    Set tsContratInterface = Nothing
    
    Exit Sub

    ' Gestion des erreurs
Dysfonctionnement:
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
        " Un grain de sable s'est glissé dans la mécanique bien huilée de génération d'une requête SQL." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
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
    
    Set GenererRequete = Nothing
    Set tsListeTables = Nothing
    Set dListeTable = Nothing
    Set tsContratInterface = Nothing

End Sub
