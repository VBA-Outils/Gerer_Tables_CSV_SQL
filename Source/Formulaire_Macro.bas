Attribute VB_Name = "Formulaire_Macro"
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
' Macro : macros communes à la gestion du formulaire
'-------------------------------------------------------------------------------------------------------------------------

' +--------------------------------+-------------------------------------------------------------------------------------+
' | Fonction / Procédure           | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | AfficherFormulaire             | Afficher le formulaire de gestion des tables                                        |
' | FormCopierMDD                  | Lors de la MAJ du code VBA, le nouveau fichier Excel ne contient pas les données du |
' |                                | projet. Cette macro copie le modèle de données de l'ancien classeur vers le nouveau.|
' | FormCreerActualiserTables      | Créer un nouvel onglet pour chaque nouvelle table présente dans le contrat          |
' |                                | d'interface, et mettre à jour les tables existantes.                                |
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
' Procédure : AfficherFormulaire
' Rôle      : Afficher le formulaire avec les différents choix possibles : importer / exporter / comparer
' Résultat  : Le formulaire est visible par l'utilisateur
'-------------------------------------------------------------------------------------------------------------------------
Public Sub AfficherFormulaire()

    Formulaire.Afficher
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : FormCreerActualiserTables
' Rôle      : Créer un nouvel onglet pour chaque nouvelle table présente dans le contrat d'interface, et mettre à jour les tables existantes.
'             Appel de la macro depuis un bouton dans la feuille "Contrat Interface"
' Résultat  : Nouvelles tables du contrat d'interface sont créées dans des nouveaux onglets.
'-------------------------------------------------------------------------------------------------------------------------
Public Sub FormCreerActualiserTables(Classeur As Workbook)
    
    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    Call InitialiserTraitement
    
    ' Appel de la macro d'actualisation et création des tables
    Call CreerActualiserTables(Classeur)
    
    Call TerminerTraitement
    
    Exit Sub
    
Dysfonctionnement:
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & "Un grain de sable s'est glissé dans la mécanique bien huilée de création des nouvelles tables." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
           "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description)
    Formulaire.AfficherTexteComplet

    Call TerminerTraitement
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : FormCopierMDD
' Rôle      : Importer un fichier CSV ou un répertoire qui contient des fichiers CSV
' Paramètre : ZoneComm -> zone de communication entre le formulaire et les modules afin de transmettre l'ensemble des saisies
' Résultat  : Fichier chargé dans le tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Public Sub FormCopierMDD(ZoneComm As ZoneCommFormCSV)

    ' Contrat d'interface des 2 fichiers
    Dim tsContratInterface1 As New TS_Tableau, tsContratInterface2 As New TS_Tableau
    ' Liste des tables
    Dim tsListeTables As New TS_Tableau, IcLig As Long, sNomTable As String
    Dim tsListeTables1 As New TS_Tableau, tsListeTables2 As New TS_Tableau
    ' Tables
    Dim tsTable1 As New TS_Tableau, tsTable2 As New TS_Tableau
    Dim xlRowCiFic2 As TS_Ligne, rCelluleFormat As Range, sListeFormat As String, vValeur As Variant
    Dim rCleEtrangere As Range, sListeColonnes As String, sNomColonne As String, xlRowTable As TS_Ligne
    ' Protection de la feuille
    Dim ProtectionCI As New ProtectionState
    Dim iProgression As Integer, iProgressionPrec As Integer
    ' Copier les couleurs des onglets
    Dim wbSource As Workbook, wbCible As Workbook, wsFeuille As Worksheet
    ' Filtres sauvegardés afin de les restaurer en fin de traitement ou si une erreur se produit
    Dim bFiltresSauvegardes As Boolean, bFeuilleDeprotegee As Boolean

    bFiltresSauvegardes = False
    bFeuilleDeprotegee = False
    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    Call InitialiserTraitement
    
    ' Vérifie que le classeur contient un onglet avec le contrat d'interface
    If Not ClasseurAvecContratInterface(Workbooks(ZoneComm.NomClasseur1)) Then
        Err.Raise -459, "Formulaire_Macro.FormCopierMDD", "Le contrat d'interface n'existe pas dans le classeur """ & ZoneComm.NomClasseur1 & """."
    End If
    ' Vérifie que le classeur contient un onglet avec le contrat d'interface
    If Not ClasseurAvecContratInterface(Workbooks(ZoneComm.NomClasseur2)) Then
        Err.Raise -459, "Formulaire_Macro.FormCopierMDD", "Le contrat d'interface n'existe pas dans le classeur """ & ZoneComm.NomClasseur2 & """."
    End If
    
    ' Activer le classeur cible
    Workbooks(ZoneComm.NomClasseur2).Activate
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Recopie du contrat d'interface de " & ZoneComm.NomClasseur1 & " dans " & ZoneComm.NomClasseur2 & ".")
    ' Déprotéger la feuille afin de créer des listes déroulantes
    With ProtectionCI
        .LoadFromWorksheet Workbooks(ZoneComm.NomClasseur2).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE)
        .UnprotectWorksheet Workbooks(ZoneComm.NomClasseur2).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End With
    bFeuilleDeprotegee = True
    
    ' Recopier le contrat d'interface
    With tsContratInterface1
        .Init TS_CTR_INTERFACE_NOM, TS_CTR_INTERFACE_NOM_TABLE, Workbooks(ZoneComm.NomClasseur1), TS_CTR_INTERFACE_NOM_FEUILLE
        ' Sauvegarder les filtres, puis les supprimer.
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    bFiltresSauvegardes = True
    
    With tsContratInterface2
        .Init TS_CTR_INTERFACE_NOM, TS_CTR_INTERFACE_NOM_TABLE, Workbooks(ZoneComm.NomClasseur2), TS_CTR_INTERFACE_NOM_FEUILLE
        ' Effacer le contrat d'interface du 2ème classeur
        .Delete
        ' Ajout d'une ligne afin de ne pas avoir un objet vide
        .AjouterLigne
    End With
    ' Copie le contrat d'interface du premier fichier vers le second
    If Not tsContratInterface1.ListObject.DataBodyRange Is Nothing Then
        tsContratInterface1.CopierVers tsContratInterface2
    End If
    ' Ajuste la largeur des colonnes du contrat d'interface du classeur 2
    tsContratInterface2.AutoFit
    
    ' Créer les listes déroulantes
    For IcLig = 1 To tsContratInterface2.ListObject.ListRows.Count
        Set xlRowCiFic2 = tsContratInterface2.LigneParPosition(IcLig)
        ' Créer les listes déroulantes de la colonne "Format" en fonction du type
        Select Case xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_TYPE_DONNEES).Value
            ' Types de format sans longueur et format personnalisé
            Case "boolean", "text"
                xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).ClearContents
                ' Aucune liste déroulante pour les formats texte et booléen
                Set rCelluleFormat = xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_FORMAT)
                rCelluleFormat.ClearContents
                If EstListeDeroulante(ActiveSheet, rCelluleFormat, MOT_DE_PASSE_FEUILLE_PROTEGEE) Then
                    rCelluleFormat.Validation.Delete
                End If
            ' Heure
            Case "time"
                xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).ClearContents
                ' Créer une liste déroulante dans la colonne "Format" spécifique aux heures
                Set rCelluleFormat = xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_FORMAT)
                sListeFormat = ValeursListeFormat$("Heure")
                Call AjouterListeDeroulante(rCelluleFormat, sListeFormat, True, True, True)
            ' Nombre entier : longueur non renseignée
            Case "smallint", "integer", "bigint"
                xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).ClearContents
                ' Aucune liste déroulante pour les formats entiers
                Set rCelluleFormat = xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_FORMAT)
                rCelluleFormat.ClearContents
                If EstListeDeroulante(ActiveSheet, rCelluleFormat, MOT_DE_PASSE_FEUILLE_PROTEGEE) Then
                    rCelluleFormat.Validation.Delete
                End If
            ' Nombre réel : longueur non renseignée, formats avec des décimales possibles
            Case "real", "double"
                xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).ClearContents
                ' Créer une liste déroulante dans la colonne "Format" spécifique aux heures
                Set rCelluleFormat = xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_FORMAT)
                sListeFormat = ValeursListeFormat$("Nombre")
                Call AjouterListeDeroulante(rCelluleFormat, sListeFormat, True, True, True)
            ' Date : vérification des formats autorisés
            Case "date"
                xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).ClearContents
                ' Créer une liste déroulante dans la colonne "Format" spécifique aux heures
                Set rCelluleFormat = xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_FORMAT)
                sListeFormat = ValeursListeFormat$("Date")
                Call AjouterListeDeroulante(rCelluleFormat, sListeFormat, True, True, True)
            ' Horodatage : vérification des formats autorisés
            Case "timestamp"
                xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).ClearContents
                ' Créer une liste déroulante dans la colonne "Format" spécifique aux heures
                Set rCelluleFormat = xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_FORMAT)
                sListeFormat = ValeursListeFormat$("Horodatage")
                Call AjouterListeDeroulante(rCelluleFormat, sListeFormat, True, True, True)
            ' Chaîne de caractères : format inutile
            Case "char", "varchar", "decimal"
                ' Aucune liste déroulante pour les formats texte et décimal
                Set rCelluleFormat = xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_FORMAT)
                rCelluleFormat.ClearContents
                If EstListeDeroulante(rCelluleFormat.Worksheet, rCelluleFormat, MOT_DE_PASSE_FEUILLE_PROTEGEE) Then
                    rCelluleFormat.Validation.Delete
                End If
        End Select
        
        ' Table référencée par la clé étrangère
        ' Si la table référencée est renseignée alors on actualise la liste des clés primaires de cette table
        ' Si la table référencée n'est pas renseignée alors on supprime la clé étrangère
        If xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_TABLE_REFERENCEE).Value = "" Then
            ' Supprimer la liste déroulante des clés étrangères et le contenu
            Set rCleEtrangere = xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_CLE_ETRANGERE)
            rCleEtrangere.Validation.Delete
            rCleEtrangere.ClearContents
        Else
            sNomTable = xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_TABLE_REFERENCEE).Value
            ' Rechercher toutes les clés primaires de la table sélectionnée
            ' Pointer sur la première ligne de la table
            Set xlRowTable = tsContratInterface2.PremiereLigneParIndex(sNomTable)
            ' Parcourir tous les attributs de la table
            sListeColonnes = ""
            While Not tsContratInterface2.FinRechercheParIndex
                sNomColonne = Trim$(xlRowTable.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT))
                If StrComp(xlRowTable.ColumnByName(TS_CTR_INTERFACE_CLE_PRIMAIRE), FORM_CHOIX_OUI) = 0 Then
                    ' Si la colonne est une clé primaire alors on l'ajoute à la liste des clés primaires
                    sListeColonnes = sListeColonnes & IIf(sListeColonnes = "", "", ",") & sNomColonne
                End If
                Set xlRowTable = tsContratInterface2.LigneSuivanteParIndex
            Wend
            ' Créer la liste déroulante avec les clés primaires de la table
            If sListeColonnes <> "" Then
                Set rCleEtrangere = xlRowCiFic2.ColumnByName(TS_CTR_INTERFACE_CLE_ETRANGERE)
                Call AjouterListeDeroulante(rCleEtrangere, sListeColonnes, True, True, True)
            End If
        End If
        
    Next IcLig
    
    ' Si le contrat d'interface est vide
    If tsContratInterface2.ListObject.DataBodyRange Is Nothing Then
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Contrat d'interface vide dans " & ZoneComm.NomClasseur2)
    Else
        ' Recopier la liste des tables
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Copier la liste des tables dans " & ZoneComm.NomClasseur2)
        With tsListeTables2
            .Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, Workbooks(ZoneComm.NomClasseur2), TS_CTR_INTERFACE_NOM_FEUILLE
            .Delete
            ' Ajout d'une ligne dans DataBodyRange afin de pouvoir copier les données dedans
            .AjouterLigne
        End With
        ' Copier les données du tableau structuré de la liste des tables
        With tsListeTables1
            .Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, Workbooks(ZoneComm.NomClasseur1), TS_CTR_INTERFACE_NOM_FEUILLE
            ' Sauvegarder les filtres, puis les supprimer.
            .SauvegarderFiltres
            .EffacerFiltres
            .CopierVers tsListeTables2
        End With
        ' Ajuster la largeur des colonnes du tableau structuré
        tsListeTables2.AutoFit
        ' Créer les tables dans le 2ème classeur
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Créer les tables dans " & ZoneComm.NomClasseur2)
        Call CreerActualiserTables(Workbooks(ZoneComm.NomClasseur2))
        ' Copie du contenu de toutes les tables du classeur 1 dans le classeur 2
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Copier le contenu des tables dans " & ZoneComm.NomClasseur2)
        tsListeTables.Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, Workbooks(ZoneComm.NomClasseur2), TS_CTR_INTERFACE_NOM_FEUILLE
        For IcLig = 1 To tsListeTables.ListObject.ListRows.Count
            ' Réactualiser le formulaire de progression du traitement
            iProgression = CInt(IcLig / tsListeTables.ListObject.ListRows.Count * 100)
            If iProgression <> iProgressionPrec Then
                iProgressionPrec = iProgression
                Formulaire.ActualiserTauxProgres (iProgression)
            End If
            ' Récupère le nom de la table dans la liste des tables
            sNomTable = tsListeTables.LigneParPosition(IcLig).ColumnByName(TS_LISTE_TABLES_NOM_TABLE).Value
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Copie du contenu de la table " & sNomTable & ". [" & IcLig & "/" & tsListeTables.ListObject.ListRows.Count & "]")
            ' Pointer sur le tableau structuré qui contient la table dans le classeur 2, puis supprimer le contenu de la table
            With tsTable2
                .Init sNomTable, "", Workbooks(ZoneComm.NomClasseur2)
                .Delete
                ' Ajout d'une ligne dans DataBodyRange afin de pouvoir copier les données dedans
                .AjouterLigne
            End With
            ' Copier les données du tableau structuré du fichier 1 vers le tableau structuré du fichier 2
            With tsTable1
                On Error Resume Next
                .Init sNomTable, "", Workbooks(ZoneComm.NomClasseur1)
                Select Case Err.Number
                    Case -400
                        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " La table """ & sNomTable & """ n'existe pas dans le classeur """ & ZoneComm.NomClasseur2 & """.")
                    Case 0
                        .CopierVers tsTable2
                    Case Else
                        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
                            " Un grain de sable s'est glissé dans la mécanique bien huilée de copie du MDD." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
                            "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description)
                End Select
                On Error GoTo 0
            End With
            ' Ajuster la largeur des colonnes du tableau structuré
            tsTable2.AutoFit
        Next IcLig
        ' Restaurer les filtres
        tsListeTables1.RestaurerFiltres
    End If
    
    ' Restaurer les filtres
    tsContratInterface1.RestaurerFiltres

    ' Copier la couleur des onglets du classeur 1 vers le classeur 2
    Set wbSource = Workbooks(ZoneComm.NomClasseur1)
    Set wbCible = Workbooks(ZoneComm.NomClasseur2)
    For Each wsFeuille In wbSource.Worksheets
        ' Si une feuille avec le même nom existe dans le classeur cible alors on lui applique la couleur de l'onglet source
        If EstFeuilleExistante(wbCible, wsFeuille.Name) Then
            wbCible.Worksheets(wsFeuille.Name).Tab.Color = wsFeuille.Tab.Color
        End If
    Next wsFeuille
    
    ' Protéger de nouveau la feuille
    ProtectionCI.ApplyToWorksheet Workbooks(ZoneComm.NomClasseur2).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    
    Call TerminerTraitement
    
    ' Libérer les ressources
    Set tsContratInterface1 = Nothing
    Set tsContratInterface2 = Nothing
    Set tsListeTables = Nothing
    Set tsTable1 = Nothing
    Set tsTable2 = Nothing
    Set ProtectionCI = Nothing
    Set tsListeTables1 = Nothing
    Set tsListeTables2 = Nothing
    
    Exit Sub
    
    ' Gestion des erreurs
Dysfonctionnement:
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
        " Un grain de sable s'est glissé dans la mécanique bien huilée de copie du MDD." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
        "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description)
    Formulaire.AfficherTexteComplet
    
    ' Désactiver l'interception des erreurs afin d'éviter une boucle infinie, le traitement doit se poursuivre jusqu'à sa fin
    On Error Resume Next

    If bFiltresSauvegardes Then
        ' Restaurer les filtres
        tsContratInterface1.RestaurerFiltres
    End If
    If bFeuilleDeprotegee Then
        ' Protéger de nouveau la feuille si besoin
        ProtectionCI.ApplyToWorksheet Workbooks(ZoneComm.NomClasseur2).Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End If
    
    Call TerminerTraitement
    
    Set tsContratInterface1 = Nothing
    Set tsContratInterface2 = Nothing
    Set tsListeTables = Nothing
    Set tsTable1 = Nothing
    Set tsTable2 = Nothing
    Set ProtectionCI = Nothing
    
End Sub
