VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FeuilleContratInterface"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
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

Option Explicit
Option Compare Text

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : Worksheet_Change
' Rôle      : Gérer les modifications faites dans la feuille "Contrat d'interface"
'             Si la cellule modifiée est dans la colonne des tables référencées alors on réactualise la liste déroulante de la colonne "Clé étrangère"
'             à partir de la nouvelle table sélectionnée.
' Paramètre : Target (Range) -> liste des cellules modifiées
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Worksheet_Change(ByVal Target As Range)

    ' Désactivation logicielle de la gestion des événements (EnableEvents ne fonctionne pas lors de la suppression d'une ligne du contrat d'interface)
    ' Le temps de réponse d'une suppression de plusieurs lignes du contrat d'interface se trouve largement amélioré (de 7-10 s à 1-2 s)
    If DesactiverEvenement Then Exit Sub
    
    ' Cellule modifiée
    Dim rCellule As Range, rCelluleFormat As Range, sListeFormat As String
    ' Nom du tableau structuré du contrat d'interface
    Dim tsContratInterface As New TS_Tableau, rCleEtrangere As Range, rTableRef As Range
    Dim xlRowContratInterface As TS_Ligne, lNumLigCI As Long, sNomTable As String, sNomColonne As String, sListeColonnes As String
    ' Liste des tables
    Dim tsListeTables As New TS_Tableau
    ' Gestion de la colonne "Longueur"
    Dim aNombres() As String, sLongueur As String, lLngPartieDecimale As Long, lLongueur As Long
    ' Protection de la feuille
    Dim ProtectionCI As New ProtectionState
    ' Liste des tables dont la CP a ét modifiée
    Dim dLigneTraitee As New Dictionary, vNumLigne As Variant
    ' Filtres sauvegardés afin de les restaurer en fin de traitement ou si une erreur se produit
    Dim bFiltresSauvegardes As Boolean, bFeuilleDeprotegee As Boolean
    Dim sDescriptionErreur As String
    
    sDescriptionErreur = ""
    bFiltresSauvegardes = False
    bFeuilleDeprotegee = False
    
    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    
    ' Désactive la touche échap pour empêcher le debogage si l'utilisateur fait une saisie incorrecte dans une liste déroulante et qu'il appuie plusieurs fois sur échap pour annuler
    Application.EnableCancelKey = xlDisabled
    Call InitialiserTraitement
    
    ' Déprotéger la feuille afin de pouvoir créer des listes déroulantes
    With ProtectionCI
        .LoadFromWorksheet Me
        .UnprotectWorksheet Me, MOT_DE_PASSE_FEUILLE_PROTEGEE
    End With
    bFeuilleDeprotegee = True
    
    ' Initialise le tableau structuré avec le contrat d'interface
    With tsContratInterface
        .Init TS_CTR_INTERFACE_NOM, TS_CTR_INTERFACE_NOM_TABLE, ActiveWorkbook, TS_CTR_INTERFACE_NOM_FEUILLE
        ' Sauvegarder les filtres, puis les supprimer. Si des filtres sont appliqués alors les mauvaises cellules seront modifiées
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    
    ' Effacer le filtre de la liste des tables
    With tsListeTables
        .Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, ActiveWorkbook, TS_CTR_INTERFACE_NOM_FEUILLE
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    bFiltresSauvegardes = True
    
    ' La feuille est protégée, seules les cellules du tableau strructuré avec le contrat d'interface peuvent être modifiées.
    For Each rCellule In Target.Cells
    
        ' Ne pas traiter les cellules en dehors du tableau structuré (lors de la suppression d'une ligne, les autres cellules de la ligne n'existent plus dans le tableau structuré)
        If Not rCellule.ListObject Is Nothing Then
            Select Case rCellule.ListObject.Name
            Case TS_CTR_INTERFACE_NOM
                ' Récupère la position de la cellule modifiée dans le tableau structuré
                lNumLigCI = rCellule.Row - tsContratInterface.HeaderRowRange
                dLigneTraitee(lNumLigCI) = False
                ' Si l'entête a été sélectionné alors on annule la modification
                If lNumLigCI = 0 Then
                    Application.Undo
                Else
                    Set xlRowContratInterface = tsContratInterface.LigneParPosition(lNumLigCI)
                    ' Compare l'adresse de la cellule modifiée avec les adresses des colonnes du tableau structuré
                    Select Case rCellule.Address
    
                        ' Si le nom de la table est modifié alors on réactualise la liste des tables référencées
                        Case xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_NOM_TABLE).Address
                            ' Excel limite le nom des feuilles à 31 caractères, par conséquent, 2 tables ne peuvent pas avoir les mêmes 31 premiers caractères car le nom de la table
                            ' est utilisé comme nom de la feuille. Le système ne génère pas un nom unique pour ce cas, les noms de tables avec plus de 31 caractères sont rares.
                            With xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_NOM_TABLE)
                                sNomTable = Left$(LCase$(Trim$(.Value)), 31)
                                ' Ecrire le nom de la table en minuscules
                                .Value = sNomTable
                            End With
    
                        ' Convertir en minuscules l'attribut avec suppression des espaces inutiles
                        Case xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT).Address
                            With xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT)
                                .Value = LCase$(Trim$(.Value))
                            End With
                            
                        ' Supprimer la longueur renseignée pour les types de données indépendants d'une longueur (entier, nombres réels, etc)
                        ' Supprimer le format pour les types de données qui n'ont pas de formats personnalisés
                        Case xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_TYPE_DONNEES).Address
                            Select Case xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_TYPE_DONNEES).Value
                                ' Types de format sans longueur et format personnalisé
                                Case "boolean", "text"
                                    xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).ClearContents
                                    ' Aucune liste déroulante pour les formats texte et booléen
                                    Set rCelluleFormat = xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT)
                                    rCelluleFormat.ClearContents
                                    If EstListeDeroulante(rCelluleFormat.Worksheet, rCelluleFormat, MOT_DE_PASSE_FEUILLE_PROTEGEE) Then
                                        rCelluleFormat.Validation.Delete
                                    End If
                                ' Heure
                                Case "time"
                                    xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).ClearContents
                                    ' Créer une liste déroulante dans la colonne "Format" spécifique aux heures
                                    Set rCelluleFormat = xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT)
                                    rCelluleFormat.ClearContents
                                    sListeFormat = ValeursListeFormat("Heure")
                                    Call AjouterListeDeroulante(rCelluleFormat, sListeFormat, True, True, True)
                                ' Nombre entier : longueur non renseignée
                                Case "smallint", "integer", "bigint"
                                    xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).ClearContents
                                    ' Aucune liste déroulante pour les formats entiers
                                    Set rCelluleFormat = xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT)
                                    rCelluleFormat.ClearContents
                                    If EstListeDeroulante(rCelluleFormat.Worksheet, rCelluleFormat, MOT_DE_PASSE_FEUILLE_PROTEGEE) Then
                                        rCelluleFormat.Validation.Delete
                                    End If
                                ' Nombre réel : longueur non renseignée, formats avec des décimales possibles
                                Case "real", "double"
                                    xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).ClearContents
                                    ' Créer une liste déroulante dans la colonne "Format" spécifique aux heures
                                    Set rCelluleFormat = xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT)
                                    rCelluleFormat.ClearContents
                                    sListeFormat = ValeursListeFormat("Nombre")
                                    Call AjouterListeDeroulante(rCelluleFormat, sListeFormat, True, True, True)
                                ' Date : vérification des formats autorisés
                                Case "date"
                                    If xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).Value <> "" And _
                                       xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT) = "" Then
                                        xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).ClearContents
                                    End If
                                    ' Créer une liste déroulante dans la colonne "Format" spécifique aux heures
                                    Set rCelluleFormat = xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT)
                                    sListeFormat = ValeursListeFormat("Date")
                                    Call AjouterListeDeroulante(rCelluleFormat, sListeFormat, True, True, True)
                                    ' Si le contenu du format ne correspond pas à celui d'une date
                                    If InStr(1, "," & sListeFormat & ",", "," & rCelluleFormat.Value & ",") = 0 Then
                                        rCelluleFormat.ClearContents
                                    End If
                                ' Horodatage : vérification des formats autorisés
                                Case "timestamp"
                                    If xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).Value <> "" And _
                                       xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT) = "" Then
                                        xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).ClearContents
                                    End If
                                    ' Créer une liste déroulante dans la colonne "Format" spécifique aux heures
                                    Set rCelluleFormat = xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT)
                                    sListeFormat = ValeursListeFormat("Horodatage")
                                    Call AjouterListeDeroulante(rCelluleFormat, sListeFormat, True, True, True)
                                    ' Si le contenu du format ne correspond pas à celui d'une date
                                    If InStr(1, "," & sListeFormat & ",", "," & rCelluleFormat.Value & ",") = 0 Then
                                        rCelluleFormat.ClearContents
                                    End If
                                ' Chaîne de caractères : format inutile
                                Case "char", "varchar", "decimal"
                                    ' Aucune liste déroulante pour les formats texte et booléen
                                    Set rCelluleFormat = xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT)
                                    rCelluleFormat.ClearContents
                                    If EstListeDeroulante(rCelluleFormat.Worksheet, rCelluleFormat, MOT_DE_PASSE_FEUILLE_PROTEGEE) Then
                                        rCelluleFormat.Validation.Delete
                                    End If
                            End Select
                            
                        ' Si la longueur est modifiée alors on vérifie sa valeur par rapport au type de données
                        Case xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).Address
                            sLongueur = Replace$(Trim$(xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).Value), ".", ",")
                            ' Si la longueur est renseignée alors on vérifie la cohérence avec le type de données, puis le format si présent
                            If sLongueur <> "" Then
                                Select Case xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_TYPE_DONNEES).Value
                                    ' Longueur inutile pour les booléens, nombres entiers, réels
                                    Case "boolean", "smallint", "integer", "bigint", "real", "double", "text"
                                        sDescriptionErreur = sDescriptionErreur & IIf(sDescriptionErreur = "", "", vbCrLf) & "La longueur ne doit pas être définie pour ce type de données. Attribut : " & xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT).Value
                                        rCellule.ClearContents
                                    ' Date, horodatage : la longueur dépend du format renseigné
                                    Case "date", "timestamp"
                                        If xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT).Value <> "" Then
                                            With xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR)
                                                .Value = Len(xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT).Value)
                                                .NumberFormatLocal = "0"
                                            End With
                                        Else
                                            xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).ClearContents
                                        End If
                                    ' Format décimal : longueur limitée à 18 chiffres (décimales incluses)
                                    Case "decimal"
                                        ' La longueur doit être numérique
                                        If Not IsNumeric(sLongueur) Then
                                            sDescriptionErreur = sDescriptionErreur & IIf(sDescriptionErreur = "", "", vbCrLf) & "Longueur non numérique """ & sLongueur & """" & vbCrLf & "Format attendu : x,y avec 0<x<=18, 0<=y<=17, y<x. Attribut : " & xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT).Value
                                            rCellule.ClearContents
                                        Else
                                            ' Décompose la longueur par rapport à la virgule
                                            aNombres = Split(sLongueur, ",")
                                            If UBound(aNombres) = 1 Then
                                                lLngPartieDecimale = CLng(aNombres(1))
                                            Else
                                                lLngPartieDecimale = 0
                                            End If
                                            lLongueur = CLng(aNombres(0))
                                            If lLongueur < 1 Or lLongueur > 18 Or lLngPartieDecimale > 17 Or lLngPartieDecimale >= lLongueur Then
                                                sDescriptionErreur = sDescriptionErreur & IIf(sDescriptionErreur = "", "", vbCrLf) & "Longueur invalide """ & sLongueur & """" & vbCrLf & "Format attendu : x,y avec 0<x<=18, 0<=y<=17, y<x. Attribut : " & xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT).Value
                                                rCellule.ClearContents
                                            End If
                                            xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).NumberFormatLocal = "@"
                                        End If
                                    ' Chaîne de caractères : longueur entière et limitée en taille (environ 10M en postgreSql)
                                    Case "char", "varchar"
                                        ' La longueur doit être numérique
                                        If Not IsNumeric(sLongueur) Then
                                            sDescriptionErreur = sDescriptionErreur & IIf(sDescriptionErreur = "", "", vbCrLf) & "Longueur non numérique """ & sLongueur & """. Attribut : " & xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT).Value
                                            rCellule.ClearContents
                                        Else
                                            aNombres = Split(sLongueur, ",")
                                            If UBound(aNombres) = 1 Then
                                                lLngPartieDecimale = CLng(aNombres(1))
                                            Else
                                                lLngPartieDecimale = 0
                                            End If
                                            lLongueur = CLng(aNombres(0))
                                            If lLongueur < 1 Or lLngPartieDecimale > 0 Or lLongueur > 10485760 Then
                                                sDescriptionErreur = sDescriptionErreur & IIf(sDescriptionErreur = "", "", vbCrLf) & "Longueur invalide """ & sLongueur & """. Elle doit être strictement positive, sans décimale, et <= 10 485 760. Attribut : " & xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT).Value
                                                rCellule.ClearContents
                                            End If
                                            xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).NumberFormatLocal = "0"
                                        End If
                                    Case Else
                                        sDescriptionErreur = sDescriptionErreur & IIf(sDescriptionErreur = "", "", vbCrLf) & "Le type de données doit être renseigné avant la longueur. Attribut : " & xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT).Value
                                        rCellule.ClearContents
                                End Select
                            Else
                                ' Si la longueur n'est pas renseignée et que le type de données est une date ou un horodatage alors on actualise la longueur par rapport au format
                                Select Case xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_TYPE_DONNEES).Value
                                    Case "date", "timestamp"
                                        If xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT).Value <> "" Then
                                            xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).Value = Len(xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT).Value)
                                        End If
                                End Select
                            End If
                            
                        ' La clé primaire ne peut pas avoir de valeur Null
                        Case xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_CLE_PRIMAIRE).Address
                            If StrComp(xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_NULL).Value, FORM_CHOIX_OUI) = 0 And _
                               StrComp(xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_CLE_PRIMAIRE).Value, FORM_CHOIX_OUI) = 0 Then
                               sDescriptionErreur = sDescriptionErreur & IIf(sDescriptionErreur = "", "", vbCrLf) & "Une clé primaire ne peut pas avoir de valeur Null. Attribut : " & xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT).Value
                               xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_NULL).Value = FORM_CHOIX_NON
                            End If
                            
                        Case xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_NULL).Address
                            If StrComp(xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_NULL).Value, FORM_CHOIX_OUI) = 0 And _
                               StrComp(xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_CLE_PRIMAIRE).Value, FORM_CHOIX_OUI) = 0 Then
                               sDescriptionErreur = sDescriptionErreur & IIf(sDescriptionErreur = "", "", vbCrLf) & "Une clé primaire ne peut pas avoir de valeur Null. Attribut : " & xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT).Value
                               xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_NULL).Value = FORM_CHOIX_NON
                            End If
                        
                        ' Format des données
                        Case xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT).Address
                                Select Case xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_TYPE_DONNEES).Value
                                    ' Calcul de la longueur en fonction du format choisi
                                    Case "date", "timestamp", "time"
                                        If xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT).Value = "" Then
                                            xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).ClearContents
                                        Else
                                            xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).Value = Len(xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT).Value)
                                        End If
                                    ' Format numérique : real, double
                                    Case "real", "double"
                                        xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).ClearContents
                                    ' Autres types de données : aucun format prédéfini
                                    Case Else
                                        xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_FORMAT).ClearContents
                                End Select
                            
                    End Select
                End If
            End Select
        End If
        
    Next rCellule
    
    Call ReactualiserTablesCles(tsContratInterface, tsListeTables)
    
    ' Ajuster la largeur des colonnes
    With tsContratInterface
        .AutoFit
        ' Restaurer les filtres
        .RestaurerFiltres
    End With
    tsListeTables.RestaurerFiltres
    
    ' Protéger de nouveau la feuille
    ProtectionCI.ApplyToWorksheet Me, MOT_DE_PASSE_FEUILLE_PROTEGEE
    
    Call TerminerTraitement
    
    ' Réactiver les interruptions par la touche échap
    Application.EnableCancelKey = xlInterrupt
    ' Libérer les ressources
    Set tsContratInterface = Nothing
    Set ProtectionCI = Nothing
    Set dLigneTraitee = Nothing
    Set tsListeTables = Nothing
    
    If sDescriptionErreur <> "" Then
        MsgBox sDescriptionErreur, vbCritical, "Saisie invalide"
    End If
    
    Exit Sub
    
Dysfonctionnement:
    
    MsgBox "Un grain de sable s'est glissé dans la mécanique bien huilée de mise à jour du Contrat d'interface." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
           "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description, vbCritical, "MAJ du Contrat d'interface"
    Formulaire.AfficherTexteComplet
           
    ' Désactiver l'interception des erreurs afin d'éviter une boucle infinie, le traitement doit se poursuivre jusqu'à sa fin
    On Error Resume Next

    ' Restaurer les filtres
    If bFiltresSauvegardes Then
        tsListeTables.RestaurerFiltres
        If Err.Number <> 0 Then
            MsgBox "Les filtres de la liste des tables n'ont pas pu être restaurés", vbInformation, "Echec de la restauration des filtres"
        End If
        tsContratInterface.RestaurerFiltres
        If Err.Number <> 0 Then
            MsgBox "Les filtres du contrat d'interface n'ont pas pu être restaurés", vbInformation, "Echec de la restauration des filtres"
        End If
    End If
    If bFeuilleDeprotegee Then
        ' Protéger de nouveau la feuille
        ProtectionCI.ApplyToWorksheet Me, MOT_DE_PASSE_FEUILLE_PROTEGEE
        If Err.Number <> 0 Then
            MsgBox "La feuille """ & TS_CTR_INTERFACE_NOM_FEUILLE & """ n'a pas pu être protégée de nouveau. Fermer le classeur puis l'ouvrir afin de l'activer", vbCritical, "Protection désactivée."
        End If
    End If
    
    Call TerminerTraitement
    ' Réactiver les interruptions par la touche échap
    Application.EnableCancelKey = xlInterrupt
    
    ' Libérer les ressources
    Set tsContratInterface = Nothing
    Set ProtectionCI = Nothing
    Set dLigneTraitee = Nothing
    Set tsListeTables = Nothing
    
End Sub
