VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TS_Tableau"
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
' |  1.04   | 22/12/2026 | Ajout du nom de la feuille dans la méthode d'initialisation afin d'optimiser les accès        |
' |         |            | Ajout de la méthode CopierColonnesVers                                                        |
' |         |            | Suppression du "Or" de la propriété IsEmpty.                                                  |
' |         |            | Nouveaux contrôles avant l'ajout d'une nouvelle colonne.                                      |
' +---------+------------+-----------------------------------------------------------------------------------------------+
'
' +----------------------------------------------------------------------------------------------------------------------+
' | Module de classe : TS_Tableau                                                                                        |
' | Descritpion      : Encapsulage des tableaux structurés (ListObjects)                                                 |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Nom                            | Type               | Description                                                    |
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | ListObject                     | ListObject         | Objet "Tableau structuré"                                      |
' | IsEmpty                        | Boolean            | tableau structuré vide ?                                       |
' | LigneNonTrouvee                | Boolean            | la valeur recherchée par l'index a été trouvée ?               |
' | FinRechercheParIndex           | Boolean            | Fin de la recherche par l'index                                |
' +--------------------------------+--------------------+----------------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Delete                         | Effacer le contenu d'un tableau structuré                                           |
' | AutoFit                        | Ajuster les colonnes d'un tableau structuré                                         |
' | Init                           | Initialise un tableau structuré                                                     |
' | AjouterLigne                   | Ajout d'une ligne dans le tableau structuré                                         |
' | AjouterColonne                 | Ajout d'une colonne dans le tableau structuré                                       |
' | LigneParPosition               | Positionne sur une ligne à partir de sa position                                    |
' | LigneParIndex                  | Positionne sur une ligne à partir de l'index                                        |
' | PremiereLigneParIndex          | Positionne sur la première ligne à partir de l'index                                |
' | LigneSuivanteParIndex          | Positionne sur la ligne suivante à partir de l'index                                |
' | Colonne                        | Positionne sur une colonne                                                          |
' | NumeroColonne                  | Retourne le numéro de colonne                                                       |
' | CopierVers                     | Copie un tableau structuré dans celui-ci en préservant les données texte            |
' | CopierColonnesVers             | Copie d'un tableau structuré par colonne si les colonnes ne sont pas disposées à la |
' |                                | place dans les 2 tableaux structurés                                                |
' | EffacerFiltres                 | Supprime les filtres du tableau structuré                                           |
' | SauvegarderFiltres             | Sauvegarder les filtres du tableau structuré                                        |
' | RestaurerFiltres               | Restaurer les filtres sauvegardés préalablement du tableau structuré                |
' +--------------------------------+-------------------------------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -400   | Nom de tableau structuré & NomTableau & non trouvé dans le classeur                                         |
' | -401   | Tableau structuré non initialisé.                                                                           |
' | -402   | Tableau structuré non initialisé.                                                                           |
' | -403   | Position de ligne hors limites lors de l'ajout d'une ligne                                                  |
' | -404   | Le nom de l'index du tableau structuré & pTableauStructure.Name & n'est pas défini.                         |
' | -405   | La colonne d'index & pNomIndex & n'existe pas dans le tableau & pTableauStructure.Name                      |
' | -406   | Le nom de l'index du tableau structuré & pTableauStructure.Name & n'est pas défini.                         |
' | -407   | La colonne d'index & pNomIndex & n'existe pas dans le tableau & pTableauStructure.Name                      |
' | -408   | LigneSuivanteParIndex appelé sans PremiereLigneParIndex préalable.                                          |
' | -409   | La colonne & Name & n'existe pas dans le tableau & pTableauStructure.Name                                   |
' | -410   | Position de ligne hors limites lors de la lecture d'une ligne                                               |
' | -411   | Le nom de la colonne est vide.                                                                              |
' | -412   | La colonne & NomColonne & existe déjà.                                                                      |
' | -413   | Position de colonne hors limites.                                                                           |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

' Tableau structuré
Private pTableauStructure As ListObject
' Nom de l'index du tableau structuré
Private pNomIndex As String

' Indicateur de fin de la recherche séquentielle sur l'index
Private pFinRechercheParIndex As Boolean
' Résultat de la recherche d'une clé par l'index
Private pLigneNonTrouvee As Boolean

' Numéro de la première ligne du tableau structuré dans la feuille
Private pNumeroLigneEnteteTabStruct As Long
' Numéro de la première occurrence trouvée lors d'une recherche séquentielle sur l'index
Private pNumeroLignePremiereOcc As Long

' Cellule trouvée lors d'une recherche
Private pCelluleTabStruc As Range

' Filtres du tableau structuré
Dim pListeFiltres As TS_Filtre_Liste

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : HeaderRowRange
' Rôle      : Numéro de ligne de l'en-tête du tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Property Get HeaderRowRange() As Long
    
    If pNumeroLigneEnteteTabStruct = 0 Then
        Err.Raise -401, "TS_Tableau.HeaderRowRange", "Tableau structuré non initialisé."
    Else
        HeaderRowRange = pNumeroLigneEnteteTabStruct
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : ListObject
' Rôle      : pointer sur un tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Property Get ListObject() As ListObject

    Set ListObject = pTableauStructure
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : IsEmpty
' Rôle      : Ligne vide ?
'-------------------------------------------------------------------------------------------------------------------------
Property Get IsEmpty() As Boolean

    Dim FirstRow As Range

    ' Tester séparément les objets vides sans utiliser de "Or" qui provoquerait une erreur si la 2ème condition est en erreur mais pas la première
    ' Test du 1er niveau de l'objet listObject qui peut être vide
    If pTableauStructure Is Nothing Then
        IsEmpty = True
        Exit Property
    End If
    ' Test du niveau suivant qui peut être vide
    If pTableauStructure.DataBodyRange Is Nothing Then
        IsEmpty = True
        Exit Property
    End If
    ' Si une seule ligne est présente, on vérifie si elle est vide
    If pTableauStructure.ListRows.Count = 1 Then
        Set FirstRow = pTableauStructure.DataBodyRange.Rows(1)
        IsEmpty = (Application.CountA(FirstRow) = 0)
    Else
        IsEmpty = False
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LigneNonTrouvee
' Rôle      : Indicateur de réussite de la recherche d'une ligne par l'index
'-------------------------------------------------------------------------------------------------------------------------
Property Get LigneNonTrouvee() As Boolean
    
    LigneNonTrouvee = pLigneNonTrouvee

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : FinRechercheParIndex
' Rôle      : Dernière ligne de la recherche par l'index trouvée
'-------------------------------------------------------------------------------------------------------------------------
Property Get FinRechercheParIndex() As Boolean
    
    FinRechercheParIndex = pFinRechercheParIndex

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : EnsureDataBodyRange
' Rôle      : Garantit que DataBodyRange est initialisé (tableau non "instable")
'-------------------------------------------------------------------------------------------------------------------------
Private Sub EnsureDataBodyRange()
    
    ' Les tableaux structurés Excel ont la particularité d'afficher une première ligne dans la feuille, mais cette ligne n'existe pas forcément dans le tableau structuré.
    ' Si un accès est réalisé sur le tableau structuré vide alors une erreur 91 est retournée. Afin d'éviter cette erreur 91, une ligne est créée dans le tableau structuré.
    If pTableauStructure Is Nothing Then
        Err.Raise -401, "TS_Tableau.EnsureDataBodyRange", "Tableau structuré non initialisé."
    End If

    If pTableauStructure.DataBodyRange Is Nothing Then
        ' Crée une ligne vide pour stabiliser le tableau
        pTableauStructure.ListRows.Add
    End If
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : HasColumn
' Rôle      : Vérifie l'existence d'une colonne par son nom
'-------------------------------------------------------------------------------------------------------------------------
Public Function HasColumn(ByVal NomColonne As String) As Boolean
    
    Dim lc As listColumn
    
    HasColumn = False
    If pTableauStructure Is Nothing Then Exit Function

    For Each lc In pTableauStructure.ListColumns
        If StrComp(lc.Name, NomColonne) = 0 Then
            HasColumn = True
            Exit Function
        End If
    Next lc
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : AjouterLigne
' Rôle      : Ajoute une ligne après une position donnée ou à la fin du tableau
' Paramètre : Position (Long)
'-------------------------------------------------------------------------------------------------------------------------
Public Function AjouterLigne(Optional Position As Long = 0) As TS_Ligne

    If pTableauStructure Is Nothing Then
        Err.Raise -402, "TS_Tableau.AjouterColonne", "Tableau structuré non initialisé."
    End If
    
    Set AjouterLigne = New TS_Ligne

    ' Vérifier que la position est valide
    If Position < 0 Or Position > pTableauStructure.ListRows.Count + 1 Then
        Err.Raise -403, "TS_Tableau.AjouterLigne", "Position de ligne hors limites."
    End If
    
    ' Si la position n'est pas renseignée (= 0) ou que le tableau est vide
    If Position = 0 Or pTableauStructure.ListRows.Count = 0 Then
        AjouterLigne.Init pTableauStructure.ListRows.Add(), Me
    Else
        AjouterLigne.Init pTableauStructure.ListRows.Add(Position), Me
    End If
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : AjouterColonne
' Rôle      : Ajoute une colonne après une position donnée ou après la dernière colonne de droite du tableau
' Paramètre : NomColonne (string)
'             Position (Long)
'-------------------------------------------------------------------------------------------------------------------------
Public Sub AjouterColonne(NomColonne As String, Optional Position As Long = 0)
  
    Dim Colonne As listColumn
    
    If pTableauStructure Is Nothing Then
        Err.Raise -402, "TS_Tableau.AjouterColonne", "Tableau structuré non initialisé."
    End If
    ' V2rifier que le nom de la  colonne est renseigné
    If Trim$(NomColonne) = "" Then
        Err.Raise -411, "TS_Tableau.AjouterColonne", "Le nom de la colonne est vide."
    End If
    ' Vérifier que la colonne n'existe pas déjà
    If Me.HasColumn(NomColonne) Then
        Err.Raise -412, "TS_Tableau.AjouterColonne", "La colonne """ & NomColonne & """ existe déjà."
    End If
    ' Vérifier la position de la colonne ajoutée
    If Position < 0 Or Position > pTableauStructure.ListColumns.Count + 1 Then
        Err.Raise -413, "TS_Tableau.AjouterColonne", "Position de colonne hors limites."
    End If

    If Position = 0 Then
        Set Colonne = pTableauStructure.ListColumns.Add()
    Else
        Set Colonne = pTableauStructure.ListColumns.Add(Position)
    End If
    Colonne.Name = NomColonne
  
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : LigneParPosition
' Rôle      : Pointer sur la ligne sélectionnée par son numéro dans le tableau
' Paramètre : Position (Long)
'-------------------------------------------------------------------------------------------------------------------------
Public Function LigneParPosition(ByVal Position As Long) As TS_Ligne
    
    ' Eviter les erreurs 91 dans les tableaux structurés vides
    Call EnsureDataBodyRange

    If Position < 1 Or Position > pTableauStructure.ListRows.Count Then
        Err.Raise -410, "TS_Tableau.LigneParPosition", "Position de ligne hors limites."
    End If
    
    Set LigneParPosition = New TS_Ligne
    LigneParPosition.Init pTableauStructure.ListRows(Position), Me
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : LigneParIndex
' Rôle      : Pointer sur la ligne sélectionnée par son identifiant dans le tableau
' Paramètre : IndexValue (Variant)
'-------------------------------------------------------------------------------------------------------------------------
Public Function LigneParIndex(IndexValue As Variant, Optional MatchCase As Boolean = False) As TS_Ligne
    
    Dim rCelluleTabStruc As Range
    
    ' Effacer les filtres afin de pouvoir utiliser la méthode "Find" qui ne cherche pas dans les lignes masquées
    Call EffacerFiltres

    Select Case True
        ' Si le nom de l'index du tableau structuré n'est pas renseigné, la recherche ne fonctionne pas
        Case pNomIndex = ""
            Err.Raise -404, "TS_Tableau.LigneParIndex", "Le nom de l'index du tableau structuré """ & pTableauStructure.Name & """ n'est pas défini."
        ' Si le tableau structuré est vide alors le résultat est négatif
        Case IsEmpty
            pLigneNonTrouvee = True
            Set LigneParIndex = Nothing
        Case Not HasColumn(pNomIndex)
            Err.Raise -405, "TS_Tableau.LigneParIndex", "La colonne d'index """ & pNomIndex & """ n'existe pas dans le tableau """ & pTableauStructure.Name & """."
        Case Else
            ' Vérifie qu'il existe au moins une ligne dans le tableau structuré afin de gérer les premières lignes affichées mais vide pour le tableau structuré
            Call EnsureDataBodyRange
            ' Définir tous les paramètres lors d'une recherche afin de pas réutiliser à tort un paramètre initialisé par une autre recherche
            Set rCelluleTabStruc = pTableauStructure.ListColumns(pNomIndex).DataBodyRange.Find( _
                                    What:=IndexValue, LookIn:=xlValues, LookAt:=xlWhole, MatchByte:=False, SearchFormat:=False, _
                                    SearchOrder:=xlByColumns, SearchDirection:=xlNext, MatchCase:=MatchCase)
            If rCelluleTabStruc Is Nothing Then
                pLigneNonTrouvee = True
                Set LigneParIndex = Nothing
            Else
                pLigneNonTrouvee = False
                Set LigneParIndex = LigneParPosition(rCelluleTabStruc.Row - pNumeroLigneEnteteTabStruct)
            End If
    End Select
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : PremiereLigneParIndex
' Rôle      : Recherche la première ligne qui contient une donnée dans l'index du tableau structuré
' Paramètre : IndexValue (String)
'-------------------------------------------------------------------------------------------------------------------------
Public Function PremiereLigneParIndex(Optional IndexValue As String, Optional MatchCase As Boolean = False) As TS_Ligne
    
    ' Initialisation de la recherche
    Set pCelluleTabStruc = Nothing
    pFinRechercheParIndex = True
    pNumeroLignePremiereOcc = 0

    ' Effacer les filtres afin de pouvoir utiliser la méthode "Find" qui ne cherche pas dans les lignes masquées
    Call EffacerFiltres

    Select Case True
        Case pNomIndex = ""
            Err.Raise -406, "TS_Tableau.PremiereLigneParIndex", "Le nom de l'index du tableau structuré """ & pTableauStructure.Name & """ n'est pas défini."
        Case IsEmpty
            Set PremiereLigneParIndex = Nothing
        Case Not HasColumn(pNomIndex)
            Err.Raise -407, "TS_Tableau.PremiereLigneParIndex", "La colonne d'index """ & pNomIndex & """ n'existe pas dans le tableau """ & pTableauStructure.Name & """."
        Case Else
            ' Eviter les erreurs 91 dans les tableaux structurés vides
            Call EnsureDataBodyRange
            Set pCelluleTabStruc = pTableauStructure.ListColumns(pNomIndex).DataBodyRange
            Set pCelluleTabStruc = pCelluleTabStruc.Find(What:=IndexValue, LookIn:=xlValues, LookAt:=xlWhole, MatchByte:=False, _
                                                        SearchOrder:=xlByColumns, After:=pCelluleTabStruc.Cells(pCelluleTabStruc.Cells.Count), _
                                                        SearchDirection:=xlNext, MatchCase:=MatchCase, SearchFormat:=False)
            If pCelluleTabStruc Is Nothing Then
                pFinRechercheParIndex = True
                Set PremiereLigneParIndex = Nothing
            Else
                pFinRechercheParIndex = False
                pNumeroLignePremiereOcc = pCelluleTabStruc.Row - pNumeroLigneEnteteTabStruct
                Set PremiereLigneParIndex = LigneParPosition(pNumeroLignePremiereOcc)
            End If
    End Select
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : LigneSuivanteParIndex
' Rôle      : Recherche la ligne suivante qui contient une donnée dans l'index du tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Public Function LigneSuivanteParIndex() As TS_Ligne
    
    Dim lPosIndex As Long
    
    If pFinRechercheParIndex Then
        Set LigneSuivanteParIndex = Nothing
        Exit Function
    End If
    
    If pCelluleTabStruc Is Nothing Then
        Err.Raise -408, "TS_Tableau.LigneSuivanteParIndex", "LigneSuivanteParIndex appelé sans PremiereLigneParIndex préalable."
    End If
    
    Set pCelluleTabStruc = pTableauStructure.ListColumns(pNomIndex).DataBodyRange.FindNext(After:=pCelluleTabStruc)
    ' La fonction FindNext trouvera toujours une ligne si la 1ère recherche a été exécutée avec succès
    ' Par conséquent, on ne teste pas le résultat de la recherche, cet appel ne doit pas être réalisé si l'appel PremiereLigneParIndex n'a pas été réalisé
    lPosIndex = pCelluleTabStruc.Row - pNumeroLigneEnteteTabStruct
    ' Si la cellule trouvée correspond à celle trouvée avec PremiereLigneParIndex alors la recherche est terminée (retour au point de départ)
    If lPosIndex = pNumeroLignePremiereOcc Then
        Set LigneSuivanteParIndex = Nothing
        pFinRechercheParIndex = True
    Else
        pFinRechercheParIndex = False
        Set LigneSuivanteParIndex = LigneParPosition(lPosIndex)
    End If
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Init
' Rôle      : Initialise l'objet ListRow
' Paramètre : NomTableau (String)
'             NomIndex (String)
'             Classeur (Workbook)
'-------------------------------------------------------------------------------------------------------------------------
Public Sub Init(ByVal NomTableau As String, Optional ByVal NomIndex As String, Optional ByVal Classeur As Workbook, Optional ByVal NomFeuille As String)
  
    Dim wsFeuille As Worksheet, ObjTableauStructure As ListObject
  
    ' Si aucun classeur n'a été passé en paramètre
    If Classeur Is Nothing Then
        ' Parcourt tous les classeurs ouverts
        For Each Classeur In Workbooks
            If Not EstFeuilleExistante(Classeur, NomFeuille) Then
                ' Parcourt toutes les feuilles du classeur
                For Each wsFeuille In Classeur.Worksheets
                    ' Parcourt toutes les listes d'objets
                    For Each ObjTableauStructure In wsFeuille.ListObjects
                        If StrComp(ObjTableauStructure.Name, NomTableau) = 0 Then
                            Set pTableauStructure = ObjTableauStructure
                            pNomIndex = NomIndex
                            pNumeroLigneEnteteTabStruct = ObjTableauStructure.HeaderRowRange.Row
                            Exit Sub
                        End If
                    Next ObjTableauStructure
                Next wsFeuille
            Else
                Set wsFeuille = Classeur.Worksheets(NomFeuille)
                ' Parcourt toutes les listes d'objets
                For Each ObjTableauStructure In wsFeuille.ListObjects
                    If StrComp(ObjTableauStructure.Name, NomTableau) = 0 Then
                        Set pTableauStructure = ObjTableauStructure
                        pNomIndex = NomIndex
                        pNumeroLigneEnteteTabStruct = ObjTableauStructure.HeaderRowRange.Row
                        Exit Sub
                    End If
                Next ObjTableauStructure
            End If
        Next Classeur
    Else
        If Not EstFeuilleExistante(Classeur, NomFeuille) Then
            For Each wsFeuille In Classeur.Worksheets
                ' Parcourt toutes les listes d'objets
                For Each ObjTableauStructure In wsFeuille.ListObjects
                    If StrComp(ObjTableauStructure.Name, NomTableau) = 0 Then
                        Set pTableauStructure = ObjTableauStructure
                        pNomIndex = NomIndex
                        pNumeroLigneEnteteTabStruct = ObjTableauStructure.HeaderRowRange.Row
                        Exit Sub
                    End If
                Next ObjTableauStructure
            Next wsFeuille
        Else
            Set wsFeuille = Classeur.Worksheets(NomFeuille)
            ' Parcourt toutes les listes d'objets
            For Each ObjTableauStructure In wsFeuille.ListObjects
                If StrComp(ObjTableauStructure.Name, NomTableau) = 0 Then
                    Set pTableauStructure = ObjTableauStructure
                    pNomIndex = NomIndex
                    pNumeroLigneEnteteTabStruct = ObjTableauStructure.HeaderRowRange.Row
                    Exit Sub
                End If
            Next ObjTableauStructure
        End If
    End If
    
    Err.Raise -400, "TS_Tableau.Init", "Nom de tableau structuré """ & NomTableau & """ non trouvé dans le classeur """ & IIf(Classeur Is Nothing, ActiveWorkbook.Name, Classeur.Name) & """."
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Colonne
' Rôle      : Pointer sur la colonne dans le tableau dont le numéro / nom correspond à Index
' Paramètre : Index (Variant)
'-------------------------------------------------------------------------------------------------------------------------
Public Function Colonne(Index As Variant) As TS_Colonne
    
    ' Eviter les erreurs 91 dans les tableaux structurés vides
    Call EnsureDataBodyRange
    Set Colonne = New TS_Colonne
    Colonne.Init pTableauStructure.ListColumns(Index), Me
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : NumeroColonne
' Rôle      : Pointer sur la colonne dans le tableau dont le numéro / nom correspond à Index
' Paramètre : Name (String)
'-------------------------------------------------------------------------------------------------------------------------
Public Function NumeroColonne(Name As String) As Long

    If Not HasColumn(Name) Then
        Err.Raise -409, "TS_Tableau.NumeroColonne", "La colonne """ & Name & """ n'existe pas dans le tableau """ & pTableauStructure.Name & """."
    End If
    NumeroColonne = pTableauStructure.ListColumns(Name).Index

End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Delete
' Rôle      : Effacer le contenu d'un tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Public Sub Delete()

    Call EffacerFiltres

    If Not pTableauStructure.DataBodyRange Is Nothing Then
        pTableauStructure.DataBodyRange.Delete
    End If

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : AutoFit
' Rôle      : Ajuster les colonne du tableaus structuré
'-------------------------------------------------------------------------------------------------------------------------
Public Sub AutoFit()
    
    If Not pTableauStructure Is Nothing Then
        pTableauStructure.Range.Columns.AutoFit
    End If
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : EffacerFiltres
' Rôle      : Supprime les filtres du tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Public Sub EffacerFiltres()
    
    ' Si aucun filtre n'est présent, VBA génère une erreur
    On Error Resume Next
    If Not pTableauStructure Is Nothing Then
        If Not pTableauStructure.AutoFilter Is Nothing Then
            pTableauStructure.AutoFilter.ShowAllData
        End If
    End If
    On Error GoTo 0

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : CopierVers
' Rôle      : Copie les données vers un autre tableau structuré sans conversion des textes numériques en nombres
'-------------------------------------------------------------------------------------------------------------------------
Public Sub CopierVers(ByVal Target As TS_Tableau)
    
    ' ListObject source et destination
    Dim loSource As ListObject, loDestination As ListObject
    Dim srcData As Range, dstData As Range
    
    Set loSource = Me.ListObject
    Set loDestination = Target.ListObject
    
    Set srcData = loSource.DataBodyRange
    ' Si la table source est vide alors on arrête la copie afin de ne pas générer d'erreur (tableau structuré inexistant)
    If Me.IsEmpty Then
        Exit Sub
    End If
    Set dstData = loDestination.DataBodyRange

    ' Ajuste la taille du tableau Destination si nécessaire
    If dstData.Rows.Count <> srcData.Rows.Count Then
        loDestination.Resize loDestination.Range.Resize(srcData.Rows.Count + 1)
        Set dstData = loDestination.DataBodyRange
    End If

    With dstData
        .Value2 = srcData.Value2
        srcData.Copy
        .PasteSpecial xlPasteFormats
    End With
        
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : CopierColonnesVers
' Rôle      : Copie les données vers un autre tableau structuré sans conversion des textes numériques en nombres
'-------------------------------------------------------------------------------------------------------------------------
Public Sub CopierColonnesVers(ByVal Target As TS_Tableau)

    Dim loSource As ListObject
    Dim loDestination As ListObject
    Dim colSource As listColumn
    Dim colDestination As listColumn
    Dim lNbreLignes As Long
    
    Set loSource = Me.ListObject
    Set loDestination = Target.ListObject
    
    ' Vérifier si la source est vide
    If loSource.DataBodyRange Is Nothing Then Exit Sub

    lNbreLignes = loSource.ListRows.Count

    ' Redimensionner la destination
    If loDestination.ListRows.Count <> lNbreLignes Then
        loDestination.Resize loDestination.Range.Resize(lNbreLignes + 1, loDestination.ListColumns.Count)
    End If

    ' Copier les colonnes communes
    For Each colSource In loSource.ListColumns
        If Target.HasColumn(colSource.Name) Then
            Set colDestination = loDestination.ListColumns(colSource.Name)
            With colDestination.DataBodyRange
                .Value2 = colSource.DataBodyRange.Value2
                colSource.DataBodyRange.Copy
                .PasteSpecial xlPasteFormats
            End With
        End If
    Next colSource

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : SauvegarderFiltres
' Rôle      : Sauvegarder les filtres du tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Public Sub SauvegarderFiltres()

    ' Initialiser la liste des filtres
    Set pListeFiltres = New TS_Filtre_Liste
    pListeFiltres.Sauvegarder pTableauStructure
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : RestaurerFiltres
' Rôle      : Restaurer les filtres du tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Public Sub RestaurerFiltres()

    pListeFiltres.Restaurer pTableauStructure
    Set pListeFiltres = Nothing
    
End Sub

Private Sub Class_Terminate()

    Set pListeFiltres = Nothing
    Set pTableauStructure = Nothing
    
End Sub
