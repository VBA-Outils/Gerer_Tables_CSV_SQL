VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TS_Ligne"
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
' |  1.04   | 27/12/2026 | Utiliser la fonction ColumnByName pour la propriété Value afin de gérer les erreurs.          |
' +---------+------------+-----------------------------------------------------------------------------------------------+
'
' +----------------------------------------------------------------------------------------------------------------------+
' | Module de classe : TS_Ligne                                                                                          |
' | Descritpion      : Encapsulage de ListRow                                                                            |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Nom                            | Type               | Description                                                    |
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | ListRow                        |                    | Objet listRow                                                  |
' | Parent                         |                    | Parent de l'objet listRow                                      |
' | Value                          |                    | Valeur de la colonne                                           |
' | Value                          | String, Value      | Modifie la valeur de la colonne                                |
' | Position                       |                    | Retourne la position de la ligne dans le tableau structuré     |
' | Range                          |                    | Retourne l'objet Range de la ligne                             |
' | Address                        |                    | Retourne l'adresse de la ligne TS_Ligne                        |
' | ColumnByPosition               |                    | Retourne l'objet Range qui correspond à la position            |
' | ColumnByName                   |                    | Retourne l'objet Range qui correspond au nom de la colonne     |
' +--------------------------------+--------------------+----------------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Init                           | Initiliase l'objet TS_Ligne                                                         |
' | Delete                         | Supprime une ligne d'un tableau structuré                                           |
' | ClearContents                  | Efface le contenu de la ligne                                                       |
' | GetValue                       | Ecrit une valeur dans une colonne donnée                                            |
' | SetValue                       | Lit une valeur dans une colonne donnée                                              |
' +--------------------------------+-------------------------------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -420   | Index de colonne hors limites.                                                                              |
' | -421   | La colonne & Name & n'existe pas dans le tableau & pListTable.ListObject.Name                               |
' | -422   | Objet xlTable parent non initialisé.                                                                        |
' | -423   | Objet ListRow non initialisé.                                                                               |
' | -424   | Index de colonne hors limites.                                                                              |
' | -425   | La colonne & Name & n'existe pas dans le tableau & pListTable.ListObject.Name                               |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

Private pListRow As ListRow
Private pListTable As TS_Tableau

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : ListRow
' Rôle      : Retourne l'objet ListRow
'-------------------------------------------------------------------------------------------------------------------------
Property Get ListRow() As ListRow
    
    Set ListRow = pListRow

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Parent
' Rôle      : Retourne l'objet parent de ListRow
'-------------------------------------------------------------------------------------------------------------------------
Property Get Parent() As TS_Tableau
    
    Set Parent = pListTable

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Value
' Paramètre : Name (String) -> nom de la colonne
' Rôle      : Retourne la valeur de la colonne
'-------------------------------------------------------------------------------------------------------------------------
Property Get Value(Name As String)
    
    Value = ColumnByName(Name).Value2

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Value
' Rôle      : Modifie une colonne avec une valeur
'-------------------------------------------------------------------------------------------------------------------------
Property Let Value(Name As String, Value As Variant)
    
    ColumnByName(Name).Value2 = Value

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Position
' Rôle      : Retourne la position de la ligne dans le tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Property Get Position() As Long
    
    Position = pListRow.Index

End Property

'-------------------------------------------------------------------------------------------------------------------------
'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Range
' Rôle      : Retourne les cellules qui constituent la ligne
'-------------------------------------------------------------------------------------------------------------------------
Property Get Range() As Range
    
    Set Range = pListRow.Range

End Property

'-------------------------------------------------------------------------------------------------------------------------
'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Address
' Rôle      : Retourne l'adresse de la ligne
'-------------------------------------------------------------------------------------------------------------------------
Property Get Address() As String
    
    Address = pListRow.Range.Address

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : IsEmpty
' Rôle      : Ligne vide ?
'-------------------------------------------------------------------------------------------------------------------------
Property Get IsEmpty() As Boolean
    
    IsEmpty = Application.CountA(pListRow.Range) = 0

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : ColumnByPosition
' Rôle      : Retourne la cellule qui correspond à la position de la colonne sur la ligne
' Paramètre : Position (Long)
'-------------------------------------------------------------------------------------------------------------------------
Property Get ColumnByPosition(Position As Long) As Range
    
    If Position < 1 Or Position > pListTable.ListObject.ListColumns.Count Then
        Err.Raise -420, "TS_Ligne.ColumnByPosition", "Index de colonne hors limites."
    End If
    
    Set ColumnByPosition = pListRow.Range(Position)

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : ColumnByName
' Rôle      : Retourne la cellule qui correspond au nom de la colonne sur la ligne
' Paramètre : Name (string)
'-------------------------------------------------------------------------------------------------------------------------
Property Get ColumnByName(Name As String) As Range
    
    If Not pListTable.HasColumn(Name) Then
        Err.Raise -421, "TS_Ligne.ColumnByName", "La colonne """ & Name & """ n'existe pas dans le tableau """ & pListTable.ListObject.Name & """."
    End If
    
    Set ColumnByName = pListRow.Range(pListRow.Parent.ListColumns(Name).Index)

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Colonne
' Rôle      : Retourne un objet TS_Colonne par nom ou index
'-------------------------------------------------------------------------------------------------------------------------
Public Function Colonne(ByVal ColumnId As Variant) As TS_Colonne
    
    Dim xlCol As TS_Colonne
    
    ' Eviter les erreurs 91 dans les tableaux structurés vides
    Call EnsureDataBodyRange

    Set xlCol = New TS_Colonne

    ' Par nom
    If VBA.VarType(ColumnId) = vbString Then
        If Not pListTable.HasColumn(ColumnId) Then
            Err.Raise -425, "TS_Ligne.Colonne", "La colonne """ & ColumnId & """ n'existe pas dans le tableau """ & pListTable.ListObject.Name & """."
        End If
        xlCol.Init pListTable.ListObject.ListColumns(ColumnId), pListTable
        Set Colonne = xlCol
        Exit Function
    End If

    ' Par index
    If ColumnId < 1 Or ColumnId > pListTable.ListObject.ListColumns.Count Then
        Err.Raise -424, "TS_Ligne.Colonne", "Index de colonne hors limites."
    End If

    xlCol.Init pListTable.ListObject.ListColumns(ColumnId), pListTable
    Set Colonne = xlCol

End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ClearContents
' Rôle      : Effacer le contenu de la ligne
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ClearContents()
    
    pListRow.Range.ClearContents

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : EnsureDataBodyRange
' Rôle      : Garantit que DataBodyRange est initialisé (tableau non "instable")
'-------------------------------------------------------------------------------------------------------------------------
Private Sub EnsureDataBodyRange()
    
    If pListTable Is Nothing Then
        Err.Raise -422, "TS_Ligne.EnsureDataBodyRange", "Objet xlTable parent non initialisé."
    End If

    If pListRow Is Nothing Then
        Err.Raise -423, "TS_Ligne.EnsureDataBodyRange", "Objet ListRow non initialisé."
    End If

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Init
' Rôle      : Initialise l'objet ListRow
' Paramètre : ListRow (ListRow)
'             Parent (xlTable)
'-------------------------------------------------------------------------------------------------------------------------
Public Sub Init(ListRow As ListRow, Parent As TS_Tableau)
  
  Set pListRow = ListRow
  Set pListTable = Parent

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Delete
' Rôle      : Supprime la ligne
'-------------------------------------------------------------------------------------------------------------------------
Public Sub Delete()
    
    If Not pListRow Is Nothing Then
        pListRow.Delete
        Set pListRow = Nothing
    End If

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : SetValue
' Rôle      : Écrit une valeur dans une colonne donnée
'-------------------------------------------------------------------------------------------------------------------------
Public Sub SetValue(ByVal ColumnId As Variant, ByVal Value As Variant)
    
    Dim xlCol As TS_Colonne
    
    ' Eviter les erreurs 91 dans les tableaux structurés vides
    Call EnsureDataBodyRange
    Set xlCol = Colonne(ColumnId)
    xlCol.SetValue pListRow.Index, Value

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : GetValue
' Rôle      : Lit une valeur dans une colonne donnée
'-------------------------------------------------------------------------------------------------------------------------
Public Function GetValue(ByVal ColumnId As Variant) As Variant
    
    Dim xlCol As TS_Colonne
    
    ' Eviter les erreurs 91 dans les tableaux structurés vides
    Call EnsureDataBodyRange
    Set xlCol = Colonne(ColumnId)
    GetValue = xlCol.GetValue(pListRow.Index)

End Function
