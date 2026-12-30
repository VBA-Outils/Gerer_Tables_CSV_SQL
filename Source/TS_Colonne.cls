VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TS_Colonne"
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
' +---------+------------+-----------------------------------------------------------------------------------------------+
'
' +----------------------------------------------------------------------------------------------------------------------+
' | Module de classe : TS_Colonne                                                                                        |
' | Descritpion      : Encapsulage de ListColumn                                                                         |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Nom                            | Type               | Description                                                    |
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Parent                         | xlTable            | Objet parent de listColumn                                     |
' | listColumn                     | listColumn         | Objet listColumn                                               |
' | Name                           | String             | Nom de la colonne                                              |
' | Index                          | Long               | Numéro de la colonne dans le tableau structuré                 |
' | IsEmpty                        | Boolean            | Colonne vide ?                                                 |
' | TotalValue                     | Variant            | Valeur totale de la colonne si présente                        |
' +--------------------------------+--------------------+----------------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Init                           | Initialise l'objet ListColumn                                                       |
' | ClearContents                  | Efface le contenu de la colonne pour une ligne donnée                               |
' | SetValue                       | Ecrit une valeur dans une ligne donnée                                              |
' | GetValue                       | Lis une valeur d'une ligne donnée                                                   |
' +--------------------------------+-------------------------------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -430   | Objet xlTable parent non initialisé.                                                                        |
' | -431   | Objet ListColumn non initialisé.                                                                            |
' | -432   | Index de ligne hors limites.                                                                                |
' | -433   | Index de ligne hors limites.                                                                                |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

Private pListTable As TS_Tableau
Private pListColumn As listColumn

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Parent
' Rôle      : Récupérer le tableau structuré qui contient la colonne
'-------------------------------------------------------------------------------------------------------------------------
Property Get Parent() As TS_Tableau
    
    Set Parent = pListTable

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : listColumn
' Rôle      : Objet ListColumn
'-------------------------------------------------------------------------------------------------------------------------
Property Get listColumn() As listColumn
    
    Set listColumn = pListColumn

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Name
' Rôle      : Nom de la colonne
'-------------------------------------------------------------------------------------------------------------------------
Property Get Name() As String
    
    Name = pListColumn.Name

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Index
' Rôle      : Numéro de la colonne
'-------------------------------------------------------------------------------------------------------------------------
Property Get Index() As Long
    
    Index = pListColumn.Index

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : IsEmpty
' Rôle      : Colonne vide ?
'-------------------------------------------------------------------------------------------------------------------------
Property Get IsEmpty() As Boolean
    
    If pListColumn.DataBodyRange Is Nothing Then
        IsEmpty = True
    Else
        IsEmpty = (Application.CountA(pListColumn.DataBodyRange) = 0)
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : TotalValue
' Rôle      : Valeur de la colonne Total
'-------------------------------------------------------------------------------------------------------------------------
Property Get TotalValue() As Variant
    
    If Not pListColumn.Total Is Nothing Then
        TotalValue = pListColumn.Total.Value
    Else
        TotalValue = Null
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Init
' Rôle      : Initialise l'objet ListColumn
' Paramètre : listColumn (listColumn)
'             Parent (xlTable)
'-------------------------------------------------------------------------------------------------------------------------
Public Sub Init(listColumn As listColumn, Parent As TS_Tableau)
    
    Set pListColumn = listColumn
    Set pListTable = Parent

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : EnsureDataBodyRange
' Rôle      : Garantit que DataBodyRange est initialisé (tableau non "instable")
'-------------------------------------------------------------------------------------------------------------------------
Private Sub EnsureDataBodyRange()
    
    If pListTable Is Nothing Then
        Err.Raise -430, "TS_Colonne.EnsureDataBodyRange", "Objet xlTable parent non initialisé."
    End If

    If pListColumn Is Nothing Then
        Err.Raise -431, "TS_Colonne.EnsureDataBodyRange", "Objet ListColumn non initialisé."
    End If

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ClearContents
' Rôle      : Effacer le contenu de la colonne
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ClearContents()

    ' Eviter les erreurs 91 dans les tableaux structurés vides
    Call EnsureDataBodyRange

    If Not pListColumn.DataBodyRange Is Nothing Then
        pListColumn.DataBodyRange.ClearContents
    End If
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : SetValue
' Rôle      : Ecrit une valeur dans une ligne donnée
'-------------------------------------------------------------------------------------------------------------------------
Public Sub SetValue(ByVal RowIndex As Long, ByVal Value As Variant)
    
    ' Eviter les erreurs 91 dans les tableaux structurés vides
    Call EnsureDataBodyRange

    If RowIndex < 1 Or RowIndex > pListTable.ListObject.ListRows.Count Then
        Err.Raise -432, "TS_Colonne.SetValue", "Index de ligne hors limites."
    End If

    pListColumn.DataBodyRange.Cells(RowIndex, 1).Value2 = Value

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : GetValue
' Rôle      : Lit une valeur dans une ligne donnée
'-------------------------------------------------------------------------------------------------------------------------
Public Function GetValue(ByVal RowIndex As Long) As Variant
    
    ' Eviter les erreurs 91 dans les tableaux structurés vides
    Call EnsureDataBodyRange

    If RowIndex < 1 Or RowIndex > pListTable.ListObject.ListRows.Count Then
        Err.Raise -433, "TS_Colonne.GetValue", "Index de ligne hors limites."
    End If

    GetValue = pListColumn.DataBodyRange.Cells(RowIndex, 1).Value

End Function
