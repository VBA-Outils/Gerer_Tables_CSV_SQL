VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TS_Filtre_Caracteristiques"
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
' | Module de classe : TS_Filtre_Caracteristiques                                                                        |
' | Descritpion      : Caractéristiques d'un filtre pour une colonne de tableau structuré                                |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Nom                            | Type               | Description                                                    |
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | NomColonne                     | String             | Nom de la colonne                                              |
' | Active                         | boolean            | Filtre actif                                                   |
' | Operator                       | string             | Opérateur du filtre (OU, ET)                                   |
' | IsMultiSelection               | Boolean            | Filtre multi-sélections                                        |
' +--------------------------------+--------------------+----------------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | LoadFromFilter                 | Définir le filtre d'une colonne                                                     |
' | Apply                          | Appliquer le filtre à la colonne                                                    |
' +--------------------------------+-------------------------------------------------------------------------------------+

Option Explicit

' Nom de la colonne
Private pNomColonne As String
' Filtre actif
Private pActive As Boolean
' Critères de sélection du filtre
Private pCritere1 As Variant
Private pCritere2 As Variant
' opérateur du filtre
Private pOperateur As Long

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomColonne
' Rôle      : Nom de la colonne
'-------------------------------------------------------------------------------------------------------------------------
Public Property Get NomColonne() As String

    NomColonne = pNomColonne

End Property

Public Property Let NomColonne(ByVal Value As String)
    
    pNomColonne = Value

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Active
' Rôle      : Filtre actif pour la colonne
'-------------------------------------------------------------------------------------------------------------------------
Public Property Get Active() As Boolean
    
    Active = pActive

End Property

Public Property Let Active(ByVal Value As Boolean)
    
    pActive = Value

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Operator
' Rôle      : Opérateur du filtre (OR, AND)
'-------------------------------------------------------------------------------------------------------------------------
Public Property Get Operator() As Long
    
    Operator = pOperateur

End Property

Public Property Let Operator(ByVal Value As Long)
    
    pOperateur = Value

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : IsMultiSelection
' Rôle      : Est un filtre avec plusieurs critères de sélection ?
'-------------------------------------------------------------------------------------------------------------------------
Public Property Get IsMultiSelection() As Boolean

    If Not pActive Then
        Exit Property
    End If
    
    Select Case pOperateur
        Case xlFilterValues
            IsMultiSelection = IsArray(pCritere1)
    End Select

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : LoadFromFilter
' Rôle      : Charger le filtre de la colonne
'-------------------------------------------------------------------------------------------------------------------------
Public Sub LoadFromFilter(ByVal NomColonne As String, ByVal Filtre As Filter)

    pNomColonne = NomColonne
    pActive = Filtre.On

    If Not pActive Then
        Exit Sub
    End If
    
    On Error Resume Next
    pOperateur = Filtre.Operator
    pCritere1 = Filtre.Criteria1
    pCritere2 = Filtre.Criteria2
    On Error GoTo 0

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Apply
' Rôle      : Appliquer le filtre de la colonne
'-------------------------------------------------------------------------------------------------------------------------
Public Sub Apply(ByVal TableauStructure As ListObject)

    Dim FieldIndex As Long

    ' Si aucun filtre actif pour cette colonne
    If Not pActive Then
        Exit Sub
    End If

    ' Récupère la position de la colonne dans le tableau structuré
    FieldIndex = TableauStructure.ListColumns(pNomColonne).Index

    ' Si c'est un filtre multi sélection
    If IsMultiSelection Then
        TableauStructure.Range.AutoFilter Field:=FieldIndex, Criteria1:=pCritere1, Operator:=xlFilterValues
    ElseIf IsEmpty(pCritere2) Then
        TableauStructure.Range.AutoFilter Field:=FieldIndex, Criteria1:=pCritere1
    Else
        TableauStructure.Range.AutoFilter Field:=FieldIndex, Criteria1:=pCritere1, Operator:=pOperateur, Criteria2:=pCritere2
    End If

End Sub

