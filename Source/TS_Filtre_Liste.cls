VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TS_Filtre_Liste"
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
' | Module de classe : TS_Filtre_Liste                                                                                   |
' | Descritpion      : Gestion des filtres d'un tableau structuré                                                        |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Nom                            | Type               | Description                                                    |
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Count                          | Long               | Nombre de filtres                                              |
' | Item                           | String             | Caractéristiques d'un filtre                                   |
' +--------------------------------+--------------------+----------------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Sauvegarder                    | Sauvegarder les filtres d'un tableau structuré                                      |
' | Restaurer                      | Restaurer les filtres d'un tableau structuré                                        |
' | ReinitialiserSauvegarde        | Supprimer la liste des filtres sauvegardée                                          |
' | EffacerFiltres                 | Effacer les filtres d'un tableau structuré                                          |
' +--------------------------------+-------------------------------------------------------------------------------------+

Option Explicit

' Liste des filtres du tableau structuré
Private pListeFiltres As Collection

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Class_Initialize
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Class_Initialize()

    Set pListeFiltres = New Collection

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Count
' Rôle      : Nombre de filtres
'-------------------------------------------------------------------------------------------------------------------------
Public Property Get Count() As Long

    Count = pListeFiltres.Count

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Item
' Rôle      : Caractéristique d'un filtre
'-------------------------------------------------------------------------------------------------------------------------
Public Property Get Item(ByVal Index As Long) As TS_Filtre_Caracteristiques

    Set Item = pListeFiltres(Index)

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Sauvegarder
' Rôle      : Sauvegarder les filtres
'-------------------------------------------------------------------------------------------------------------------------
Public Sub Sauvegarder(ByVal TableauStructure As ListObject)

    Dim IcCol As Long

    Dim Filtre As Filter
    Dim ColFilter As TS_Filtre_Caracteristiques

    Set pListeFiltres = New Collection
    For IcCol = 1 To TableauStructure.ListColumns.Count
        Set Filtre = TableauStructure.AutoFilter.Filters(IcCol)
        If Filtre.On Then
            Set ColFilter = New TS_Filtre_Caracteristiques
            ColFilter.LoadFromFilter TableauStructure.ListColumns(IcCol).Name, Filtre
            pListeFiltres.Add ColFilter
        End If
    Next IcCol

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Restaurer
' Rôle      : Restaurer les filtres
'-------------------------------------------------------------------------------------------------------------------------
Public Sub Restaurer(ByVal TableauStructure As ListObject)

    Dim ColFilter As TS_Filtre_Caracteristiques

    EffacerFiltres TableauStructure
    For Each ColFilter In pListeFiltres
        ColFilter.Apply TableauStructure
    Next ColFilter

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : EffacerFiltres
' Rôle      : Effacer les filtres du tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Private Sub EffacerFiltres(ByVal TableauStructure As ListObject)

    If TableauStructure Is Nothing Then Exit Sub

    On Error Resume Next
    If TableauStructure.AutoFilter.FilterMode Then
        TableauStructure.AutoFilter.ShowAllData
    End If
    On Error GoTo 0

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Supprimer la liste des filtres
' Rôle      : Nom de la colonne
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ReinitialiserSauvegarde()

    Set pListeFiltres = New Collection

End Sub
