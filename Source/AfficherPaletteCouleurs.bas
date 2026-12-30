Attribute VB_Name = "AfficherPaletteCouleurs"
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

'-------------------------------------------------------------------------------------------------------------------------
' Macro : macros communes à la gestion des fichiers CSV et des tables SQL
'-------------------------------------------------------------------------------------------------------------------------

' +--------------------------------+-------------------------------------------------------------------------------------+
' | Fonction / Procédure           | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | AjouterLigneContratInterface   | Ajouter une ou plusieurs nouvelles lignes dans le contrat d'interface               |
' +----------------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

Private Type ChooseColor
    lStructSize As Long
    hwndOwner As LongPtr
    hInstance As LongPtr
    rgbResult As Long
    lpCustColors As String
    Flags As Long
    lCustData As LongPtr
    lpfnHook As LongPtr
    lpTemplateName As String
End Type

' Déclaration de la palette de couleurs Windows
Private Declare PtrSafe Function ChooseColor Lib "comdlg32.dll" Alias "ChooseColorA" (pChoosecolor As ChooseColor) As Long
Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ChoisirCouleur
' Rôle      : Afficher la palette de couleurs Windows afin de sélectionner une couleur
' Résultat  : Retourne le numéro de la couleur choisie
'-------------------------------------------------------------------------------------------------------------------------
Public Function ChoisirCouleur() As Long

    Dim cc As ChooseColor
    Dim CustomColors(0 To 15) As Long

    cc.lStructSize = LenB(cc)
    cc.hwndOwner = GetActiveWindow()
    cc.lpCustColors = VarPtr(CustomColors(0))
    cc.Flags = &H1 Or &H2

    If ChooseColor(cc) <> 0 Then
        ChoisirCouleur = cc.rgbResult
    Else
        ChoisirCouleur = -1
    End If
    
End Function
