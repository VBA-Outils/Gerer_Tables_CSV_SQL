VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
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

Private Sub Workbook_Open()

    ' Vérifier que les feuilles "Contrat Interface", "Préférences", "Domaines de valeurs" sont protégées
    If Worksheets(DV_NOM_FEUILLE_DOMAINE_VALEURS).ProtectContents = False Then
        Call ProtegerFeuille(Worksheets(DV_NOM_FEUILLE_DOMAINE_VALEURS), Contents:=True, AllowSorting:=True, AllowFiltering:=True, Password:=MOT_DE_PASSE_FEUILLE_PROTEGEE)
    End If
    If Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE).ProtectContents = False Then
        Call ProtegerFeuille(Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), Contents:=True, AllowSorting:=True, AllowFiltering:=True, Password:=MOT_DE_PASSE_FEUILLE_PROTEGEE)
    End If
    If Worksheets(PREF_NOM_FEUILLE_PREFERENCES).ProtectContents = False Then
        Call ProtegerFeuille(Worksheets(PREF_NOM_FEUILLE_PREFERENCES), Contents:=True, AllowSorting:=True, AllowFiltering:=True, Password:=MOT_DE_PASSE_FEUILLE_PROTEGEE)
    End If
 
End Sub
