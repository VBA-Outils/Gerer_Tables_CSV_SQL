VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CSV_Colonne"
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
' | Module de classe : CSV_Colonne                                                                                       |
' | Descritpion      : Gestion d'une colonne d'une table pour importation depuis un fichier CSV ou exportation vers un   |
' |                    fichier CSV                                                                                       |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Nom                            | Type               | Description                                                    |
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | LongueurAttribut               | String             | Longueur de la donnée                                          |
' | Nom                            | String             | Nom de l'attribut (colonne)                                    |
' | DataType                       | CsvDataTypeEnum    | Type de données de l'attribut (colonne)                        |
' | DataTypeStr                    | String             | Type de données d'une colonne au format texte                  |
' | LongueurAttribut               | String             | Longueur de la donnée                                          |
' | EstNull                        | Boolean            | peut être Null ?                                               |
' | ClePrimaire                    | Boolean            | Clé primaire de la table                                       |
' | Format                         | String             | Format de la donnée si date ou horodatage                      |
' | NomTableReferencee             | String             | Clé étrangère et table référencée                              |
' | NomCleEtrangere                | String             |                                                                |
' +--------------------------------+--------------------+----------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -300   | Nom de la colonne non renseigné dans le contrat d'interface.                                                |
' | -301   | Le type de données doit être défini au préalable & IIf(pNom = , .,  pour la colonne & pNom )                |
' | -302   | Longueur de l'attribut non numérique & Longueur & & IIf(pNom = , .,  pour la colonne & pNom )               |
' | -303   | Longueur non numérique & Longueur & & IIf(pNom = , .,  pour la colonne & pNom )                             |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

' Nom de l'attribut (colonne)
Private pNom As String
' Type de données
Public DataType As CsvDataTypeEnum
' Longueur de la donnée
Private pLongueur As Long
' Longueur de l'attribut (partie entière si numérique)
Private pLngPartieEntiere As Long
' Longueur de l'attribut (partie décimale si numérique)
Private pLngPartieDecimale As Long
' Valeur Null autorisée
Public EstNull As Boolean
' L'attribut fait partie de la clé primaire ?
Public ClePrimaire As Boolean
' Format des données de type date ou horodatage
Private pFormat As String
Private pFormatLocal As String
' L'attribut est une clé étrangère référencée dans une autre table ?
' Nom de la table référencée par une clé étrangère
Public NomTableReferencee As String
' Nom de la colonne référencée par une clé étrangère
Public NomCleEtrangere As String

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Nom
' Rôle      : Nom de la colonne
' Paramètre : Nom (string) -> Nom de la colonne
' Erreurs   : -300 Nom non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let Nom(Nom As String)
    
    If Trim$(Nom) = "" Then
        Err.Raise -300, "CSV_Colonne.Nom", "Nom de la colonne non renseigné dans le contrat d'interface."
    Else
        pNom = LCase$(Nom)
    End If

End Property

Property Get Nom() As String
    
    Nom = pNom

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : DataTypeStr
' Rôle      : Type de données d'une colonne au format texte
' Paramètre : DataType (string)
'-------------------------------------------------------------------------------------------------------------------------
Property Let DataTypeStr(DataTypeStr As String)

    Select Case DataTypeStr
        Case "char", "varchar"
            DataType = CSV_DATA_TYPE_CHARACTER_VARYING
        Case "text"
            DataType = CSV_DATA_TYPE_TEXT
        Case "smallint"
            DataType = CSV_DATA_TYPE_SMALLINT
        Case "integer"
            DataType = CSV_DATA_TYPE_INTEGER
        Case "bigint"
            DataType = CSV_DATA_TYPE_BIGINT
        Case "real"
            DataType = CSV_DATA_TYPE_REAL
        Case "double"
            DataType = CSV_DATA_TYPE_DOUBLE_PRECISION
        Case "date"
            DataType = CSV_DATA_TYPE_DATE
        Case "time"
            DataType = CSV_DATA_TYPE_TIME
        Case "timestamp"
            DataType = CSV_DATA_TYPE_TIMESTAMP
        Case "decimal"
            DataType = CSV_DATA_TYPE_DECIMAL
        Case "numeric"
            DataType = CSV_DATA_TYPE_NUMERIC
        Case "boolean"
            DataType = CSV_DATA_TYPE_BOOLEAN
    End Select
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LongueurAttribut
' Rôle      : largeur de la colonne
' Paramètre : Longueur (string)
' Erreurs   : -301 Type de donnée non défini
'             -302 Longueur d'attribut de type "char" non numérique
'             -303 Longueur d'attribut de type "decimal" non numérique
'-------------------------------------------------------------------------------------------------------------------------
Property Let LongueurAttribut(Longueur As String)

    Dim aNombres() As String
    
    If DataType = CSV_DATA_TYPE_NON_DEFINI Then
        Err.Raise -301, "CSV_Colonne.LongueurAttribut", "Contrat d'interface invalide : le type de données doit être défini au préalable" & IIf(pNom = "", ".", " pour la colonne """ & pNom & """.")
    Else
        Select Case DataType
            Case CSV_DATA_TYPE_CHARACTER_VARYING
                If IsNumeric(Longueur) Then
                    pLongueur = CLng(Longueur)
                Else
                    Err.Raise -302, "CSV_Colonne.LongueurAttribut", "Contrat d'interface invalide : longueur de l'attribut non numérique """ & Longueur & """" & IIf(pNom = "", ".", " pour la colonne """ & pNom & """.")
                End If
            Case CSV_DATA_TYPE_DECIMAL, CSV_DATA_TYPE_NUMERIC
                Longueur = Replace$(Longueur, ".", ",")
                If IsNumeric(Longueur) Then
                    aNombres = Split(Longueur, ",")
                    If UBound(aNombres) = 1 Then
                        pLngPartieDecimale = CLng(aNombres(1))
                    Else
                        pLngPartieDecimale = 0
                    End If
                    pLongueur = CLng(aNombres(0))
                    pLngPartieEntiere = pLongueur - pLngPartieDecimale
                Else
                    Err.Raise -303, "CSV_Colonne.LongueurAttribut", "Contrat d'interface invalide : longueur non numérique """ & Longueur & """" & IIf(pNom = "", ".", " pour la colonne """ & pNom & """.")
                End If
            Case Else
                pLongueur = 0
                pLngPartieEntiere = 0
                pLngPartieDecimale = 0
        End Select
    End If

End Property

Property Get Longueur() As Long
    
    Longueur = pLongueur

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LngPartieEntiere
' Rôle      : Retourne la longueur de la partie entière d'un nombre décimal
'-------------------------------------------------------------------------------------------------------------------------
Property Get LngPartieEntiere() As Long
    
    LngPartieEntiere = pLngPartieEntiere

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LngPartieDecimale
' Rôle      : Retourne la longueur de la partie décimale d'un nombre décimal
'-------------------------------------------------------------------------------------------------------------------------
Property Get LngPartieDecimale() As Long
    
    LngPartieDecimale = pLngPartieDecimale

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Format
' Rôle      : Format des données d'une colonne (date et horodatage)
' Paramètre : Format
'-------------------------------------------------------------------------------------------------------------------------
Property Let Format(Format As String)
    
    Select Case DataType
        Case CSV_DATA_TYPE_DATE, CSV_DATA_TYPE_TIMESTAMP
            pFormatLocal = Format
            ' Convertir le format local au format US accepté par la fonction VBA Format
            pFormat = Replace$(Replace$(Replace$(pFormat, "J", "D"), "A", "Y"), ",", ".")
        Case Else
            pFormat = Format
            pFormatLocal = Format
    End Select

End Property

Property Get Format() As String
    
    Format = pFormat

End Property

Property Get FormatLocal() As String
    
    FormatLocal = pFormatLocal

End Property
