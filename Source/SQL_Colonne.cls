VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SQL_Colonne"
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
' | Module de classe : SQL_Colonne                                                                                       |
' | Descritpion      : Gestion d'une colonne d'une table pour exportation vers une requête SQL d'insertion               |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Nom                            | Type               | Description                                                    |
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Nom                            | String             | Nom de la colonne                                              |
' | DataType                       | SqlDataTypeEnum    | Type de données de la colonne                                  |
' | DataTypeStr                    | String             | Type de données                                                |
' | LongueurAttribut               | String             | longueur de l'attribut                                         |
' | Longueur                       |                    | Longueur totale de l'attribut                                  |
' | LngPartieEntiere               |                    | Longueur de la partie entière                                  |
' | LngPartieDecimale              |                    | Longueur de la partie décimale                                 |
' | EstNull                        | Boolean            | Attribut peut être Null                                        |
' | ClePrimaire                    | Boolean            | Clé primaire                                                   |
' | Format                         | String             | format des dates et horodatages                                |
' | FormatLocal                    |                    | Format local                                                   |
' | NomTableReferencee             | String             | Nom de la table référencée                                     |
' | NomCleEtrangere                | String             | Nom de la clé étrangère                                        |
' +--------------------------------+--------------------+----------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -350   | Nom de la colonne non renseigné dans le contrat d'interface.                                                |
' | -351   | Le type de données doit être défini au préalable & IIf(pNom = , .,  pour la colonne & pNom )                |
' | -352   | Longueur de la colonne non numérique & Longueur & & IIf(pNom = , .,  pour la colonne & pNom )               |
' | -353   | Longueur de la colonne non numérique & Longueur & & IIf(pNom = , .,  pour la colonne & pNom )               |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

Public Enum SqlDataTypeEnum
    SQL_DATA_TYPE_NON_DEFINI = 0
    SQL_DATA_TYPE_BIGINT = 1
    'SQL_DATA_TYPE_BIGSERIAL = 2
    'SQL_DATA_TYPE_BIT = 3
    'SQL_DATA_TYPE_BIT_VARYING = 4
    SQL_DATA_TYPE_BOOLEAN = 5
    'SQL_DATA_TYPE_BOX = 6
    'SQL_DATA_TYPE_BYTEA = 7
    SQL_DATA_TYPE_CHARACTER = 8
    SQL_DATA_TYPE_CHARACTER_VARYING = 9
    'SQL_DATA_TYPE_CIDR = 10
    'SQL_DATA_TYPE_CIRCLE = 11
    SQL_DATA_TYPE_DATE = 12
    SQL_DATA_TYPE_DECIMAL = 13
    SQL_DATA_TYPE_DOUBLE_PRECISION = 14
    'SQL_DATA_TYPE_INET = 15
    SQL_DATA_TYPE_INTEGER = 16
    'SQL_DATA_TYPE_INTERVAL = 17
    'SQL_DATA_TYPE_JSON = 18
    'SQL_DATA_TYPE_JSONB = 19
    'SQL_DATA_TYPE_LINE = 20
    'SQL_DATA_TYPE_LSEG = 21
    'SQL_DATA_TYPE_MACADDR = 22
    'SQL_DATA_TYPE_MACADDR8 = 23
    'SQL_DATA_TYPE_MONEY = 24
    SQL_DATA_TYPE_NUMERIC = 25
    'SQL_DATA_TYPE_PATH = 26
    'SQL_DATA_TYPE_PG_LSN = 26
    'SQL_DATA_TYPE_PG_SNAPSHOT = 28
    'SQL_DATA_TYPE_POINT = 29
    'SQL_DATA_TYPE_POLYGON = 30
    SQL_DATA_TYPE_REAL = 31
    SQL_DATA_TYPE_SMALLINT = 32
    'SQL_DATA_TYPE_SMALLSERIAL = 33
    'SQL_DATA_TYPE_SERIAL = 34
    SQL_DATA_TYPE_TEXT = 35
    SQL_DATA_TYPE_TIME_WITHOUT_TIME_ZONE = 36
    'SQL_DATA_TYPE_TIME_WITH_TIME_ZONE = 37
    SQL_DATA_TYPE_TIMESTAMP_WITHOUT_TIME_ZONE = 38
    'SQL_DATA_TYPE_TIMESTAMP_WITH_TIME_ZONE = 39
    'SQL_DATA_TYPE_TSQUERY = 40
    'SQL_DATA_TYPE_TSVECTOR = 41
    'SQL_DATA_TYPE_TXID_SNAPSHOT = 42
    'SQL_DATA_TYPE_UUID = 43
    'SQL_DATA_TYPE_XML = 44
End Enum

' Nom de l'attribut (colonne)
Private pNom As String
' Type de données
Public DataType As SqlDataTypeEnum
' Longueur de la donnée
Private pLongueur As Long
' Longueur de l'attribut (partie entière si numérique)
Private pLngPartieEntiere As Long
' Longueur de l'attribut (partie décimale si numérique)
Private pLngPartieDecimale As Long
' Valeur Null autorisée
Public EstNull As Boolean
' Fait partie de la clé primaire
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
' Erreurs   : -350 Nom non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let Nom(Nom As String)
    
    If Trim$(Nom) = "" Then
        Err.Raise -350, "SQL_Colonne.Nom", "Nom de la colonne non renseigné dans le contrat d'interface."
    Else
        pNom = LCase$(Nom)
    End If

End Property

Property Get Nom() As String
    
    Nom = pNom

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : DataType
' Rôle      : Type de données d'une colonne
' Paramètre : DataType (SqlDataTypeEnum)
'-------------------------------------------------------------------------------------------------------------------------
Property Let DataTypeStr(DataTypeStr As String)

    Select Case DataTypeStr
        Case "char"
            DataType = SQL_DATA_TYPE_CHARACTER
        Case "varchar", "character varying"
            DataType = SQL_DATA_TYPE_CHARACTER_VARYING
        Case "text"
            DataType = SQL_DATA_TYPE_TEXT
        Case "smallint"
            DataType = SQL_DATA_TYPE_SMALLINT
        Case "integer"
            DataType = SQL_DATA_TYPE_INTEGER
        Case "bigint"
            DataType = SQL_DATA_TYPE_BIGINT
        Case "real"
            DataType = SQL_DATA_TYPE_REAL
        Case "double"
            DataType = SQL_DATA_TYPE_DOUBLE_PRECISION
        Case "date"
            DataType = SQL_DATA_TYPE_DATE
        Case "time"
            DataType = SQL_DATA_TYPE_TIME_WITHOUT_TIME_ZONE
        Case "timestamp"
            DataType = SQL_DATA_TYPE_TIMESTAMP_WITHOUT_TIME_ZONE
        Case "decimal"
            DataType = SQL_DATA_TYPE_DECIMAL
        Case "numeric"
            DataType = SQL_DATA_TYPE_NUMERIC
        Case "boolean"
            DataType = SQL_DATA_TYPE_BOOLEAN
    End Select
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LongueurAttribut
' Rôle      : largeur de la colonne
' Paramètre : Longueur (string)
' Erreurs   : -351 Type de donnée non défini
'             -352 Longueur d'attribut de type "char" non numérique
'             -353 Longueur d'attribut de type "decimal" non numérique
'-------------------------------------------------------------------------------------------------------------------------
Property Let LongueurAttribut(Longueur As String)

    Dim aNombres() As String
    
    If DataType = SQL_DATA_TYPE_NON_DEFINI Then
        Err.Raise -351, "SQL_Colonne.LongueurAttribut", "Contrat d'interface invalide : Le type de données doit être défini au préalable" & IIf(pNom = "", ".", " pour la colonne """ & pNom & """.")
    Else
        Select Case DataType
            Case SQL_DATA_TYPE_CHARACTER, SQL_DATA_TYPE_CHARACTER_VARYING:
                If IsNumeric(Longueur) Then
                    pLongueur = CLng(Longueur)
                Else
                    Err.Raise -352, "SQL_Colonne.LongueurAttribut", "Contrat d'interface invalide : Longueur de la colonne non numérique """ & Longueur & """" & IIf(pNom = "", ".", " pour la colonne """ & pNom & """.")
                End If
            Case SQL_DATA_TYPE_DECIMAL, SQL_DATA_TYPE_NUMERIC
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
                    Err.Raise -353, "SQL_Colonne.LongueurAttribut", "Contrat d'interface invalide : Longueur de la colonne non numérique """ & Longueur & """" & IIf(pNom = "", ".", " pour la colonne """ & pNom & """.")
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
        Case SQL_DATA_TYPE_DATE, SQL_DATA_TYPE_TIMESTAMP_WITHOUT_TIME_ZONE
            pFormatLocal = Format
            ' Convertir le format local au format US accepté par la fonction VBA Format
            pFormat = Replace$(Replace$(Replace$(pFormatLocal, "J", "D"), "A", "Y"), ",", ".")
        Case Else
            pFormat = Format
            pFormatLocal = pFormat
    End Select

End Property

Property Get Format() As String
    
    Format = pFormat

End Property

Property Get FormatLocal() As String
    
    FormatLocal = pFormatLocal

End Property
