Attribute VB_Name = "CSV_Enum"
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
' CSV_Enum : Enum pour les macros des fichiers CSV
'-------------------------------------------------------------------------------------------------------------------------

Option Explicit
Option Compare Text

'-------------------------------------------------------------------------------------------------------------------------
' Enum des types de données pris en charge par la classe
'-------------------------------------------------------------------------------------------------------------------------
Public Enum CsvDataTypeEnum
    CSV_DATA_TYPE_NON_DEFINI = 0
    CSV_DATA_TYPE_BIGINT = 1
    CSV_DATA_TYPE_BOOLEAN = 2
    CSV_DATA_TYPE_CHARACTER_VARYING = 3
    CSV_DATA_TYPE_DATE = 4
    CSV_DATA_TYPE_DECIMAL = 5
    CSV_DATA_TYPE_DOUBLE_PRECISION = 6
    CSV_DATA_TYPE_INTEGER = 7
    CSV_DATA_TYPE_NUMERIC = 8
    CSV_DATA_TYPE_REAL = 9
    CSV_DATA_TYPE_SMALLINT = 10
    CSV_DATA_TYPE_TEXT = 11
    CSV_DATA_TYPE_TIME = 12
    CSV_DATA_TYPE_TIMESTAMP = 13
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Enum de l'encodage OpenText
'-------------------------------------------------------------------------------------------------------------------------
Public Enum EncodageOpenTextEnum
    CSV_ENCODAGE_OPEN_TEXT_UTF8 = 65001
    CSV_ENCODAGE_OPEN_TEXT_UTF7 = 65000
    'CSV_ENCODAGE_OPEN_TEXT_WINDOWS_ANSI = xlWindows
    CSV_ENCODAGE_OPEN_TEXT_ALPHA_OCCID_WINDOWS = 1252
    'CSV_ENCODAGE_OPEN_TEXT_ALPHA_OCCID_ISO = 28591
    CSV_ENCODAGE_OPEN_TEXT_EUROPE_CENTRALE_WINDOWS = 1250
    CSV_ENCODAGE_OPEN_TEXT_CYRILLIQUE_WINDOWS = 1251
    'CSV_ENCODAGE_OPEN_TEXT_GREC_WINDOWS = 1253
    'CSV_ENCODAGE_OPEN_TEXT_IBM_EBCDIC_FRANCE = 1147
    'CSV_ENCODAGE_OPEN_TEXT_ARABE_ISO = 28596
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Enum du séparateur des données dans un fichier CSV
'-------------------------------------------------------------------------------------------------------------------------
Public Enum SeparateurCsvEnum
    CSV_SEPARATEUR_POINT_VIRGULE = 1
    CSV_SEPARATEUR_VIRGULE = 2
    CSV_SEPARATEUR_ESPACE = 3
    CSV_SEPARATEUR_TABULATION = 4
    CSV_SEPARATEUR_AUTRE = 5
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Enum des caractéristiques de l'en-tête du fichier CSV : Nom de la table, nom des colonnes, les 2 ou aucun en-tête
'-------------------------------------------------------------------------------------------------------------------------
Public Enum EnteteFichierEnum
    CSV_ENTETE_FICHIER_SANS = 1
    CSV_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES = 2
    CSV_ENTETE_FICHIER_NOM_TABLE = 3
    CSV_ENTETE_FICHIER_LISTE_COLONNES = 4
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Enum de séparation entre la partie entière et la partie décimale d'un nombre : virgule ou point
'-------------------------------------------------------------------------------------------------------------------------
Public Enum SeparateurDecimalesEnum
    CSV_SEPARATEUR_DECIMALES_VIRGULE = 1
    CSV_SEPARATEUR_DECIMALES_POINT = 2
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Enum de l'indicateur de texte dans un fichier CSV : apostrophe ou guillemet
'-------------------------------------------------------------------------------------------------------------------------
Public Enum IndicateurTexteEnum
    CSV_INDIC_TXT_AUCUN = 1
    CSV_INDIC_TXT_APOSTROPHE = 2
    CSV_INDIC_TXT_GUILLEMET = 3
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Enum du parser CSV à utiliser
'-------------------------------------------------------------------------------------------------------------------------
Public Enum ParserCsvEnum
    CSV_PARSER_SPLIT = 1
    CSV_PARSER_OPEN_TEXT = 2
End Enum
