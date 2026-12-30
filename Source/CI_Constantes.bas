Attribute VB_Name = "CI_Constantes"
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
' CI_Constantes : Constantes pour le contrat d'interface de gestion des tables
'-------------------------------------------------------------------------------------------------------------------------

Option Explicit
Option Compare Text

'-------------------------------------------------------------------------------------------------------------------------
Global Const TS_LISTE_TABLES_NOM = "tListeTables"
Global Const TS_LISTE_TABLES_NOM_TABLE = "Nom Table"
Global Const TS_LISTE_TABLES_ALIAS = "Alias"
Global Const TS_LISTE_TABLES_SCHEMA = "Schéma SGBD"

'-------------------------------------------------------------------------------------------------------------------------
' Numéro de la lgine qui contient le nom de la table
Global Const CI_NUMERO_LIGNE_NOM_TABLE = 2
' Numéro de la ligne qui contient le nom des colonnes
Global Const CI_NUMERO_LIGNE_NOM_COLONNE = 3
' Libellé présent dans la colonne Table
Global Const CI_LIBELLE_NOM_TABLE = "Table"

'-------------------------------------------------------------------------------------------------------------------------
' Numéro de la colonne qui contient le libellé "table"
Global Const CI_NUMERO_COLONNE_LIB_TABLE = 1
' Numéro de la colonne qui contient le nom de la table
Global Const CI_NUMERO_COLONNE_NOM_TABLE = 2

'-------------------------------------------------------------------------------------------------------------------------
' Libellé du tableau structuré qui contient le contrat d'interface
Global Const TS_CTR_INTERFACE_NOM = "tContratInterface"
Global Const TS_CTR_INTERFACE_NOM_FEUILLE = "Contrat Interface"

'-------------------------------------------------------------------------------------------------------------------------
' Nom des  colonnes du tableau structuré tContratInterfaceCSV
Global Const TS_CTR_INTERFACE_NOM_TABLE = "Nom Table"
Global Const TS_CTR_INTERFACE_ATTRIBUT = "Attribut"
Global Const TS_CTR_INTERFACE_TYPE_DONNEES = "Type"
Global Const TS_CTR_INTERFACE_LONGUEUR = "Longueur"
Global Const TS_CTR_INTERFACE_CLE_PRIMAIRE = "Clé Primaire"
Global Const TS_CTR_INTERFACE_NULL = "Nullable"
Global Const TS_CTR_INTERFACE_FORMAT = "Format"
Global Const TS_CTR_INTERFACE_TABLE_REFERENCEE = "Table référencée"
Global Const TS_CTR_INTERFACE_CLE_ETRANGERE = "Clé étrangère"

'-------------------------------------------------------------------------------------------------------------------------
' Année pivot si le format de date ne contient pas le siècle
Global Const CI_ANNEE_PIVOT_DATE_SANS_SIECLE = 50
