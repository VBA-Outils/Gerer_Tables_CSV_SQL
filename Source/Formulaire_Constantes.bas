Attribute VB_Name = "Formulaire_Constantes"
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

'-------------------------------------------------------------------------------------------------------------------------
' Caractéristiques de la console de suivi
'-------------------------------------------------------------------------------------------------------------------------
' Nombre de lignes affichées dans la console de suivi
Global Const FORM_NB_LIGNES_CONSOLE = 15
' Nombre de caractères sur une ligne de la console (sans l'ascenseur)
Global Const FORM_NB_CARACTERES_PAR_LIGNE = 100

'-------------------------------------------------------------------------------------------------------------------------
' Liste des fonctionnalités
'-------------------------------------------------------------------------------------------------------------------------
Global Const FORM_EXEC_IMPORTER_CSV = "Importer un fichier CSV"
Global Const FORM_EXEC_EXPORTER_CSV = "Exporter la table dans un fichier CSV"
Global Const FORM_EXEC_EXPORTER_SQL = "Exporter la table dans une requête SQL (INSERT)"
Global Const FORM_EXEC_COMPARER_2_CLASSEURS = "Comparer une table dans 2 fichiers différents"
Global Const FORM_EXEC_GENERER_REQUETE = "Générer une requête d'insertion à partir de la structure"
Global Const FORM_EXEC_VERIFIER_CSV = "Contrôler la saisie d'une table à exporter dans un fichier CSV"
Global Const FORM_EXEC_VERIFIER_SQL = "Contrôler la saisie d'une table à exporter dans une requête SQL"
Global Const FORM_EXEC_CHARGER_CSV = "Ouvrir un fichier CSV dans un nouveau classeur pour comparaison"
Global Const FORM_EXEC_CREER_TABLES = "Réactualiser / créer des feuilles avec les tables"
Global Const FORM_EXEC_COPIER_MDD = "Copier les tables du fichier source dans le fichier cible"

'-------------------------------------------------------------------------------------------------------------------------
' Libellés des encodages : limités aux encodages communs à ADODB et OpenText afin de pouvoir importer avec OpenText, les
' contrôles préliminaires du fichier sont faits avec ADODB.
'-------------------------------------------------------------------------------------------------------------------------
Global Const FORM_ENCODAGE_ADODB_UTF8 = "UTF-8"
Global Const FORM_ENCODAGE_ADODB_UTF8_BOM = "UTF-8 BOM"
Global Const FORM_ENCODAGE_ADODB_UTF7 = "UTF-7"
Global Const FORM_ENCODAGE_ADODB_WINDOWS_1250 = "Europe centrale (Windows)"
Global Const FORM_ENCODAGE_ADODB_WINDOWS_1251 = "Cyrillique (Windows)"
Global Const FORM_ENCODAGE_ADODB_WINDOWS_1252 = "Alphabet occidental (Windows)"

'-------------------------------------------------------------------------------------------------------------------------
' Liste déroulante des fins de ligne
'-------------------------------------------------------------------------------------------------------------------------
Global Const FORM_FIN_DE_LIGNE_WINDOW = "Windows (CR+LF)"
Global Const FORM_FIN_DE_LIGNE_UNIX = "Unix (LF)"
Global Const FORM_FIN_DE_LIGNE_MAC = "Mac (CR)"

'-------------------------------------------------------------------------------------------------------------------------
' Liste déroulante du séparateur du fichier CSV
'-------------------------------------------------------------------------------------------------------------------------
Global Const FORM_SEPARATEUR_CSV_POINT_VIRGULE = "Point-virgule"
Global Const FORM_SEPARATEUR_CSV_VIRGULE = "Virgule"
Global Const FORM_SEPARATEUR_CSV_ESPACE = "Espace"
Global Const FORM_SEPARATEUR_CSV_TABULATION = "Tabulation"
Global Const FORM_SEPARATEUR_CSV_AUTRE = "Autre"

'-------------------------------------------------------------------------------------------------------------------------
' Liste déroulante des caractéritiques de l'en-tête du fichier CSV
'-------------------------------------------------------------------------------------------------------------------------
Global Const FORM_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES = "Noms de la table et des colonnes"
Global Const FORM_ENTETE_FICHIER_SANS = "Aucun"
Global Const FORM_ENTETE_FICHIER_NOM_TABLE = "Nom de la table"
Global Const FORM_ENTETE_FICHIER_LISTE_COLONNES = "Nom des colonnes"

'-------------------------------------------------------------------------------------------------------------------------
' Liste déroulante du séparateur des nombres décimaux
'-------------------------------------------------------------------------------------------------------------------------
Global Const FORM_SEPARATEUR_DECIMALES_VIRGULE = ","
Global Const FORM_SEPARATEUR_DECIMALES_POINT = "."

'-------------------------------------------------------------------------------------------------------------------------
' Liste déroulante des indicateurs de texte dans le fichier CSV
'-------------------------------------------------------------------------------------------------------------------------
Global Const FORM_INDIC_APOSTROPHE = "'"
Global Const FORM_INDIC_AUCUN = "Aucun"
Global Const FORM_INDIC_GUILLEMET = """"

'-------------------------------------------------------------------------------------------------------------------------
' Ecriture du fichier CSV / requête SQL dans un fichier ou le presse-papiers
'-------------------------------------------------------------------------------------------------------------------------
Global Const FORM_ECRIRE_FLUX_FICHIER = "Fichier"
Global Const FORM_ECRIRE_FLUX_PRESSE_PAPIERS = "Presse-papiers"

'-------------------------------------------------------------------------------------------------------------------------
' Parser des fichiers CSV
'-------------------------------------------------------------------------------------------------------------------------
Global Const FORM_PARSER_SPLIT = "Fonction VBA Split"
Global Const FORM_PARSER_OPEN_TEXT = "Fonction OpenText (Performance)"

'-------------------------------------------------------------------------------------------------------------------------
' Ecriture du résultat dans un flux : fichier ou presse-papiers
'-------------------------------------------------------------------------------------------------------------------------
Global Const FORM_ECRITURE_FLUX_FICHIER = "Fichier"
Global Const FORM_ECRITURE_FLUX_PRESSE_PAPIERS = "Presse-papiers"

'-------------------------------------------------------------------------------------------------------------------------
' Mode développeur
'-------------------------------------------------------------------------------------------------------------------------
Global Const FORM_MODE_DEV_OUI = "Oui"
Global Const FORM_MODE_DEV_NON = "Non"

'-------------------------------------------------------------------------------------------------------------------------
' Choix (Oui/Non) d'une option
'-------------------------------------------------------------------------------------------------------------------------
Global Const FORM_CHOIX_OUI = "Oui"
Global Const FORM_CHOIX_NON = "Non"
