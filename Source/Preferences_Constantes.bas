Attribute VB_Name = "Preferences_Constantes"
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
' Constantes et Enum liées à la feuille "Préférences"
'-------------------------------------------------------------------------------------------------------------------------

' Tableau structuré qui contient les préférences
Global Const PREF_NOM_TS_PREFERENCES = "tPreferences"
' Nom des colonnes du tableau structuré
Global Const PREF_LIBELLE_COLONNE_VALEUR = "Valeur"
Global Const PREF_LIBELLE_COLONNE_PARAMETRE = "Paramètre"

' Nom de la feuille qui contient les préférences
Global Const PREF_NOM_FEUILLE_PREFERENCES = "Préférences"

Global Const PREF_LIB_PARAM_ENCODAGE = "Encodage"
Global Const PREF_LIB_PARAM_FIN_LIGNE = "Fin de lignes"
Global Const PREF_LIB_PARAM_SEPAR_CSV = "Séparateur CSV"
Global Const PREF_LIB_PARAM_SEPAR_DEC = "Séparateur des décimales (Nombres)"
Global Const PREF_LIB_PARAM_SEPAR_DEC_HORODATAGE = "Séparateur des décimales (Horodatages)"
Global Const PREF_LIB_PARAM_INDIC_TXT = "Indicateur de texte"
Global Const PREF_LIB_PARAM_ENTETE_CSV = "En-tête du fichier CSV"
Global Const PREF_LIB_PARAM_SUPPR_ESPACES_GAUCHE = "Suppr. espaces à gauche (Ltrim)"
Global Const PREF_LIB_PARAM_SUPPR_ESPACES_DROITE = "Suppr. espaces à droite (Rtrim)"
Global Const PREF_LIB_PARAM_ECRIRE_FLUX = "Ecriture du résultat"
Global Const PREF_LIB_PARAM_CPTE_RENDU = "Générer un compte-rendu"
Global Const PREF_LIB_PARAM_REPERTOIRE = "Répertoire de travail"
Global Const PREF_LIB_PARAM_VERIF_COL = "Vérification des colonnes lors de l'importation"
Global Const PREF_LIB_PARAM_COULEUR_COMPAR = "Couleur pour marquer les différences lors d'une comparaison"
Global Const PREF_LIB_PARAM_PARSER_CSV = "Parser CSV"
Global Const PREF_LIB_PARAM_DEVELOPPEUR = "Mode Développeur"

