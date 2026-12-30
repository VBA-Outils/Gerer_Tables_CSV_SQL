VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CSV_Caracteristiques"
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
' | Module de classe : CSV_Caracteristiques                                                                              |
' | Descritpion      : Caractéristiques d'un fichier CSV                                                                 |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+-------------------------+-----------------------------------------------------------+
' | Nom                            | Type                    | Description                                               |
' +--------------------------------+-------------------------+-----------------------------------------------------------+
' | NomClasseur                    | String                  | Nom du classeur Excel dans lequel sera importé les        |
' |                                |                         | données                                                   |
' | NomClasseurContratInterface    | String                  | Nom du classeur Excel dans lequel se trouve le contrat    |
' |                                |                         | d'interface                                               |
' | NomTable                       | String                  | Nom de la table à importer                                |
' | Encodage                       | CharsetEnum             | Encodage du fichier CSV                                   |
' | SeparateurLigne                | LineSeparatorsEnum      | Séparateur de lignes dans le fichier                      |
' | SeparateurCsv                  | SeparateurCsvEnum       | Séparateur du fichier CSV                                 |
' | SeparateurCsvAutre             | String                  | Autre séparateur CSV                                      |
' | EnteteFichierCSV               | EnteteFichierEnum       | En-tête du fichier CSV                                    |
' | SeparateurDecimales            | SeparateurDecimalesEnum | Séparateur des décimales des nombres                      |
' | SeparDecimalesHorodatage       | SeparateurDecimalesEnum | Séparateur des décimales des horodatages CSV              |
' | IndicateurTexte                | IndicateurTexteEnum     | Indicateur de texte : ' ou " ou aucun                     |
' | NomFichierCsv                  | String                  | Nom du fichier à importer                                 |
' | SupprimerEspacesInutilesGauche | Boolean                 | Suppression des espaces inutiles à gauche                 |
' | SupprimerEspacesInutilesDroite | Boolean                 | Suppression des espaces inutiles à droite                 |
' +--------------------------------+-------------------------+-----------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -250   | Le classeur doit être défini avant le nom de la table.                                                      |
' | -251   | Le nom de la table n'est pas renseigné.                                                                     |
' | -252   | Le champ Commence par n'est pas renseigné.                                                                  |
' | -253   | L'encodage n'existe pas dans l'enum CharsetEnum.                                                            |
' | -254   | Le séparateur n'existe pas dans l'enum SeparateurLigne.                                                     |
' | -255   | Le séparateur n'existe pas dans l'enum SeparateurCsvEnum.                                                   |
' | -256   | Le séparateur CSV Autre n'est pas défini.                                                                   |
' | -257   | Le séparateur CSV n'est pas défini comme Autre.                                                             |
' | -258   | L'en-tête n'existe pas dans l'enum EnteteFichierEnum.                                                       |
' | -259   | Le séparateur de décimales n'existe pas dans l'enum SeparateurDecimalesEnum.                                |
' | -260   | Le séparateur de décimales n'existe pas dans l'enum SeparateurDecimalesEnum.                                |
' | -261   | Le séparateur de décimales n'existe pas dans l'enum IndicateurTexteEnum.                                    |
' | -262   | Le fichier & NomFichierCsv & n'existe pas.                                                                  |
' | -263   | Le fichier & NomFichierCsv & n'est pas renseigné.                                                           |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

' Classeur qui contient la table à mettre à jour
Private pNomClasseur As String
' Classeur qui contient le contrat d'interface
Private pNomClasseurCI As String
' Nom de la table
Private pNomTable As String
Private pCommencePar As String
' Encodage du fichier
Private pEncodageAdodb As CharsetEnum
' Separateur du fichier CSV
Private pSeparateurLigne As LineSeparatorsEnum
Private pSeparateurLigneStr As String
' Separateur du fichier Csv
Private pSeparateurCsv As SeparateurCsvEnum
Private pSeparateurCsvStr As String
Private pLngSeparateurCsvStr As Long
' Entete du fichier
Private pEnteteFichierCsv As EnteteFichierEnum
' Séparateur des décimales
Private pSeparateurDecimalesStr As String
Private pSeparDecimalesHorodatageStr As String
' Indicateur de texte
Private pIndicateurTexte As IndicateurTexteEnum
Private pIndicateurTexteStr As String
' Nom du fichier à importer
Private pNomFichierCSV As String
' Supprimer les espaces inutiles à droite ou à gauche
Public SupprimerEspacesInutilesDroite As Boolean
Public SupprimerEspacesInutilesGauche As Boolean
' Générer un compte-rendu
Public GenererCompteRendu As Boolean
' Alias du nom de la table
Public Alias As String

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomClasseur
' Rôle      : Nom du classeur Excel dans lequel sera importé le fichier CSV
' Paramètre : NomClasseur (string)
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomClasseur(NomClasseur As String)
    
    pNomClasseur = NomClasseur
    ' Par défaut, les 2 classeurs sont identiques (sauf pour l'importation dans un autre classeur)
    pNomClasseurCI = NomClasseur
    
End Property

Property Get NomClasseur() As String
    
    NomClasseur = pNomClasseur
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomClasseurContratInterface
' Rôle      : Nom du classeur Excel dans lequel se trouve le contrat d'interface
' Paramètre : NomClasseur (string)
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomClasseurContratInterface(NomClasseur As String)
    
    pNomClasseurCI = NomClasseur
    
End Property

Property Get NomClasseurContratInterface() As String
    
    NomClasseurContratInterface = pNomClasseurCI
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomTable
' Rôle      : Charge le contrat d'interface de la table à importer dans un dictionnaire
' Paramètre : NomTable (string)
' Erreurs   : -250 Classeur non défini
'             -251 Nom de table non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomTable(NomTable As String)

    Select Case True
        Case pNomClasseur = "" Or pNomClasseurCI = ""
            Err.Raise -250, "CSV_Caracteristiques.NomTable", "Le classeur doit être défini avant le nom de la table."
        Case Trim$(NomTable) = ""
            Err.Raise -251, "CSV_Caracteristiques.NomTable", "Le nom de la table n'est pas renseigné."
    End Select
    pNomTable = Trim$(NomTable)
    
End Property

Public Sub InitialiserNomTable()
    pNomTable = ""
End Sub

Property Get NomTable() As String

    NomTable = pNomTable
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : CommencePar
' Rôle      : Nom générique des tables à importer
' Paramètre : CommencePar (string)
' Erreurs   : -252 Classeur non défini
'-------------------------------------------------------------------------------------------------------------------------
Property Let CommencePar(CommencePar As String)

    If Trim$(CommencePar) = "" Then
        Err.Raise -252, "CSV_Caracteristiques.CommencePar", "Le champ ""Commence par"" n'est pas renseigné."""
    Else
        pCommencePar = Trim$(CommencePar)
    End If
    
End Property

Property Get CommencePar() As String

    CommencePar = pCommencePar
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Encodage
' Rôle      : Encodage du fichier CSV
' Paramètre : Encodage (CharsetEnum)
' Erreurs   : -253 encodage invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let EncodageAdodb(Encodage As CharsetEnum)

    Select Case Encodage
        Case AD_CHARSET_LATIN_1, AD_CHARSET_LATIN_2, AD_CHARSET_LATIN_4, AD_CHARSET_CYRILLIQUE, AD_CHARSET_GREC, AD_CHARSET_LATIN_5, AD_CHARSET_COREEN, AD_CHARSET_UTF_7, AD_CHARSET_UTF_8, AD_CHARSET_UTF_8_BOM, AD_CHARSET_CP_1250, AD_CHARSET_CP_1251, AD_CHARSET_CP_1252, AD_CHARSET_ARABE
            pEncodageAdodb = Encodage
        Case Else
            ' Si l'encodage est absent de l'enum ListeEncodage alors une erreur est retournée.
            ' La liste des encodages n'est pas exhaustive et doit être complétée si nécessaire.
            Err.Raise -253, "CSV_Caracteristiques.Encodage", "L'encodage n'existe pas dans l'enum CharsetEnum."
    End Select

End Property

Property Get EncodageAdodb() As CharsetEnum
    
    EncodageAdodb = pEncodageAdodb
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurLigne
' Rôle      : Séparateur de lignes dans le fichier CSV
' Paramètre : SeparateurLigne (LineSeparatorsEnum)
' Erreurs   : -254 séparateur de ligne invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparateurLigne(SeparateurLigne As LineSeparatorsEnum)

    Select Case SeparateurLigne
        Case AD_LINE_SEPARATOR_CR
            pSeparateurLigneStr = vbCr
            pSeparateurLigne = SeparateurLigne
        Case AD_LINE_SEPARATOR_LF
            pSeparateurLigneStr = vbLf
            pSeparateurLigne = SeparateurLigne
        Case AD_LINE_SEPARATOR_CR_LF
            pSeparateurLigneStr = vbCrLf
            pSeparateurLigne = SeparateurLigne
        Case Else
            Err.Raise -254, "CSV_Caracteristiques.SeparateurLigne", "Le séparateur n'existe pas dans l'enum SeparateurLigne."
    End Select

End Property

Property Get SeparateurLigne() As LineSeparatorsEnum
    
    SeparateurLigne = pSeparateurLigne

End Property

Property Get SeparateurLigneStr() As String
    
    SeparateurLigneStr = pSeparateurLigneStr
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurCsv
' Rôle      : Séparateur du fichier CSV
' Paramètre : SeparateurCsv (SeparateurCsvEnum)
' Erreurs   : -255 séparateur CSV invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparateurCSV(SeparateurCSV As SeparateurCsvEnum)

    Select Case SeparateurCSV
        Case CSV_SEPARATEUR_POINT_VIRGULE
            pSeparateurCsvStr = ";"
        Case CSV_SEPARATEUR_VIRGULE
            pSeparateurCsvStr = ","
        Case CSV_SEPARATEUR_ESPACE
            pSeparateurCsvStr = " "
        Case CSV_SEPARATEUR_TABULATION
            pSeparateurCsvStr = vbTab
        Case CSV_SEPARATEUR_AUTRE
            pSeparateurCsvStr = ""
        Case Else
            Err.Raise -255, "CSV_Caracteristiques.SeparateurCSV", "Le séparateur n'existe pas dans l'enum SeparateurCsvEnum."
    End Select
    pSeparateurCsv = SeparateurCSV
    pLngSeparateurCsvStr = Len(pSeparateurCsvStr)

End Property

Property Get SeparateurCSV() As SeparateurCsvEnum

    SeparateurCSV = pSeparateurCsv
    
End Property

Property Get LngSeparateurCsvStr() As Long

    LngSeparateurCsvStr = pLngSeparateurCsvStr
    
End Property

Property Get SeparateurCsvStr() As String

    SeparateurCsvStr = pSeparateurCsvStr
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurCsvAutre
' Rôle      : Autre séparateur du fichier CSV
' Paramètre : SeparateurCsvAutre (String)
' Erreurs   : -256 autre séparateur CSV non renseigné
'             -257 le type de séparateur CSV n'est pas "Autre"
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparateurCsvAutre(SeparateurCsvAutre As String)

    If pSeparateurCsv = CSV_SEPARATEUR_AUTRE Then
        If SeparateurCsvAutre <> "" Then
            pSeparateurCsvStr = SeparateurCsvAutre
            pLngSeparateurCsvStr = Len(pSeparateurCsvStr)
        Else
            Err.Raise -256, "CSV_Caracteristiques.SeparateurCsvAutre", "Le séparateur CSV Autre n'est pas défini."
        End If
    Else
        Err.Raise -257, "CSV_Caracteristiques.SeparateurCsvAutre", "Le séparateur CSV n'est pas défini comme Autre."
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : EnteteFichierCSV
' Rôle      : En-tête du fichier CSV
' Paramètre : Entete (EnteteFichierEnum)
' Erreurs   : -258 en-tête invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let EnteteFichierCSV(EnteteFichierCSV As EnteteFichierEnum)

    Select Case EnteteFichierCSV
        Case CSV_ENTETE_FICHIER_SANS, CSV_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES, CSV_ENTETE_FICHIER_NOM_TABLE, CSV_ENTETE_FICHIER_LISTE_COLONNES
            pEnteteFichierCsv = EnteteFichierCSV
        Case Else
            Err.Raise -258, "CSV_Caracteristiques.EnteteFichierCSv", "L'en-tête n'existe pas dans l'enum EnteteFichierEnum."
    End Select
    
End Property

Property Get EnteteFichierCSV() As EnteteFichierEnum

    EnteteFichierCSV = pEnteteFichierCsv
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurDecimales
' Rôle      : Séparateur des décimales des nombres
' Paramètre : SeparateurDecimales (SeparateurDecimalesEnum)
' Erreurs   : -259 séparateur de décimales invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparateurDecimales(SeparateurDecimales As SeparateurDecimalesEnum)

    Select Case SeparateurDecimales
        Case CSV_SEPARATEUR_DECIMALES_VIRGULE
            pSeparateurDecimalesStr = ","
        Case CSV_SEPARATEUR_DECIMALES_POINT
            pSeparateurDecimalesStr = "."
        Case Else
            Err.Raise -259, "CSV_Caracteristiques.SeparateurDecimales", "Le séparateur de décimales n'existe pas dans l'enum SeparateurDecimalesEnum."
    End Select

End Property

Property Get SeparateurDecimalesStr() As String

    SeparateurDecimalesStr = pSeparateurDecimalesStr
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparDecimalesHorodatage
' Rôle      : Séparateur des décimales des nombres
' Paramètre : SeparateurDecimales (SeparateurDecimalesEnum)
' Erreurs   : -260 séparateur de décimales invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparDecimalesHorodatage(SeparDecimalesHorodatage As SeparateurDecimalesEnum)

    Select Case SeparDecimalesHorodatage
        Case CSV_SEPARATEUR_DECIMALES_VIRGULE
            pSeparDecimalesHorodatageStr = ","
        Case CSV_SEPARATEUR_DECIMALES_POINT
            pSeparDecimalesHorodatageStr = "."
        Case Else
            Err.Raise -260, "CSV_Caracteristiques.SeparDecimalesHorodatage", "Le séparateur de décimales n'existe pas dans l'enum SeparateurDecimalesEnum."
    End Select

End Property

Property Get SeparDecimalesHorodatageStr() As String

    SeparDecimalesHorodatageStr = pSeparDecimalesHorodatageStr
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : IndicateurTexte
' Rôle      : Indicateur de texte CSV (délimiteur)
' Paramètre : IndicateurTexte (IndicateurTexteEnum)
' Erreurs   : -261 indicateur de texte invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let IndicateurTexte(IndicateurTexte As IndicateurTexteEnum)

    Select Case IndicateurTexte
        Case CSV_INDIC_TXT_AUCUN
            pIndicateurTexteStr = ""
        Case CSV_INDIC_TXT_APOSTROPHE
            pIndicateurTexteStr = "'"
        Case CSV_INDIC_TXT_GUILLEMET
            pIndicateurTexteStr = """"
        Case Else
            Err.Raise -261, "CSV_Caracteristiques.IndicateurTexte", "Le séparateur de décimales n'existe pas dans l'enum IndicateurTexteEnum."
    End Select
    pIndicateurTexte = IndicateurTexte

End Property

Property Get IndicateurTexteStr() As String

    IndicateurTexteStr = pIndicateurTexteStr
    
End Property

Property Get IndicateurTexte() As IndicateurTexteEnum
    
    IndicateurTexte = pIndicateurTexte

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomFichierCsvImport
' Rôle      : Nom du fichier à importer
' Paramètre : NomFichierCsv (string)
' Erreurs   : -262 nom du fichier n'existe pas
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomFichierCsvImport(NomFichierCsv As String)
    
    If FichierExiste(NomFichierCsv) Then
        pNomFichierCSV = NomFichierCsv
    Else
        Err.Raise -262, "CSV_Caracteristiques.NomFichierCsv", "Le fichier """ & NomFichierCsv & """ n'existe pas."
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomFichierCsvExport
' Rôle      : Nom du fichier à exporter
' Paramètre : NomFichierCsv (string)
' Erreurs   : -263 nom du fichier non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomFichierCsvExport(NomFichierCsv As String)
    
    If Trim$(NomFichierCsv) <> "" Then
        pNomFichierCSV = NomFichierCsv
    Else
        Err.Raise -263, "CSV_Caracteristiques.NomFichierCsv", "Le fichier """ & NomFichierCsv & """ n'est pas renseigné."
    End If
    
End Property

Property Get NomFichierCsv() As String
    
    NomFichierCsv = pNomFichierCSV

End Property
