Attribute VB_Name = "Convertir"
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
' |  1.00   | 02/12/2026 | Création de la version1.00                                                                    |
' +---------+------------+-----------------------------------------------------------------------------------------------+

'-------------------------------------------------------------------------------------------------------------------------
' Module de classe : Convertir
' Descritpion      : Fonctions de convertions
'                    -- dates/horodatages depuis le format Date vers String, et inversement
'                    -- Valeur numérique (Enum) vers chaîne de caractères et inversement
'-------------------------------------------------------------------------------------------------------------------------

' +--------------------------------+-------------------------------------------------------------------------------------+
' | Fonction / Procédure           | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | ConvertirChaineVersDate        | Convertir une chaîne de caractères en date Excel                                    |
' | ConvertirDateVersChaine        | Convertir une date Excel vers une chaîne de caractères                              |
' | ConvertirHorodatageVersChaine  | Convertir une date/heure Excel vers une chaîne de caractères                        |
' | ConvertirEncodage              | Convertir l'enum CharsetEnum vers le libellé du formulaire et inversement           |
' | ConvertirSeparateurLigne       | Convertir l'enum LineSeparatorsEnum vers le libellé du formulaire et inversement    |
' | ConvertirSeparateurCSV         | Convertir l'enum SeparateurCsvEnum vers le libellé du formulaire et inversement     |
' | ConvertirEnteteCSV             | Convertir l'enum EnteteFichierEnum vers le libellé du formulaire et inversement     |
' | ConvertirSeparateurDecimales   | Convertir l'enum SeparateurDecimalesEnum vers le libellé du formulaire, inversement |
' | ConvertirIndicateurTexte       | Convertir l'enum IndicateurTexteEnum vers le libellé du formulaire et inversement   |
' | ConvertirParserCsv             | Convertir l'enum ParserCsvEnum vers le libellé du formulaire et inversement         |
' | ConvertirEcritureFlux          | Convertir l'enum EcritureFluxEnum vers le libellé du formulaire et inversement      |
' +--------------------------------+-------------------------------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -660   | Format de date invalide                                                                                     |
' | -661   | Format de date invalide                                                                                     |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

' Enum d'écriture du flux en sortie (Fichier ou presse-papiers)
Public Enum EcritureFluxEnum
    ECRIRE_FLUX_PRESSE_PAPIERS = 1
    ECRIRE_FLUX_FICHIER = 2
    ECRIRE_FLUX_FICHIER_NOM_A_SAISIR = 3
End Enum


'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ConvertirEncodage
' Rôle      : Convertir l'Enum CharsetEnum vers le libellé du formulaire et inversement
' Paramètre : Encodage (Variant)
'-------------------------------------------------------------------------------------------------------------------------
Public Function ConvertirEncodage(Encodage As Variant) As Variant

    If VBA.VarType(Encodage) = vbString Then
        Select Case Encodage
            Case FORM_ENCODAGE_ADODB_UTF8
                ConvertirEncodage = AD_CHARSET_UTF_8
            Case FORM_ENCODAGE_ADODB_UTF8_BOM
                ConvertirEncodage = AD_CHARSET_UTF_8_BOM
            Case FORM_ENCODAGE_ADODB_UTF7
                ConvertirEncodage = AD_CHARSET_UTF_7
            Case FORM_ENCODAGE_ADODB_WINDOWS_1250
                ConvertirEncodage = AD_CHARSET_CP_1250
            Case FORM_ENCODAGE_ADODB_WINDOWS_1251
                ConvertirEncodage = AD_CHARSET_CP_1251
            Case FORM_ENCODAGE_ADODB_WINDOWS_1252
                ConvertirEncodage = AD_CHARSET_CP_1252
        End Select
    Else
        Select Case Encodage
            Case AD_CHARSET_UTF_8
                ConvertirEncodage = FORM_ENCODAGE_ADODB_UTF8
            Case AD_CHARSET_UTF_8_BOM
                ConvertirEncodage = FORM_ENCODAGE_ADODB_UTF8_BOM
            Case AD_CHARSET_UTF_7
                ConvertirEncodage = FORM_ENCODAGE_ADODB_UTF7
            Case AD_CHARSET_CP_1250
                ConvertirEncodage = FORM_ENCODAGE_ADODB_WINDOWS_1250
            Case AD_CHARSET_CP_1251
                ConvertirEncodage = FORM_ENCODAGE_ADODB_WINDOWS_1251
            Case AD_CHARSET_CP_1252
                ConvertirEncodage = FORM_ENCODAGE_ADODB_WINDOWS_1252
        End Select
    End If
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ConvertirSeparateurLigne
' Rôle      : Convertir l'Enum LineSeparatorsEnum vers le libellé du formulaire et inversement
' Paramètre : SeparateurLigne (Variant)
'-------------------------------------------------------------------------------------------------------------------------
Public Function ConvertirSeparateurLigne(SeparateurLigne As Variant) As Variant

    If VBA.VarType(SeparateurLigne) = vbString Then
        Select Case SeparateurLigne
            Case FORM_FIN_DE_LIGNE_WINDOW
                ConvertirSeparateurLigne = AD_LINE_SEPARATOR_CR_LF
            Case FORM_FIN_DE_LIGNE_UNIX
                ConvertirSeparateurLigne = AD_LINE_SEPARATOR_LF
            Case FORM_FIN_DE_LIGNE_MAC
                ConvertirSeparateurLigne = AD_LINE_SEPARATOR_CR
        End Select
    Else
        Select Case SeparateurLigne
            Case AD_LINE_SEPARATOR_CR_LF
                ConvertirSeparateurLigne = FORM_FIN_DE_LIGNE_WINDOW
            Case AD_LINE_SEPARATOR_LF
                ConvertirSeparateurLigne = FORM_FIN_DE_LIGNE_UNIX
            Case AD_LINE_SEPARATOR_CR
                ConvertirSeparateurLigne = FORM_FIN_DE_LIGNE_MAC
        End Select
    End If
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ConvertirSeparateurCSV
' Rôle      : Convertir l'Enum SeparateurCsvEnum vers le libellé du formulaire et inversement
' Paramètre : SeparateurCSV (Variant)
'-------------------------------------------------------------------------------------------------------------------------
Public Function ConvertirSeparateurCSV(SeparateurCSV As Variant) As Variant

    If VBA.VarType(SeparateurCSV) = vbString Then
        Select Case SeparateurCSV
            Case FORM_SEPARATEUR_CSV_POINT_VIRGULE
                ConvertirSeparateurCSV = CSV_SEPARATEUR_POINT_VIRGULE
            Case FORM_SEPARATEUR_CSV_VIRGULE
                ConvertirSeparateurCSV = CSV_SEPARATEUR_VIRGULE
            Case FORM_SEPARATEUR_CSV_ESPACE
                ConvertirSeparateurCSV = CSV_SEPARATEUR_ESPACE
            Case FORM_SEPARATEUR_CSV_TABULATION
                ConvertirSeparateurCSV = CSV_SEPARATEUR_TABULATION
            Case FORM_SEPARATEUR_CSV_AUTRE
                ConvertirSeparateurCSV = CSV_SEPARATEUR_AUTRE
        End Select
    Else
        Select Case SeparateurCSV
            Case CSV_SEPARATEUR_POINT_VIRGULE
                ConvertirSeparateurCSV = FORM_SEPARATEUR_CSV_POINT_VIRGULE
            Case CSV_SEPARATEUR_VIRGULE
                ConvertirSeparateurCSV = FORM_SEPARATEUR_CSV_VIRGULE
            Case CSV_SEPARATEUR_ESPACE
                ConvertirSeparateurCSV = FORM_SEPARATEUR_CSV_ESPACE
            Case CSV_SEPARATEUR_TABULATION
                ConvertirSeparateurCSV = FORM_SEPARATEUR_CSV_TABULATION
            Case CSV_SEPARATEUR_AUTRE
                ConvertirSeparateurCSV = FORM_SEPARATEUR_CSV_AUTRE
        End Select
    End If
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ConvertirEnteteCSV
' Rôle      : Convertir l'Enum EnteteFichierEnum vers le libellé du formulaire et inversement
' Paramètre : EnteteCSV (Variant)
'-------------------------------------------------------------------------------------------------------------------------
Public Function ConvertirEnteteCSV(EnteteCSV As Variant) As Variant

    If VBA.VarType(EnteteCSV) = vbString Then
        Select Case EnteteCSV
            Case FORM_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES
                ConvertirEnteteCSV = CSV_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES
            Case FORM_ENTETE_FICHIER_SANS
                ConvertirEnteteCSV = CSV_ENTETE_FICHIER_SANS
            Case FORM_ENTETE_FICHIER_NOM_TABLE
                ConvertirEnteteCSV = CSV_ENTETE_FICHIER_NOM_TABLE
            Case FORM_ENTETE_FICHIER_LISTE_COLONNES
                ConvertirEnteteCSV = CSV_ENTETE_FICHIER_LISTE_COLONNES
        End Select
    Else
        Select Case EnteteCSV
            Case CSV_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES
                ConvertirEnteteCSV = FORM_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES
            Case CSV_ENTETE_FICHIER_SANS
                ConvertirEnteteCSV = FORM_ENTETE_FICHIER_SANS
            Case CSV_ENTETE_FICHIER_NOM_TABLE
                ConvertirEnteteCSV = FORM_ENTETE_FICHIER_NOM_TABLE
            Case CSV_ENTETE_FICHIER_LISTE_COLONNES
                ConvertirEnteteCSV = FORM_ENTETE_FICHIER_LISTE_COLONNES
        End Select
    End If
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ConvertirSeparateurDecimales
' Rôle      : Convertir l'Enum SeparateurDecimalesEnum vers le libellé du formulaire et inversement
' Paramètre : Encodage (Variant)
'-------------------------------------------------------------------------------------------------------------------------
Public Function ConvertirSeparateurDecimales(SeparateurDecimales As Variant) As Variant

    If VBA.VarType(SeparateurDecimales) = vbString Then
        Select Case SeparateurDecimales
            Case FORM_SEPARATEUR_DECIMALES_VIRGULE
                ConvertirSeparateurDecimales = CSV_SEPARATEUR_DECIMALES_VIRGULE
            Case FORM_SEPARATEUR_DECIMALES_POINT
                ConvertirSeparateurDecimales = CSV_SEPARATEUR_DECIMALES_POINT
        End Select
    Else
        Select Case SeparateurDecimales
            Case CSV_SEPARATEUR_DECIMALES_VIRGULE
                ConvertirSeparateurDecimales = FORM_SEPARATEUR_DECIMALES_VIRGULE
            Case CSV_SEPARATEUR_DECIMALES_POINT
                ConvertirSeparateurDecimales = FORM_SEPARATEUR_DECIMALES_POINT
        End Select
    End If
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ConvertirEncodage
' Rôle      : Convertir l'Enum IndicateurTexteEnum vers le libellé du formulaire et inversement
' Paramètre : Encodage (Variant)
'-------------------------------------------------------------------------------------------------------------------------
Public Function ConvertirIndicateurTexte(IndicateurTexte As Variant) As Variant
    
    If VBA.VarType(IndicateurTexte) = vbString Then
        Select Case IndicateurTexte
            Case FORM_INDIC_APOSTROPHE
                ConvertirIndicateurTexte = CSV_INDIC_TXT_APOSTROPHE
            Case FORM_INDIC_AUCUN
                ConvertirIndicateurTexte = CSV_INDIC_TXT_AUCUN
            Case FORM_INDIC_GUILLEMET
                ConvertirIndicateurTexte = CSV_INDIC_TXT_GUILLEMET
        End Select
    Else
        Select Case IndicateurTexte
            Case CSV_INDIC_TXT_APOSTROPHE
                ConvertirIndicateurTexte = FORM_INDIC_APOSTROPHE
            Case CSV_INDIC_TXT_AUCUN
                ConvertirIndicateurTexte = FORM_INDIC_AUCUN
            Case CSV_INDIC_TXT_GUILLEMET
                ConvertirIndicateurTexte = FORM_INDIC_GUILLEMET
        End Select
    End If
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ConvertirParserCsv
' Rôle      : Convertir l'Enum ParserCsvEnum vers le libellé du formulaire et inversement
' Paramètre : ParserCsv (Variant)
'-------------------------------------------------------------------------------------------------------------------------
Public Function ConvertirParserCsv(ParserCsv As Variant) As Variant
    
    If VBA.VarType(ParserCsv) = vbString Then
        Select Case ParserCsv
            Case FORM_PARSER_SPLIT
                ConvertirParserCsv = CSV_PARSER_SPLIT
            Case FORM_PARSER_OPEN_TEXT
                ConvertirParserCsv = CSV_PARSER_OPEN_TEXT
        End Select
    Else
        Select Case ParserCsv
            Case CSV_PARSER_SPLIT
                ConvertirParserCsv = FORM_PARSER_SPLIT
            Case CSV_PARSER_OPEN_TEXT
                ConvertirParserCsv = FORM_PARSER_OPEN_TEXT
        End Select
    End If
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ConvertirEcritureFlux
' Rôle      : Convertir l'Enum EcritureFluxEnum vers le libellé du formulaire et inversement
' Paramètre : EcritureFlux (Variant)
'-------------------------------------------------------------------------------------------------------------------------
Public Function ConvertirEcritureFlux(EcritureFlux As Variant) As Variant
    
    If VBA.VarType(EcritureFlux) = vbString Then
        Select Case EcritureFlux
            Case FORM_ECRIRE_FLUX_FICHIER
                ConvertirEcritureFlux = ECRIRE_FLUX_FICHIER
            Case FORM_ECRIRE_FLUX_PRESSE_PAPIERS
                ConvertirEcritureFlux = ECRIRE_FLUX_PRESSE_PAPIERS
        End Select
    Else
        Select Case EcritureFlux
            Case ECRIRE_FLUX_FICHIER
                ConvertirEcritureFlux = FORM_ECRIRE_FLUX_FICHIER
            Case ECRIRE_FLUX_PRESSE_PAPIERS
                ConvertirEcritureFlux = FORM_ECRIRE_FLUX_PRESSE_PAPIERS
        End Select
    End If
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ConvertirChaineVersDate
' Rôle      : Convertir une chaîne de caractères vers une date Excel en fonction du format de la chaîne
' Paramètre : sDate (String)
'             sFormat (String)
' Résultat  : date ou chaine de caractère
' Erreurs   : -660 format de date invalide
'-------------------------------------------------------------------------------------------------------------------------
Public Function ConvertirChaineVersDate(sDate As String, sFormat As String) As Variant

    Dim Annee As Integer, Mois As Integer, Jour As Integer
    
    Select Case sFormat
        Case "AAAAMMJJ"
            Annee = CInt(Mid$(sDate, 1, 4))
            Mois = CInt(Mid$(sDate, 5, 2))
            Jour = CInt(Mid$(sDate, 7, 2))
        Case "AAAA-MM-JJ", ""
            Annee = CInt(Mid$(sDate, 1, 4))
            Mois = CInt(Mid$(sDate, 6, 2))
            Jour = CInt(Mid$(sDate, 9, 2))
        Case "JJ/MM/AAAA", "JJ.MM.AAAA"
            Annee = CInt(Mid$(sDate, 7, 4))
            Mois = CInt(Mid$(sDate, 4, 2))
            Jour = CInt(Mid$(sDate, 1, 2))
        Case "AAMMJJ"
            Annee = CInt(Mid$(sDate, 1, 2))
            Mois = CInt(Mid$(sDate, 3, 2))
            Jour = CInt(Mid$(sDate, 5, 2))
            If Annee < CI_ANNEE_PIVOT_DATE_SANS_SIECLE Then
                Annee = Annee + 2000
            Else
                Annee = Annee + 1900
            End If
        Case "JJMMAA"
            Annee = CInt(Mid$(sDate, 5, 2))
            Mois = CInt(Mid$(sDate, 3, 2))
            Jour = CInt(Mid$(sDate, 1, 2))
            If Annee < CI_ANNEE_PIVOT_DATE_SANS_SIECLE Then
                Annee = Annee + 2000
            Else
                Annee = Annee + 1900
            End If
        Case Else
            Err.Raise -660, "CSV_Contrat_Interface.ConvertirChaineVersDate", "Format de date invalide"
    End Select
    ' Excel ne gère pas les dates antérieures au 01/01/1900
    Select Case Annee
        Case 0
            ConvertirChaineVersDate = "00/00/0000"
        Case 1
            ConvertirChaineVersDate = "01/01/0001"
        Case Else
            ConvertirChaineVersDate = DateSerial(Annee, Mois, Jour)
    End Select
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ConvertirDateVersChaine
' Rôle      : Convertit une date Excel vers une chaîne de caractères en fonction du format en paramètre
' Paramètre : dDate (Variant)
'             sFormat (String)
' Résultat  : date au format "string"
' Erreurs   : -661 format de date invalide
'-------------------------------------------------------------------------------------------------------------------------
Public Function ConvertirDateVersChaine(dDate As Variant, sFormat As String) As String

    Dim Annee As Integer, Mois As Integer, Jour As Integer
    
    Select Case sFormat
        Case "AAAAMMJJ"
            ConvertirDateVersChaine = Format$(dDate, "yyyymmdd")
        Case "AAAA-MM-JJ", ""
            ConvertirDateVersChaine = Format$(dDate, "yyyy-mm-dd")
        Case "JJ/MM/AAAA"
            ConvertirDateVersChaine = Format$(dDate, "dd/mm/yyyy")
        Case "JJ.MM.AAAA"
            ConvertirDateVersChaine = Format$(dDate, "dd.mm.yyyy")
        Case "AAMMJJ"
            ConvertirDateVersChaine = Format$(dDate, "yymmdd")
        Case "JJMMAA"
            ConvertirDateVersChaine = Format$(dDate, "ddmmyy")
        Case Else
            Err.Raise -661, "CSV_Contrat_Interface.ConvertirChaineVersDate", "Format de date invalide"
    End Select
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ConvertirHorodatageVersChaine
' Rôle      : Convertit un horodatage vers une chaîne de caractères
' Paramètre : Horodatage (Variant)
'             FormatLocal (String)
' Résultat  : horodatage au format "string"
'-------------------------------------------------------------------------------------------------------------------------
Public Function ConvertirHorodatageVersChaine(Horodatage As Variant, FormatLocal As String, SeparateurDecimalesStr As String) As String

    Dim lDate As Long, lHeure As Long, dHeure As Double, lMinute As Long, dMinute As Double, lSeconde As Long, dSeconde As Double, dMicroSec As Double, sMicroSec As String
    
    ' Recalculer la date complète à partir de sa valeur numérique
    lDate = WorksheetFunction.RoundDown(Horodatage, 0)
    dHeure = (Horodatage - lDate) * 24
    lHeure = WorksheetFunction.RoundDown(dHeure, 0)
    dMinute = (dHeure - lHeure) * 60
    lMinute = WorksheetFunction.RoundDown(dMinute, 0)
    dSeconde = (dMinute - lMinute) * 60
    lSeconde = WorksheetFunction.RoundDown(dSeconde, 0)
    dMicroSec = (dSeconde - lSeconde) * 1000000
    
    Select Case FormatLocal
        Case "", "AAAA-MM-JJ HH:MM:SS"
            ConvertirHorodatageVersChaine = Format$(lDate, "yyyy-mm-dd") & " " & Format$(Horodatage - lDate, "hh:mm:ss")
        Case "AAAA-MM-JJ HH:MM:SS,000", "AAAA-MM-JJ HH:MM:SS.000"
            ConvertirHorodatageVersChaine = Format$(lDate, "yyyy-mm-dd") & " " & Format$(lHeure, "00") & ":" & Format$(lMinute, "00") & ":" & Format$(lSeconde, "00") & "," & Format$(dMicroSec / 1000, "000")
        Case "AAAA-MM-JJ HH:MM:SS,000000", "AAAA-MM-JJ HH:MM:SS.000000"
            ' Gestion des arrondis
            sMicroSec = Format$(dMicroSec, "000000")
            ' Si arrondi par excés (7 chiffres au lieu de 6)
            If Len(sMicroSec) = 7 Then
                ConvertirHorodatageVersChaine = Format$(lDate, "yyyy-mm-dd") & " " & Format$(lHeure, "00") & ":" & Format$(lMinute, "00") & ":" & Format$(lSeconde + 1, "00") & "," & Right$(sMicroSec, 6)
            Else
                ConvertirHorodatageVersChaine = Format$(lDate, "yyyy-mm-dd") & " " & Format$(lHeure, "00") & ":" & Format$(lMinute, "00") & ":" & Format$(lSeconde, "00") & "," & Format$(dMicroSec, "000000")
            End If
    End Select
    
    If SeparateurDecimalesStr = "." Then
        ConvertirHorodatageVersChaine = Replace$(ConvertirHorodatageVersChaine, ",", ".")
    Else
        ConvertirHorodatageVersChaine = Replace$(ConvertirHorodatageVersChaine, ".", ",")
    End If
    
End Function
