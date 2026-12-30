VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Preferences"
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
' | Module de classe : Preferences                                                                                       |
' | Descritpion      : Récupère les paramètres choisis par l'utilisateur dans l'onglet "Préférences"                     |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+-------------------------+----------------------------------------------------------+
' | Nom                            | Type                    | Description                                              |
' +--------------------------------+-------------------------+----------------------------------------------------------+
' | LibelleEncodage                | string                  | Libellé de l'encodage                                    |
' | Encodage                       | CharsetEnum             | Enum de l'encodage                                       |
' | LibelleSeparateurLigne         | String                  | Libellé des fins de ligne                                |
' | SeparateurLigne                | LineSeparatorsEnum      | Séparateur de lignes                                     |
' | LibelleSeparateurCSV           | String                  | Libellé des séparateurs CSV                              |
' | SeparateurCsv                  | SeparateurCsvEnum       | Séparateur CSV                                           |
' | LibelleSeparateurDecimales     | String                  | Libellé des séparateurs des décimales                    |
' | SeparateurDecimales            | SeparateurDecimalesEnum | Séparateurs des décimales                                |
' | LibelleSeparDecimalesHorodatage| string                  | Libellé des séparateurs des décimales (horodatage)       |
' | SeparDecimalesHorodatage       | SeparateurDecimalesEnum | Séparateurs des décimales (horodatage)                   |
' | LibelleIndicateurTexte         | String                  | Libellé de l'indicateur de texte                         |
' | IndicateurTexte                | IndicateurTexteEnum     | indicateur de texte                                      |
' | LibelleEnteteFichierCSV        | String                  | Libellé de l'en-tête du fichier                          |
' | EnteteFichierCSV               | EnteteFichierEnum       | en-tête du fichier                                       |
' | SupprimerEspacesInutilesGauche | boolean                 | booléen de suppression des espaces à gauche              |
' | VerificationListeColonnes      | Boolean                 | Vérification de la liste des colonnes                    |
' | EcritureFlux                   | EcritureFluxEnum        | indicateur d'écriture du résultat dans un fichier ou le  |
' |                                |                         | presse-papiers                                           |
' | SupprimerEspacesInutilesDroite | boolean                 | booléen de suppression des espaces à gauche              |
' | RepertoireTravail              | String                  | Répertoire de travail par défaut                         |
' | CouleurSurlignageComparaison   | Long                    | Couleur de surlignage des écarts lors d'une comparaison  |
' +--------------------------------+-------------------------+----------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                        |
' +--------------------------------+------------------------------------------------------------------------------------+
' | AutoFit                        |  Ajuste les colonnes du tableau structuré des préférences                          |
' +--------------------------------+------------------------------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -670   | Le paramètre "Encodage" n'existe pas dans l'onglet Préférences                                              |
' | -671   | Le paramètre "Fin de lignes" n'existe pas dans l'onglet Préférences                                         |
' | -672   | Le paramètre "Séparateur CSV" n'existe pas dans l'onglet Préférences                                        |
' | -673   | Le paramètre "Séparateur des décimales (Nombres)" n'existe pas dans l'onglet Préférences                    |
' | -674   | Le paramètre "Séparateur des décimales (Horodatage)" n'existe pas dans l'onglet Préférences                 |
' | -675   | Le paramètre "Indicateur de texte" n'existe pas dans l'onglet Préférences                                   |
' | -676   | Le paramètre "En-tête du fichier CSV" n'existe pas dans l'onglet Préférences                                |
' | -677   | Le paramètre "Suppr. espaces à gauche (Ltrim)" n'existe pas dans l'onglet Préférences                       |
' | -678   | Le paramètre "Suppr. espaces à droite (Rtrim)" n'existe pas dans l'onglet Préférences                       |
' | -679   | Le paramètre "Enregistrement du résultat" n'existe pas dans l'onglet Préférences                            |
' | -680   | Le paramètre "Générer un compte-rendu" n'existe pas dans l'onglet Préférences                               |
' | -681   | Le classeur dont le nom est & NomClasseur & n'est pas ouvert.                                               |
' | -682   | Le paramètre "Répertoire de travail" n'existe pas dans l'onglet Préférences                                 |
' | -684   | Le paramètre "Vérification liste colonnes" n'existe pas dans l'onglet Préférences                           |
' | -685   | Le paramètre "Couleur de surlignage" n'existe pas dans l'onglet Préférences                                 |
' | -686   | Le paramètre "Parser Csv" n'existe pas dans l'onglet PRéférences                                            |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

Private pTsPreference As New TS_Tableau
' Classeur qui contient les préférences
Private pNomClasseur As String
Private pWbClasseur As Workbook

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomClasseur
' Rôle      : Nom du classeur Excel qui contient les préférences
' Paramètre : NomClasseur (string)
' Erreurs   : -681 Classeur non ouvert
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomClasseur(NomClasseur As String)
    
    Dim bClasseurExiste As Boolean, wbClasseur As Workbook
        
    For Each wbClasseur In Workbooks
        If StrComp(wbClasseur.Name, NomClasseur) = 0 Then
            pNomClasseur = NomClasseur
            Set pWbClasseur = wbClasseur
            bClasseurExiste = True
            Exit For
        End If
    Next wbClasseur
    If Not bClasseurExiste Then
        Err.Raise -681, "Preferences.NomClasseur", "Le classeur dont le nom est """ & NomClasseur & """ n'est pas ouvert."
    Else
        ' Initialise le tableau structuré qui contient les préférences
        pTsPreference.Init PREF_NOM_TS_PREFERENCES, PREF_LIBELLE_COLONNE_PARAMETRE, pWbClasseur, PREF_NOM_FEUILLE_PREFERENCES
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LibelleEncodage
' Rôle      : Encodage du fichier CSV
' Réponse   : String
' Erreurs   : -670 encodage absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get LibelleEncodage() As String

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_ENCODAGE)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -670, "Preferences.LibelleEncodage", "Le paramètre """ & PREF_LIB_PARAM_ENCODAGE & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        LibelleEncodage = xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value
    End If
    
End Property

Property Let LibelleEncodage(LibelleEncodage As String)

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_ENCODAGE)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -670, "Preferences.LibelleEncodage", "Le paramètre """ & PREF_LIB_PARAM_ENCODAGE & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value = LibelleEncodage
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Encodage
' Rôle      : Encodage du fichier CSV
' Réponse   : CharsetEnum
' Erreurs   : -670 encodage absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get EncodageAdodb() As CharsetEnum

    EncodageAdodb = ConvertirEncodage(LibelleEncodage)
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LibelleSeparateurLigne
' Rôle      : Séparateur de lignes dans le fichier CSV
' Réponse   : String
' Erreurs   : -671 Separateur de ligne absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get LibelleSeparateurLigne() As String

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_FIN_LIGNE)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -671, "Preferences.LibelleSeparateurLigne", "Le paramètre """ & PREF_LIB_PARAM_FIN_LIGNE & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        LibelleSeparateurLigne = xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurLigne
' Rôle      : Séparateur de lignes dans le fichier CSV
' Réponse   : LineSeparatorsEnum
' Erreurs   : -671 Separateur de ligne absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get SeparateurLigne() As LineSeparatorsEnum

    SeparateurLigne = ConvertirSeparateurLigne(LibelleSeparateurLigne)
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LibelleSeparateurCSV
' Rôle      : Séparateur CSV dans le fichier
' Réponse   : String
' Erreurs   : -672 Separateur CSV absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get LibelleSeparateurCSV() As String

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_SEPAR_CSV)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -672, "Preferences.LibelleSeparateurCSV", "Le paramètre """ & PREF_LIB_PARAM_SEPAR_CSV & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        LibelleSeparateurCSV = xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurCsv
' Rôle      : Séparateur CSV dans le fichier
' Réponse   : SeparateurCsvEnum
' Erreurs   : -672 Separateur CSV absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get SeparateurCSV() As SeparateurCsvEnum

    SeparateurCSV = ConvertirSeparateurCSV(LibelleSeparateurCSV)
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LibelleSeparateurDecimales
' Rôle      : Séparateur de décimales des nombres
' Réponse   : string
' Erreurs   : -673 Separateur de décimales absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get LibelleSeparateurDecimales() As String

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_SEPAR_DEC)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -673, "Preferences.LibelleSeparateurDecimales", "Le paramètre """ & PREF_LIB_PARAM_SEPAR_DEC & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        LibelleSeparateurDecimales = xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurDecimales
' Rôle      : Séparateur des décimales des nombres
' Réponse   : SeparateurDecimalesEnum
' Erreurs   : -673 Separateur de décimales absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get SeparateurDecimales() As SeparateurDecimalesEnum

    SeparateurDecimales = ConvertirSeparateurDecimales(LibelleSeparateurDecimales)
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LibelleSeparDecimalesHorodatage
' Rôle      : Séparateur de décimales des horodatages
' Réponse   : string
' Erreurs   : -674 Separateur de décimales absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get LibelleSeparDecimalesHorodatage() As String

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_SEPAR_DEC_HORODATAGE)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -674, "Preferences.LibelleSeparDecimalesHorodatage", "Le paramètre """ & PREF_LIB_PARAM_SEPAR_DEC_HORODATAGE & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        LibelleSeparDecimalesHorodatage = xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparDecimalesHorodatage
' Rôle      : Séparateur des décimales des horodatages
' Réponse   : SeparateurDecimalesEnum
' Erreurs   : -674 Separateur de décimales absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get SeparDecimalesHorodatage() As SeparateurDecimalesEnum

    SeparDecimalesHorodatage = ConvertirSeparateurDecimales(LibelleSeparDecimalesHorodatage)
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LibelleIndicateurTexte
' Rôle      : Indicateur de texte CSV (délimiteur)
' Réponse   : string
' Erreurs   : -675 indicateur de texte absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get LibelleIndicateurTexte() As String

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_INDIC_TXT)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -675, "Preferences.LibelleIndicateurTexte", "Le paramètre """ & PREF_LIB_PARAM_INDIC_TXT & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        LibelleIndicateurTexte = xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LibelleIndicateurTexte
' Rôle      : Indicateur de texte CSV (délimiteur)
' Réponse   : IndicateurTexteEnum
' Erreurs   : -675 indicateur de texte absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get IndicateurTexte() As IndicateurTexteEnum

    IndicateurTexte = ConvertirIndicateurTexte(LibelleIndicateurTexte)
    
End Property

Property Let IndicateurTexte(IndicateurTexte As IndicateurTexteEnum)

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_INDIC_TXT)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -675, "Preferences.LibelleIndicateurTexte", "Le paramètre """ & PREF_LIB_PARAM_INDIC_TXT & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value = ConvertirIndicateurTexte(IndicateurTexte)
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LibelleEnteteFichierCSV
' Rôle      : En-tête du fichier CSV
' Réponse   : String
' Erreurs   : -676 en-tête du fichier CSV absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get LibelleEnteteFichierCSV() As String

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_ENTETE_CSV)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -676, "Preferences.LibelleEnteteFichierCSV", "Le paramètre """ & PREF_LIB_PARAM_ENTETE_CSV & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        LibelleEnteteFichierCSV = xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : EnteteFichierCSV
' Rôle      : En-tête du fichier CSV
' Réponse   : EnteteFichierEnum
' Erreurs   : -676 en-tête du fichier CSV absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get EnteteFichierCSV() As EnteteFichierEnum

    EnteteFichierCSV = ConvertirEnteteCSV(LibelleEnteteFichierCSV)
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LibelleEcritureFlux
' Rôle      : Sortie du texte CSV (fichier ou presse-papiers)
' Réponse   : String
' Erreurs   : -679 Ecrire texte absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get LibelleEcritureFlux() As String

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_ECRIRE_FLUX)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -679, "Preferences.LibelleEcritureFlux", "Le paramètre """ & PREF_LIB_PARAM_ECRIRE_FLUX & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        LibelleEcritureFlux = xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : EcritureFlux
' Rôle      : Sortie du texte CSV (fichier ou presse-papiers)
' Réponse   : EcritureFluxEnum
' Erreurs   : -679 Ecrire texte absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get EcritureFlux() As EcritureFluxEnum

    EcritureFlux = ConvertirEcritureFlux(LibelleEcritureFlux)
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LibelleParserCsv
' Rôle      : Parser CSV à utiliser
' Réponse   : String
' Erreurs   : -686 ParserCSv absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get LibelleParserCsv() As String

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_PARSER_CSV)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -686, "Preferences.LibelleParserCsv", "Le paramètre """ & PREF_LIB_PARAM_PARSER_CSV & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        LibelleParserCsv = xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : ParserCsv
' Rôle      : Parser du fichier CSV
' Réponse   : ParserCsvEnum
' Erreurs   : -686 ParserCSv absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get ParserCsv() As ParserCsvEnum

    ParserCsv = ConvertirParserCsv(LibelleParserCsv)
    
End Property

Property Let ParserCsv(ParserCsv As ParserCsvEnum)

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_PARSER_CSV)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -686, "Preferences.LibelleParserCsv", "Le paramètre """ & PREF_LIB_PARAM_PARSER_CSV & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value = ConvertirParserCsv(ParserCsv)
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SupprimerEspacesInutilesGauche
' Rôle      : Suppression des espaces inutiles à gauche
' Réponse   : Boolean
' Erreurs   : -677 Suppr. espaces à gauche absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get SupprimerEspacesInutilesGauche() As Boolean

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_SUPPR_ESPACES_GAUCHE)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -677, "Preferences.SupprimerEspacesInutilesGauche", "Le paramètre """ & PREF_LIB_PARAM_SUPPR_ESPACES_GAUCHE & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        SupprimerEspacesInutilesGauche = IIf(StrComp(xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value, FORM_CHOIX_OUI) = 0, True, False)
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SupprimerEspacesInutilesDroite
' Rôle      : Suppression des espaces inutiles à droite
' Réponse   : Boolean
' Erreurs   : -678 Suppr. espaces à droite absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get SupprimerEspacesInutilesDroite() As Boolean

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_SUPPR_ESPACES_DROITE)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -678, "Preferences.SupprimerEspacesInutilesDroite", "Le paramètre """ & PREF_LIB_PARAM_SUPPR_ESPACES_DROITE & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        SupprimerEspacesInutilesDroite = IIf(StrComp(xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value, FORM_CHOIX_OUI) = 0, True, False)
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : GenererCompteRendu
' Rôle      : Indicateur de génération d'un compte-rendu
' Réponse   : Boolean
' Erreurs   : -680 Générer un CR absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get GenererCompteRendu() As Boolean

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_CPTE_RENDU)
        If pTsPreference.LigneNonTrouvee Then
        Err.Raise -680, "Preferences.GenererCompteRendu", "Le paramètre """ & PREF_LIB_PARAM_CPTE_RENDU & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        GenererCompteRendu = IIf(StrComp(xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value, FORM_CHOIX_OUI) = 0, True, False)
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : VerificationListeColonnes
' Rôle      : Vérification de la liste des colonnes lors de l'importation d'une table
' Réponse   : Boolean
' Erreurs   : -684 Vérification liste colonnes absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get VerificationListeColonnes() As Boolean

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_VERIF_COL)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -684, "Preferences.VerificationListeColonnes", "Le paramètre """ & PREF_LIB_PARAM_VERIF_COL & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        VerificationListeColonnes = IIf(StrComp(xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value, FORM_CHOIX_OUI) = 0, True, False)
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : RepertoireTravail
' Rôle      : Répertoire de travail par défaut
' Réponse   : string
' Erreurs   : -682 Répertoire de travail absent des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get RepertoireTravail() As String

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_REPERTOIRE)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -682, "Preferences.RepertoireTravail", "Le paramètre """ & PREF_LIB_PARAM_REPERTOIRE & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        RepertoireTravail = ConvertirUrlSharePoint(xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value)
        ' Ajout du \ de fin de répertoire (sinon la boite de dialogue n'ouvre pas le dernier niveau du répertoire)
        If Right$(RepertoireTravail, 1) <> "\" Then
            RepertoireTravail = RepertoireTravail & "\"
        End If
        ' Si le répertoire n'est pas renseigné ou n'existe pas
        If RepertoireTravail = "\" Or Not RepertoireExiste(RepertoireTravail) Then
            ' On vérifie l'existence d'un répertoire OneDrive
            RepertoireTravail = Environ("OneDrive") & "\Documents\"
            If Not RepertoireExiste(RepertoireTravail) Then
                ' On vérifie l'existence d'un réperoire Document dans le profil de l'utilisateur
                RepertoireTravail = Environ("USERPROFILE") & "\Documents\"
                If Not RepertoireExiste(RepertoireTravail) Then
                    ' Répertoire du fichier Excel qui exécute la macro
                    RepertoireTravail = ConvertirUrlSharePoint(ThisWorkbook.path) & "\"
                End If
            End If
        End If
    End If

End Property

Property Let RepertoireTravail(Repertoire As String)

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_REPERTOIRE)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -682, "Preferences.RepertoireTravail", "Le paramètre """ & PREF_LIB_PARAM_REPERTOIRE & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value = Repertoire
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : CouleurSurlignageComparaison
' Rôle      : Couleur de surlignage de la comparaison de tables
' Réponse   : long
' Erreurs   : -685 couleur de surlignage absente des préférences
'-------------------------------------------------------------------------------------------------------------------------
Property Get CouleurSurlignageComparaison() As Long

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_COULEUR_COMPAR)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -685, "Preferences.CouleurSurlignageComparaison", "Le paramètre """ & PREF_LIB_PARAM_COULEUR_COMPAR & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        CouleurSurlignageComparaison = xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value
    End If

End Property

Property Let CouleurSurlignageComparaison(CouleurSurlignageComparaison As Long)

    Dim xlRow As TS_Ligne
    
    Set xlRow = pTsPreference.LigneParIndex(PREF_LIB_PARAM_COULEUR_COMPAR)
    If pTsPreference.LigneNonTrouvee Then
        Err.Raise -685, "Preferences.CouleurSurlignageComparaison", "Le paramètre """ & PREF_LIB_PARAM_COULEUR_COMPAR & """ n'existe pas dans l'onglet " & PREF_NOM_FEUILLE_PREFERENCES & "."
    Else
        xlRow.ColumnByName(PREF_LIBELLE_COLONNE_VALEUR).Value = CouleurSurlignageComparaison
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : AutoFit
' Rôle      : Ajuste les colonnes des préférences
' Résultat  : Ajustement en largeur des colonnes du tableau structuré avec le CR
'-------------------------------------------------------------------------------------------------------------------------
Public Sub AutoFit()

    ' Protection de la feuille
    Dim ProtectionCI As New ProtectionState
    Dim lNumeroErreur As Long
    Dim sSourceErreur As String
    Dim sDescriptionErreur As String
    Dim ProtectionChargee As Boolean
    
    On Error GoTo GestionErreur
    
    ' Déprotéger la feuille afin de pouvoir modifier les colonnes
    ProtectionCI.LoadFromWorksheet pWbClasseur.Worksheets(PREF_NOM_FEUILLE_PREFERENCES)
    ProtectionCI.UnprotectWorksheet pWbClasseur.Worksheets(PREF_NOM_FEUILLE_PREFERENCES), MOT_DE_PASSE_FEUILLE_PROTEGEE
    ' Ajuster les colonnes
    pTsPreference.AutoFit
    
Nettoyage:

    If ProtectionChargee Then
        ' Protéger de nouveau la feuille
        ProtectionCI.ApplyToWorksheet pWbClasseur.Worksheets(PREF_NOM_FEUILLE_PREFERENCES), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End If
    Set ProtectionCI = Nothing

    If lNumeroErreur <> 0 Then
        Err.Raise lNumeroErreur, sSourceErreur, sDescriptionErreur
    End If

    Exit Sub

GestionErreur:

    lNumeroErreur = Err.Number
    sSourceErreur = Err.Source
    sDescriptionErreur = Err.Description

    Resume Nettoyage

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : Class_Terminate
' Rôle      : Libère proprement les objets internes.
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Class_Terminate()

    Set pTsPreference = Nothing

End Sub
