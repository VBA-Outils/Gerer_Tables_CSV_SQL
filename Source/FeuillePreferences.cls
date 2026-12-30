VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FeuillePreferences"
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
' |  1.02   | 18/12/2026 | Le parser Split n'est pas compatible avec l'indicateur de texte                               |
' +---------+------------+-----------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : Worksheet_Change
' Rôle      : Gérer les modifications faites dans la feuille "Préférences"
'             Si la cellule modifiée est la couleur de surlignage alors on vérifie la validité de la modification
' Paramètre : Target (Range) -> liste des cellules modifiées
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Worksheet_Change(ByVal Target As Range)

    ' Cellule modifiée
    Dim rCellule As Range
    ' Nom du tableau structuré du contrat d'interface
    Dim tsPrefrences As New TS_Tableau
    Dim xlRowPrefrences As TS_Ligne, lNumLigTabStruct As Long, sNomParam As String, sValeur As String
    Dim Preferences As Preferences
    
    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    ' Désactive la touche échap pour empêcher le debogage si l'utilisateur fait une saisie incorrecte dans une liste déroulante et qu'il appuie plusieurs fois sur échap pour annuler
    Application.EnableCancelKey = xlDisabled
    Call InitialiserTraitement
    
    ' Initialise le tableau structuré avec le contrat d'interface
    tsPrefrences.Init PREF_NOM_TS_PREFERENCES, PREF_LIBELLE_COLONNE_VALEUR, ActiveWorkbook, PREF_NOM_FEUILLE_PREFERENCES
    
    ' La feuille est protégée, seules les cellules du tableau strructuré avec le contrat d'interface peuvent être modifiées.
    For Each rCellule In Target.Cells
    
        ' Ne pas traiter les cellules en dehors du tableau structuré
        If Not rCellule.ListObject Is Nothing Then
            ' Récupère la position de la cellule modifiée dans le tableau structuré
            lNumLigTabStruct = rCellule.Row - tsPrefrences.HeaderRowRange
            ' Si l'entête a été sélectionné alors on annule la modification
            If lNumLigTabStruct = 0 Then
                Application.Undo
            Else
                ' Pointer sur la ligne du tableau structuré modifiée
                Set xlRowPrefrences = tsPrefrences.LigneParPosition(lNumLigTabStruct)
                ' Quel paramètre est modifié ? Couleur de surlignage ?
                Select Case xlRowPrefrences.ColumnByName(PREF_LIBELLE_COLONNE_PARAMETRE).Value
                    
                    Case PREF_LIB_PARAM_ENCODAGE
                        ' Valeur par défaut si le contenu est effacé
                        If Trim$(rCellule.Value) = "" Then
                            rCellule.Value = FORM_ENCODAGE_ADODB_UTF8
                        End If
                        
                    Case PREF_LIB_PARAM_FIN_LIGNE
                        ' Valeur par défaut si le contenu est effacé
                        If Trim$(rCellule.Value) = "" Then
                            rCellule.Value = FORM_FIN_DE_LIGNE_WINDOW
                        End If
                    
                    Case PREF_LIB_PARAM_SEPAR_CSV
                        ' Valeur par défaut si le contenu est effacé
                        If Trim$(rCellule.Value) = "" Then
                            rCellule.Value = FORM_SEPARATEUR_CSV_POINT_VIRGULE
                        End If
                    
                    Case PREF_LIB_PARAM_SEPAR_DEC
                        ' Valeur par défaut si le contenu est effacé
                        If Trim$(rCellule.Value) = "" Then
                            rCellule.Value = FORM_SEPARATEUR_DECIMALES_VIRGULE
                        End If
                    
                    Case PREF_LIB_PARAM_SEPAR_DEC_HORODATAGE
                        ' Valeur par défaut si le contenu est effacé
                        If Trim$(rCellule.Value) = "" Then
                            rCellule.Value = FORM_SEPARATEUR_DECIMALES_POINT
                        End If
                    
                    Case PREF_LIB_PARAM_INDIC_TXT
                        ' Valeur par défaut si le contenu est effacé
                        If Trim$(rCellule.Value) = "" Then
                            rCellule.Value = FORM_INDIC_AUCUN
                        End If
                        Set Preferences = New Preferences
                        With Preferences
                            .NomClasseur = ActiveWorkbook.Name
                            If .ParserCsv = CSV_PARSER_SPLIT And StrComp(rCellule.Value, FORM_INDIC_AUCUN) <> 0 Then
                                .IndicateurTexte = CSV_INDIC_TXT_AUCUN
                            End If
                        End With
                        Set Preferences = Nothing
                    
                    Case PREF_LIB_PARAM_ENTETE_CSV
                        ' Valeur par défaut si le contenu est effacé
                        If Trim$(rCellule.Value) = "" Then
                            rCellule.Value = FORM_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES
                        End If
                    
                    Case PREF_LIB_PARAM_SUPPR_ESPACES_GAUCHE
                        ' Valeur par défaut si le contenu est effacé
                        If Trim$(rCellule.Value) = "" Then
                            rCellule.Value = FORM_CHOIX_NON
                        End If
                    
                    Case PREF_LIB_PARAM_SUPPR_ESPACES_DROITE
                        ' Valeur par défaut si le contenu est effacé
                        If Trim$(rCellule.Value) = "" Then
                            rCellule.Value = FORM_CHOIX_NON
                        End If
                    
                    Case PREF_LIB_PARAM_ECRIRE_FLUX
                        ' Valeur par défaut si le contenu est effacé
                        If Trim$(rCellule.Value) = "" Then
                            rCellule.Value = FORM_ECRITURE_FLUX_FICHIER
                        End If
                    
                    Case PREF_LIB_PARAM_CPTE_RENDU
                        ' Valeur par défaut si le contenu est effacé
                        If Trim$(rCellule.Value) = "" Then
                            rCellule.Value = FORM_CHOIX_OUI
                        End If
                    
                    Case PREF_LIB_PARAM_REPERTOIRE
                        ' Valeur par défaut si le contenu est effacé
                        If Trim$(rCellule.Value) = "" Then
                            rCellule.Value = Environ("OneDrive") & "\Documents\"
                        End If
                    
                    Case PREF_LIB_PARAM_VERIF_COL
                        ' Valeur par défaut si le contenu est effacé
                        If Trim$(rCellule.Value) = "" Then
                            rCellule.Value = FORM_CHOIX_NON
                        End If
                    
                    Case PREF_LIB_PARAM_COULEUR_COMPAR
                        ' La couleur doit être numérique
                        If IsNumeric(rCellule.Value) And rCellule.Value <> "" Then
                            ' La valeur maximale est RGB(255,255,255)
                            If rCellule.Value < 0 Or rCellule.Value > 16777215 Then
                                MsgBox "La valeur d'une couleur doit être comprise entre 0 et 16777215 équivalent à RGB(255,255,255)", vbCritical, "Couleur invalide"
                                rCellule.Value = 0
                            Else
                                ' Colorier l'arrière plan avec la couleur
                                rCellule.Interior.Color = rCellule.Value
                            End If
                        Else
                            ' Saisie invalide
                            MsgBox "Saisir une valeur numérique pour la couleur", vbCritical, "Couleur invalide"
                            rCellule.Value = 0
                        End If
                    
                    Case PREF_LIB_PARAM_PARSER_CSV
                        ' Valeur par défaut si le contenu est effacé
                        If Trim$(rCellule.Value) = "" Then
                            rCellule.Value = FORM_PARSER_OPEN_TEXT
                        End If
                        If StrComp(rCellule.Value, FORM_PARSER_SPLIT) = 0 Then
                            Set Preferences = New Preferences
                            With Preferences
                                .NomClasseur = ActiveWorkbook.Name
                                .IndicateurTexte = CSV_INDIC_TXT_AUCUN
                            End With
                            Set Preferences = Nothing
                        End If
                    
                End Select
            End If
        End If
        
    Next rCellule
    
    Call TerminerTraitement
    ' Libérer les ressources
    Set tsPrefrences = Nothing
    ' Réactiver les interruptions par la touche échap
    Application.EnableCancelKey = xlInterrupt
    
    Exit Sub
    
Dysfonctionnement:
    
    MsgBox "Un grain de sable s'est glissé dans la mécanique bien huilée de mise à jour des Préférences." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
           "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description, vbCritical, "MAJ du Contrat d'interface"

    ' Réactiver les interruptions par la touche échap
    Application.EnableCancelKey = xlInterrupt
    Call TerminerTraitement
    
    ' Libérer les ressources
    Set tsPrefrences = Nothing

End Sub
