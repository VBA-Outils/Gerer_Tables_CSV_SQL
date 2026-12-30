Attribute VB_Name = "CSV_Macro"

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
' CSV_Macro : Macros, pour gérer les fichiers CSV, qui peuvent être appelées depuis un bouton dans une feuille
'-------------------------------------------------------------------------------------------------------------------------

' +--------------------------------+-------------------------------------------------------------------------------------+
' | Fonction / Procédure           | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | VerifierTableCSV               | Vérifier la table en vue d'exporter dans un fichier CSV                             |
' | ExporterFichierCSV             | Exporter dans un fichier CSV la table de la feuille active                          |
' | ImporterFichierCSV             | Importer un fichier CSV dans la table de la feuille active                          |
' +--------------------------------+-------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : VerifierTableCSV
' Rôle      : Vérifier les données d'une table (format, unicité des CP)
' Paramètre : N/A
' Résultat  : Compte-rendu de vérification avec les erreurs détectées
'-------------------------------------------------------------------------------------------------------------------------
Public Sub VerifierTableCSV()

    Dim wsFeuille As Worksheet
    ' Préférences de l'utilisateur renseignées dans l'onglet "Préférences"
    Dim Preferences As Preferences
    ' Zone de communication entre le formulaire et les modules
    Dim ZoneComm As ZoneCommFormCSV
    ' Horodatage du traitement
    Dim dDebutTrt As Date, dFinTrt As Date
    
    dDebutTrt = Now
    
    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    Call InitialiserTraitement
    
    ZoneComm.NomClasseur1 = ActiveWorkbook.Name
    
    ' Vérifie que le classeur actif contient une table
    Set wsFeuille = ActiveSheet
    If StrComp(wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_LIB_TABLE).Value, CI_LIBELLE_NOM_TABLE) = 0 And _
       wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_NOM_TABLE).Value <> "" Then
        ZoneComm.NomTable = wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_NOM_TABLE).Value
    Else
        ZoneComm.NomTable = ""
    End If
    
    ' Afficher le formulaire de progression du traitement
    With Formulaire
        .Afficher
        ' Désactiver les saisies du formulaire et renseigner les valeurs
        ' Fonctionnalité exécutée
        With .ComboBoxExec
            .Value = FORM_EXEC_VERIFIER_CSV
            .Enabled = False
        End With
        ' Nom du classeur de travail
        With .ComboFic1
            .Value = ZoneComm.NomClasseur1
            .Enabled = False
        End With
        ' Nom de la table mise-à-jour
        With .ComboTable
            .Value = ZoneComm.NomTable
            .Enabled = False
        End With
        ' Les boutons "fichier" et "Exécuter" sont désactivés
        .BtnExec.Enabled = False
        .BtnChoisirFichier.Enabled = False
        .Fermeture.Enabled = False
        .AfficherTexte (Format$(Now, "hh:mm:ss") & " Contrôler les données d'une table CSV.")
    End With
    
    ' Charger les préférences de l'utilisateur
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Chargement des préférences.")
    Set Preferences = New Preferences
    With Preferences
        .NomClasseur = ZoneComm.NomClasseur1
        ZoneComm.SeparateurCSV = .SeparateurCSV
        ZoneComm.SupprimerEspacesInutilesDroite = .SupprimerEspacesInutilesDroite
        ZoneComm.SupprimerEspacesInutilesGauche = .SupprimerEspacesInutilesGauche
        ZoneComm.GenererCompteRendu = .GenererCompteRendu
    End With
    
    If ZoneComm.NomTable = "" Then
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " L'onglet " & wsFeuille.Name & " ne contient pas de table.")
    Else
        Call FormVerifierFichierCSV(ZoneComm)
    End If
    
    With Formulaire
        ' Résactiver les saisies du formulaire et renseigner les valeurs
        .ComboBoxExec.Enabled = True
        ' Nom du classeur de travail
        .ComboFic1.Enabled = True
        ' Nom de la table mise-à-jour
        .ComboTable.Enabled = True
        ' Les boutons "fichier" et "Exécuter" sont désactivés
        .BtnExec.Enabled = True
        .BtnChoisirFichier.Enabled = True
        .Fermeture.Enabled = True
        .ActualiserTauxProgres (100)
        .AfficherTexte (Format$(Now, "hh:mm:ss") & " Fin du traitement.")
    End With

    Call TerminerTraitement
    Set Preferences = Nothing
    
    dFinTrt = Now
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Durée du traitement : " & Format$(dFinTrt - dDebutTrt, "hh:mm:ss"))
    Formulaire.AfficherTexteComplet
    
    Exit Sub
    
Dysfonctionnement:
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
        " Un grain de sable s'est glissé dans la mécanique bien huilée de vérification d'une table CSV." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
        "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & vbCrLf & Err.Description)
    Formulaire.AfficherTexteComplet
    
    Call TerminerTraitement
    
    Set Preferences = Nothing
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ExporterFichierCSV
' Rôle      : Exporter une table vers un fichier CSV
' Paramètre : N/A
' Résultat  : Fichier CSV créé avec le contenu de la table
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ExporterFichierCSV()

    Dim wsFeuille As Worksheet
    ' Préférences de l'utilisateur renseignées dans l'onglet "Préférences"
    Dim Preferences As Preferences
    ' Zone de communication entre le formulaire et les modules
    Dim ZoneComm As ZoneCommFormCSV
    ' Horodatage du traitement
    Dim dDebutTrt As Date, dFinTrt As Date
    
    dDebutTrt = Now

    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    Call InitialiserTraitement
    
    ' Classeur source = classeur actif
    ZoneComm.NomClasseur1 = ActiveWorkbook.Name
    
    ' Vérifie que le classeur actif contient une table
    Set wsFeuille = ActiveSheet
    If StrComp(wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_LIB_TABLE).Value, CI_LIBELLE_NOM_TABLE) = 0 And _
       wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_NOM_TABLE).Value <> "" Then
        ZoneComm.NomTable = wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_NOM_TABLE).Value
    Else
        ZoneComm.NomTable = ""
    End If
    
    ' Afficher le formulaire afin de suivre l'évolution du traitement
    With Formulaire
        .Afficher
        ' Désactiver les saisies du formulaire et renseigner les valeurs
        ' Fonctionnalité exécutée
        With .ComboBoxExec
            .Value = FORM_EXEC_EXPORTER_CSV
            .Enabled = False
        End With
        ' Nom du classeur de travail
        With .ComboFic1
            .Value = ZoneComm.NomClasseur1
            .Enabled = False
        End With
        ' Nom de la table mise-à-jour
        With .ComboTable
            .Value = ZoneComm.NomTable
            .Enabled = False
        End With
        ' Nom du fichier exporté
        With .TextBoxNomFichier
            .Value = ""
        End With
        ' Les boutons "fichier" et "Exécuter" sont désactivés
        .BtnExec.Enabled = False
        .BtnChoisirFichier.Enabled = False
        .Fermeture.Enabled = False
    End With
    
    If ZoneComm.NomTable = "" Then
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " La feuille active """ & ActiveSheet.Name & """ ne contient pas de table CSV.")
    Else
        ' Recopier les préférences de l'utilisateur dans la zone de communication afin d'avoir des valeurs par défaut
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Chargement des préférences.")
        Set Preferences = New Preferences
        With Preferences
            ' Récupérer les préférences du classeur qui contient la table
            .NomClasseur = ZoneComm.NomClasseur1
            ZoneComm.SeparateurLigne = .SeparateurLigne
            ZoneComm.EncodageAdodb = .EncodageAdodb
            ZoneComm.SeparateurCSV = .SeparateurCSV
            ZoneComm.SeparateurDecimales = .SeparateurDecimales
            ZoneComm.SeparDecimalesHorodatage = .SeparDecimalesHorodatage
            ZoneComm.EnteteFichierCSV = .EnteteFichierCSV
            ZoneComm.IndicateurTexte = .IndicateurTexte
            If .EcritureFlux = ECRIRE_FLUX_PRESSE_PAPIERS Then
                ZoneComm.EcrireContenu = ECRIRE_FLUX_PRESSE_PAPIERS
            Else
                ' Le nom du fichier sera demandé après les contrôles de la table s'ils sont sans erreur
                ZoneComm.EcrireContenu = ECRIRE_FLUX_FICHIER_NOM_A_SAISIR
            End If
            ZoneComm.SupprimerEspacesInutilesDroite = .SupprimerEspacesInutilesDroite
            ZoneComm.SupprimerEspacesInutilesGauche = .SupprimerEspacesInutilesGauche
            ZoneComm.GenererCompteRendu = .GenererCompteRendu
            ZoneComm.NomFichierRepertoire = .RepertoireTravail
        End With
            
        Call FormExporterFichierCSV(ZoneComm)
    End If
    
    With Formulaire
        ' Résactiver les saisies du formulaire et renseigner les valeurs
        .ComboBoxExec.Enabled = True
        ' Nom du classeur de travail
        .ComboFic1.Enabled = True
        ' Nom de la table mise-à-jour
        .ComboTable.Enabled = True
        ' Les boutons "fichier" et "Exécuter" sont désactivés
        .BtnExec.Enabled = True
        .BtnChoisirFichier.Enabled = True
        .Fermeture.Enabled = True
        .ActualiserTauxProgres (100)
        .AfficherTexte (Format$(Now, "hh:mm:ss") & " Fin du traitement.")
    End With

    Call TerminerTraitement
    Set Preferences = Nothing
    
    dFinTrt = Now
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Durée du traitement : " & Format$(dFinTrt - dDebutTrt, "hh:mm:ss"))
    Formulaire.AfficherTexteComplet
    
    Exit Sub
    
Dysfonctionnement:
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
        " Un grain de sable s'est glissé dans la mécanique bien huilée d'exportation dans un fichier CSV." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
        "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & vbCrLf & Err.Description)
    Formulaire.AfficherTexteComplet
    
    Call TerminerTraitement
    
    Set Preferences = Nothing
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ImporterFichierCSV
' Rôle      : Importer un fichier CSV dans la feuille active
' Paramètre : N/A
' Résultat  : Fichier CSV chargé dans le tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ImporterFichierCSV()

    Dim wsFeuille As Worksheet
    ' Préférences de l'utilisateur renseignées dans l'onglet "Préférences"
    Dim Preferences As Preferences
    ' Zone de communication entre le formulaire et les modules
    Dim ZoneComm As ZoneCommFormCSV
    Dim sRepertoireTravail As String
    ' Horodatage du traitement
    Dim dDebutTrt As Date, dFinTrt As Date
    
    dDebutTrt = Now

    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    Call InitialiserTraitement
    
    ' Classeur source = classeur actif
    ZoneComm.NomClasseur1 = ActiveWorkbook.Name
    
    ' Vérifie que le classeur actif contient une table
    Set wsFeuille = ActiveSheet
    If StrComp(wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_LIB_TABLE).Value, CI_LIBELLE_NOM_TABLE) = 0 And _
       wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_NOM_TABLE).Value <> "" Then
        ZoneComm.NomTable = wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_NOM_TABLE).Value
    Else
        ZoneComm.NomTable = ""
    End If
    
    ' Afficher le formulaire de progression du traitement
    With Formulaire
        .Afficher
        ' Désactiver les saisies du formulaire et renseigner les valeurs
        ' Fonctionnalité exécutée
        With .ComboBoxExec
            .Value = FORM_EXEC_IMPORTER_CSV
            .Enabled = False
        End With
        ' Nom du classeur de travail
        With .ComboFic1
            .Value = ZoneComm.NomClasseur1
            .Enabled = False
        End With
        ' Nom de la table mise-à-jour
        With .ComboTable
            .Value = ZoneComm.NomTable
            .Enabled = False
        End With
        ' Nom du fichier importé
        With .TextBoxNomFichier
            .Value = ZoneComm.NomFichierRepertoire
        End With
        ' Les boutons "fichier" et "Exécuter" sont désactivés
        .BtnExec.Enabled = False
        .BtnChoisirFichier.Enabled = False
        .Fermeture.Enabled = False
    End With
    
    If ZoneComm.NomTable = "" Then
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " La feuille active """ & ActiveSheet.Name & """ ne contient pas de table CSV.")
    Else
        ' Charger les préférences de l'utilisateur
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Chargement des préférences.")
        Set Preferences = New Preferences
        With Preferences
            .NomClasseur = ZoneComm.NomClasseur1
            ZoneComm.SeparateurLigne = .SeparateurLigne
            ZoneComm.ParserCsv = .ParserCsv
            ZoneComm.EncodageAdodb = .EncodageAdodb
            ZoneComm.SeparateurCSV = .SeparateurCSV
            ZoneComm.SeparateurDecimales = .SeparateurDecimales
            ZoneComm.SeparDecimalesHorodatage = .SeparDecimalesHorodatage
            ZoneComm.EnteteFichierCSV = .EnteteFichierCSV
            ZoneComm.IndicateurTexte = .IndicateurTexte
            ZoneComm.SupprimerEspacesInutilesDroite = .SupprimerEspacesInutilesDroite
            ZoneComm.SupprimerEspacesInutilesGauche = .SupprimerEspacesInutilesGauche
            ZoneComm.GenererCompteRendu = .GenererCompteRendu
            sRepertoireTravail = .RepertoireTravail
            ZoneComm.VerificationListeColonnes = .VerificationListeColonnes
        End With
        
        ' Demander à l'utilisateur de sélectionner le fichier CSV à lire
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Sélectionner le fichier CSV à importer.")
        ZoneComm.NomFichierRepertoire = OuvrirBoiteDialogueFichier(TypeBoiteDialogue:=BOITE_DIALOGUE_SELECTIONNER_FICHIER, _
            Chemin:=sRepertoireTravail & ZoneComm.NomTable & ".csv", _
            FileDialogOpenFilter:=AD_OPEN_FILTER_TXT)
            
        Select Case True
            Case ZoneComm.NomFichierRepertoire = ""
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Aucun fichier n'a été sélectionné. Traitement annulé.")
            Case Formulaire.ComboBoxParser.Text = FORM_PARSER_SPLIT And Formulaire.ComboIndicTxt.Text <> FORM_INDIC_AUCUN
                 Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Le parser Split ne gère pas les indicateurs de texte.")
            Case Else
                ' Actualiser le nom du fichier à importer dans le formulaire
                Formulaire.TextBoxNomFichier.Value = ZoneComm.NomFichierRepertoire
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Importer le fichier CSV """ & ZoneComm.NomFichierRepertoire & """ dans la feuille active """ & ActiveSheet.Name & """.")
                ' Appel de la macro d'importation générique
                Call FormImporterFichierCSV(ZoneComm)
        End Select
    End If

    With Formulaire
        ' Résactiver les saisies du formulaire et renseigner les valeurs
        .ComboBoxExec.Enabled = True
        ' Nom du classeur de travail
        .ComboFic1.Enabled = True
        ' Nom de la table mise-à-jour
        .ComboTable.Enabled = True
        ' Les boutons "fichier" et "Exécuter" sont désactivés
        .BtnExec.Enabled = True
        .BtnChoisirFichier.Enabled = True
        .Fermeture.Enabled = True
        .ActualiserTauxProgres (100)
        .AfficherTexte (Format$(Now, "hh:mm:ss") & " Fin du traitement.")
        dFinTrt = Now
        .AfficherTexte (Format$(Now, "hh:mm:ss") & " Durée du traitement : " & Format$(dFinTrt - dDebutTrt, "hh:mm:ss"))
        .AfficherTexteComplet
    End With
    
    Call TerminerTraitement
    Set Preferences = Nothing
        
    Exit Sub
    
Dysfonctionnement:
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
        " Un grain de sable s'est glissé dans la mécanique bien huilée d'importation d'un fichier CSV." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
        "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & vbCrLf & Err.Description)
    Formulaire.AfficherTexteComplet
    
    Call TerminerTraitement
    
    Set Preferences = Nothing

End Sub
