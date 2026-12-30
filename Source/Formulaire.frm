VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Formulaire 
   Caption         =   "Gérer les tables (structures, données)"
   ClientHeight    =   8415.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   12075
   OleObjectBlob   =   "Formulaire.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Formulaire"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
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
' |  1.01   | 04/12/2026 | Ne pas afficher les suppressions d'espaces inutiles avec l'importation OpenText               |
' |         |            | Masquer la saisie du séparateur CSV si "Autre" n'est pas sélectionné dans la liste déroulante |
' |         |            | Déplacer la case à cocher "Générer un compte-rendu" au-dessus de "colorier les données modif" |
' |         |            | Le séparateur de ligne n'est pas utilisé par OpenText lors de l'importation, il peut être     |
' |         |            | masqué dans le formulaire pour openText.                                                      |
' |  1.03   | 20/12/2026 | Le parser Split n'est pas compatible avec l'indicateur de texte                               |
' +---------+------------+-----------------------------------------------------------------------------------------------+

'-------------------------------------------------------------------------------------------------------------------------
' Gestion du formulaire (bouton, initialisation des listes déroulantes, afficher/masquer des listes, puces, etc
'-------------------------------------------------------------------------------------------------------------------------

' +--------------------------------+-------------------------------------------------------------------------------------+
' | Fonction / Procédure           | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | BtnChoisirFichier_Click        | Afficher une boite de dialogue afin de sélectionner un nom de fichier ou un         |
' |                                | répertoire                                                                          |
' | BtnChoisirCouleur_Click        | Choisir la couleur de surlignage des différences (comparaison de tables)            |
' | BtnExec_Click                  | Ecécuter le traitement de la fonctionnalité sélectionnée                            |
' | CheckBoxPP_Change              | Masquer / afficher le nom du fichier si export ou non vers le presse-papiers        |
' | ComboBoxExec_Change            |  Ajuster les objets affichés en fonction de la fonctionnalité choisie               |
' | ComboEntete_Change             | Si l'en-tête choisi ne contient pas le nom de la table alors l'importation de       |
' |                                | fichiers commençant par la saisie de l'utilisateur ne peut pas être réalisée car le |
' |                                | système ne pourra pas déterminer dans quelle table les données devront être         |
' |                                | enregistrées.                                                                       |
' | ComboSeparateur_Change         | Affiche ou masque la zone de saisie "Autre séparateur"                              |
' | ComboTable_Change              | Gérer la modification du nom de la table                                            |
' | Fermeture_Click                | Gérer le clic sur le bouton "Fermer"                                                |
' | ComboFic1_Change               | Si le nom du fichier sélectionné change alors on réactualise la liste des tables    |
' |                                | présentes dans le fichier                                                           |
' | ComboFic2_Change               | Le classeur 1 ne peut pas être identique au classeur 2.                             |
' | TextBoxCommencePar_Change      | Vérifie le contenu de la saisie "Commence par"                                      |
' |                                | Si le champ est renseigné alors l'utilisateur doit trenseigner un répertoire de     |
' |                                | travail sinon un fichier.                                                           |
' |                                | Le champ de saisie ne peut contenir que des caractères alphanumériques ou un trait  |
' |                                | de soulignement.                                                                    |
' | UserForm_Activate              | Activation du formulaire.                                                           |
' |                                | Renseigner les valeurs des listes déroulantes                                       |
' |                                | Récupérer les préférences afin d'initialiser les valeurs pré affichées des listes   |
' |                                | déroulantes                                                                         |
' | Masquer                        | Masque le formulaire                                                                |
' | ActualiserTauxProgres          | Actualise la barre de progression lorsque le taux est modifié                       |
' | AfficherTexte                  | Actualiser le texte affiché dans la console en concaténant le nouveau texte en      |
' |                                | paramètre et en ne sélectionnant que les 15 dernières lignes ajoutées.              |
' | AfficherTexteComplet           | Actualiser le texte affiché dans la console en concaténant le nouveau texte en      |
' |                                | paramètre                                                                           |
' | EffacerTexte                   | Effacer le texte de la console                                                      |
' | ActualiserListeClasseurs       | Réactualiser la liste des classeurs ouverts par ajout/suppression afin d'éviter un  |
' |                                | événement de modification qui mettrait à jour la liste des tables.                  |
' | RenseignerZoneCommCSV          | Recopie les données saisies par l'utilisateur dans une zone de communication        |
' |                                | standardisée pour d'autres modules                                                  |
' | RenseignerZoneCommSQL          | Recopie les données saisies par l'utilisateur dans une zone de communication        |
' |                                | standardisée pour d'autres modules                                                  |
' | NomRepertoireFichier           | Récupère le nom du répertoire / du fichier à afficher dans le champ de saisie du    |
' |                                | fichier / répertoire                                                                |
' | GetDirectory                   | Récupère le nom du répertoire                                                       |
' +--------------------------------+-------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

' Taux d'avancement précédent affiché
Dim iTauxPrecedent As Integer
' Répertoire par défaut
Dim sRepertoireTravail  As String

' Texte complet (concaténation de tous les textes affichés pendant un traitement)
Dim sTexteComplet As String

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : BtnChoisirCouleur_Click
' Rôle      : Afficher une boite de dialogue avec la palette des couleurs
' Résultat  : Modifie la couleur de marquage des différences
'-------------------------------------------------------------------------------------------------------------------------
' Bouton Couleur
Private Sub BtnChoisirCouleur_Click()

    Dim lCouleur As Long

    ' Afficher la palette et récupérer le numéro de la couleur choisie
    lCouleur = ChoisirCouleur()
    If lCouleur <> -1 Then
        ' Modifier la couleur de la zone texte afin de visualiser le choix
        Me.TextBoxCouleur.BackColor = lCouleur
    End If

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : BtnChoisirFichier_Click
' Rôle      : Afficher une boite de dialogue afin de sélectionner un nom de fichier ou un répertoire
' Résultat  : Si le champ "Commençant par" a été renseigné alors la sélection d'un répertoire sera proposée sinon celle d'un fichier.
'-------------------------------------------------------------------------------------------------------------------------
Private Sub BtnChoisirFichier_Click()

    Dim sChemin As String
    
    If TextBoxCommencePar.Text = "" Then
        Select Case ComboBoxExec.Text
            Case FORM_EXEC_IMPORTER_CSV, FORM_EXEC_CHARGER_CSV
                ' Afficher une boite de dialogue qui permet de sélectionner un nom de fichier CSV
                sChemin = OuvrirBoiteDialogueFichier(TypeBoiteDialogue:=BOITE_DIALOGUE_SELECTIONNER_FICHIER, _
                    Chemin:=sRepertoireTravail & IIf(ComboTable.Text = "", "Table", ComboTable.Text) & ".csv", _
                    FileDialogOpenFilter:=AD_OPEN_FILTER_TXT)
                If sChemin <> "" Then
                    TextBoxNomFichier.Value = sChemin
                End If
            Case FORM_EXEC_EXPORTER_CSV
                ' Afficher une boite de dialogue qui permet de saisir un nom de fichier CSV
                sChemin = OuvrirBoiteDialogueFichier(TypeBoiteDialogue:=BOITE_DIALOGUE_ENREGISTRER_SOUS, _
                    Chemin:=sRepertoireTravail & IIf(ComboTable.Text = "", "Table", ComboTable.Text) & ".csv", _
                    FileDialogSaveAsFilter:=AD_SAVE_OPTION_AS_FILTER_CSV_SEMICOLON)
                If sChemin <> "" Then
                    TextBoxNomFichier.Value = sChemin
                End If
            Case FORM_EXEC_EXPORTER_SQL, FORM_EXEC_GENERER_REQUETE
                ' Afficher une boite de dialogue qui permet de saisir un nom de fichier SQL
                sChemin = OuvrirBoiteDialogueFichier(TypeBoiteDialogue:=BOITE_DIALOGUE_APPLICATION_ENREGISTRER_SOUS, _
                    Chemin:=sRepertoireTravail & IIf(ComboTable.Text = "", "Table", ComboTable.Text) & ".sql", _
                    FileFilter:="Fichier SQL (*.sql),*.sql")
                TextBoxNomFichier.Value = sChemin
        End Select
    Else
        ' Afficher une boite de dialogue afin de sélectionner un répertoire
        sChemin = OuvrirBoiteDialogueFichier(TypeBoiteDialogue:=BOITE_DIALOGUE_SELECTIONNER_REPERTOIRE, Chemin:=sRepertoireTravail)
        If sChemin <> "" Then
            TextBoxNomFichier.Value = sChemin & "\"
        End If
    End If
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : BtnExec_Click
' Rôle      : Ecécuter le traitement de la fonctionnalité sélectionnée
' Résultat  : La fonctionnalité choisie est exécutée
'-------------------------------------------------------------------------------------------------------------------------
Private Sub BtnExec_Click()
    
    ' Horodatage du traitement
    Dim dDebutTrt As Date, dFinTrt As Date
    
    dDebutTrt = Now
    ' Les boutons "fichier" et "Exécuter" sont désactivés
    BtnExec.Enabled = False
    Fermeture.Enabled = False
    BtnChoisirFichier.Enabled = False
    
    ' Effacer le contenu de la console
    Call EffacerTexte
    ' La barre de progression passe à 0%
    Call ActualiserTauxProgres(0)
    
    ' Lancer un traitement en fonction du choix de l'utilisateur
    Select Case ComboBoxExec.Text

        ' Importer un fichier CSV dans la table sélectionnée
        Case FORM_EXEC_IMPORTER_CSV
            Select Case True
                ' Vérifie que les informations obligatoires sont renseignées
                ' Nom du classeur dans lequel importer le fichier CSV doit être renseigné
                Case ComboFic1.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " " & LabelFic1.Caption & " non renseigné.")
                ' Si le classeur sélectionné n'est plus ouvert dans Excel.
                ' Classeur fermé par l'utilisateur lorsque plusieurs classeurs sont ouverts et affichés dans la liste, la liste ne peut pas être rafraichie à la fermeture d'un classeur.
                Case Not EstClasseurOuvert(ComboFic1.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " le " & LabelFic1.Caption & " n'est pas ouvert dans Excel.")
                ' Table cible non renseignée
                Case ComboTable.Text = "" And TextBoxCommencePar.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Aucune table n'a été sélectionnée.")
                ' Séparateur CSV "Autre" choisi, mais la valeur alternative n'est pas renseignée
                Case StrComp(ComboSeparateur.Text, FORM_SEPARATEUR_CSV_AUTRE) = 0 And TextBoxSeparateur.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Aucun autre séparateur n'a été renseigné.")
                ' Répertoire / Nom du fichier à importer non renseigné
                Case Trim$(TextBoxNomFichier.Text) = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Le " & LabelNomFichier.Caption & " n'est pas renseigné.")
                ' Si le champ "Commence par" est renseigné alors vérifier que le répertoire source existe
                Case TextBoxCommencePar.Text <> "" And Not RepertoireExiste(TextBoxNomFichier.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Le répertoire n'existe pas.")
                ' Vérifie l'absence d'indicateur de texte pour l'importation par Split (non géré)
                Case StrComp(ComboBoxParser.Text, FORM_PARSER_SPLIT) = 0 And StrComp(ComboIndicTxt.Text, FORM_INDIC_AUCUN) <> 0
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Le parser Split ne gère pas les indicateurs de texte.")
                Case Else
                    Call FormImporterFichierCSV(RenseignerZoneCommCSV)
            End Select
        
        ' Charger un fichier CSV dans un nouveau classeur
        Case FORM_EXEC_CHARGER_CSV
            ' Vérifie que les informations obligatoires sont renseignées
            Select Case True
                ' Si le classeur sélectionné n'est plus ouvert dans Excel.
                ' Classeur fermé par l'utilisateur lorsque plusieurs classeurs sont ouverts et affichés dans la liste, la liste ne peut pas être rafraichie à la fermeture d'un classeur.
                Case Not EstClasseurOuvert(ComboFic1.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " le " & LabelFic1.Caption & " n'est pas ouvert dans Excel.")
                ' Table source et cible non renseignée
                Case ComboTable.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Aucune table n'a été sélectionnée.")
                ' Séparateur CSV "Autre" choisi, mais la valeur alternative n'est pas renseignée
                Case StrComp(ComboSeparateur.Text, FORM_SEPARATEUR_CSV_AUTRE) = 0 And TextBoxSeparateur.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Aucun autre séparateur n'a été renseigné.")
                ' Nom du fichier à charger non renseigné
                Case TextBoxNomFichier.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Le " & LabelNomFichier.Caption & " n'est pas renseigné.")
                Case TextBoxNomFichier.Text <> "" And Not FichierExiste(TextBoxNomFichier.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Le fichier """ & TextBoxNomFichier.Text & """ n'existe pas.")
                Case Else
                    Call FormChargerFichierCSV(RenseignerZoneCommCSV)
            End Select
        
        ' Réactualiser les tables existantes, et ajouter les nouvelles tables présentes dans le contrat d'interface
        ' Remarque : aucune suppression des tables absentes du contrat d'interface
        Case FORM_EXEC_CREER_TABLES
            ' Vérifie que les informations obligatoires sont renseignées
            Select Case True
                ' Nom du classeur dans lequel les tables seront créées doit être renseigné
                Case ComboFic1.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " " & LabelFic1.Caption & " non renseigné.")
                ' Si le classeur sélectionné n'est plus ouvert dans Excel.
                ' Classeur fermé par l'utilisateur lorsque plusieurs classeurs sont ouverts et affichés dans la liste, la liste ne peut pas être rafraichie à la fermeture d'un classeur.
                Case Not EstClasseurOuvert(ComboFic1.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " le " & LabelFic1.Caption & " n'est pas ouvert dans Excel.")
                Case Else
                    Call FormCreerActualiserTables(Workbooks(ComboFic1.Text))
            End Select
        
        ' Copier le contrat d'interface et le contenu de toutes les tables d'un fichier vers un autre
        ' Cela permet de faire des montées de version des macros sans devoir modifier le code VBA
        Case FORM_EXEC_COPIER_MDD
            ' Vérifie que les informations obligatoires sont renseignées
            Select Case True
                ' Le nom du fichier source doit être renseigné
                Case ComboFic1.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " " & LabelFic1.Caption & " non renseigné.")
                ' Si le classeur sélectionné n'est plus ouvert dans Excel.
                ' Classeur fermé par l'utilisateur lorsque plusieurs classeurs sont ouverts et affichés dans la liste, la liste ne peut pas être rafraichie à la fermeture d'un classeur.
                Case Not EstClasseurOuvert(ComboFic1.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " le " & LabelFic1.Caption & " n'est pas ouvert dans Excel.")
                ' Le nom du fichier cible doit être renseigné
                Case ComboFic2.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " " & LabelFic2.Caption & " non renseigné.")
                ' Si le classeur sélectionné n'est plus ouvert dans Excel.
                ' Classeur fermé par l'utilisateur lorsque plusieurs classeurs sont ouverts et affichés dans la liste, la liste ne peut pas être rafraichie à la fermeture d'un classeur.
                Case Not EstClasseurOuvert(ComboFic2.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " le " & LabelFic2.Caption & " n'est pas ouvert dans Excel.")
                ' Les noms des 2 fichiers doivent être différents
                Case ComboFic1.Text = ComboFic2.Text
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Les 2 classeurs ne peuvent pas être identiques.")
                Case Else
                    Call FormCopierMDD(RenseignerZoneCommCSV)
            End Select
        
        ' Exporter le contenu d'une table dans un fichier CSV
        Case FORM_EXEC_EXPORTER_CSV
            ' Vérifie que les informations obligatoires sont renseignées
            Select Case True
                ' Le nom du fichier source doit être renseigné
                Case ComboFic1.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " " & LabelFic1.Caption & " non renseigné.")
                ' Si le classeur sélectionné n'est plus ouvert dans Excel.
                ' Classeur fermé par l'utilisateur lorsque plusieurs classeurs sont ouverts et affichés dans la liste, la liste ne peut pas être rafraichie à la fermeture d'un classeur.
                Case Not EstClasseurOuvert(ComboFic1.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " le " & LabelFic1.Caption & " n'est pas ouvert dans Excel.")
                ' Le champ "Commence par" ou le nom de la table doit être renseigné
                Case ComboTable.Text = "" And TextBoxCommencePar.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Aucune table n'a été sélectionnée.")
                ' Séparateur CSV "Autre" choisi, mais la valeur alternative n'est pas renseignée
                Case StrComp(ComboSeparateur.Text, FORM_SEPARATEUR_CSV_AUTRE) = 0 And TextBoxSeparateur.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Aucun autre séparateur n'a été renseigné.")
                ' Le nom du fichier doit être renseigné si la cible n'est pas le presse-papiers
                Case Trim$(TextBoxNomFichier.Text) = "" And StrComp(ComboBoxSortie.Text, FORM_ECRITURE_FLUX_FICHIER) = 0
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Le " & LabelNomFichier.Caption & " n'est pas renseigné.")
                ' Si le champ "Commence Par" est resneigné alors le répertoire cible doit exister
                Case TextBoxCommencePar.Text <> "" And Not RepertoireExiste(TextBoxNomFichier.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Le répertoire n'existe pas.")
                Case Else
                    Call FormExporterFichierCSV(RenseignerZoneCommCSV)
            End Select
        
        ' Comparer le contenu d'une table dans 2 classeurs différents.
        Case FORM_EXEC_COMPARER_2_CLASSEURS
            ' Vérifie que les informations obligatoires sont renseignées
            Select Case True
                ' Le nom du fichier source doit être renseigné
                Case ComboFic1.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " " & LabelFic1.Caption & " non renseigné.")
                ' Si le classeur sélectionné n'est plus ouvert dans Excel.
                ' Classeur fermé par l'utilisateur lorsque plusieurs classeurs sont ouverts et affichés dans la liste, la liste ne peut pas être rafraichie à la fermeture d'un classeur.
                Case Not EstClasseurOuvert(ComboFic1.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " le " & LabelFic1.Caption & " n'est pas ouvert dans Excel.")
                ' Le fichier 2 doit être renseigné
                Case ComboFic2.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " " & LabelFic2.Caption & " non renseigné.")
                ' Si le classeur sélectionné n'est plus ouvert dans Excel.
                ' Classeur fermé par l'utilisateur lorsque plusieurs classeurs sont ouverts et affichés dans la liste, la liste ne peut pas être rafraichie à la fermeture d'un classeur.
                Case Not EstClasseurOuvert(ComboFic2.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " le " & LabelFic2.Caption & " n'est pas ouvert dans Excel.")
                ' Le nom de la table doit être renseigné si le champ "Commence par" est vide
                Case ComboTable.Text = "" And TextBoxCommencePar.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Aucune table n'a été sélectionnée.")
                ' Le nom du fichier source doit être différent du fichier cible
                Case ComboFic1.Text = ComboFic2.Text
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Les fichiers à comparer doivent être différents.")
                Case Else
                    Call FormComparerFichiersCSV(RenseignerZoneCommCSV)
            End Select

        ' Générer une requête SQL afin de pouvoir insérer le contenu de la table dans une base de données
        Case FORM_EXEC_GENERER_REQUETE
            ' Vérifie que les informations obligatoires sont renseignées
            Select Case True
                ' Le nom du fichier source doit être renseigné
                Case ComboFic1.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " " & LabelFic1.Caption & " non renseigné.")
                ' Si le classeur sélectionné n'est plus ouvert dans Excel.
                ' Classeur fermé par l'utilisateur lorsque plusieurs classeurs sont ouverts et affichés dans la liste, la liste ne peut pas être rafraichie à la fermeture d'un classeur.
                Case Not EstClasseurOuvert(ComboFic1.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " le " & LabelFic1.Caption & " n'est pas ouvert dans Excel.")
                ' Le nom de la table doit être renseigné si le champ "Commence par" est vide
                Case ComboTable.Text = "" And TextBoxCommencePar.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Aucune table n'a été sélectionnée.")
                Case Trim$(TextBoxNomFichier.Text) = "" And StrComp(ComboBoxSortie.Text, FORM_ECRITURE_FLUX_FICHIER) = 0
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Le " & LabelNomFichier.Caption & " n'est pas renseigné.")
                ' Si le champ "Comment par" est renseigné alors le répertoire cible doit exister
                Case TextBoxCommencePar.Text <> "" And Not RepertoireExiste(TextBoxNomFichier.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Le répertoire n'existe pas.")
                Case Else
                    Call FormGenererRequeteInsertion(RenseignerZoneCommSQL)
            End Select
            
        ' Générer une commande SELECT qui permettent de récupérer le contenu d'une table sous forme de données SQL, en vue d'une insertion
        Case FORM_EXEC_EXPORTER_SQL
            ' Vérifie que les informations obligatoires sont renseignées
            Select Case True
                ' Le nom du fichier source doit être renseigné
                Case ComboFic1.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " " & LabelFic1.Caption & " non renseigné.")
                ' Si le classeur sélectionné n'est plus ouvert dans Excel.
                ' Classeur fermé par l'utilisateur lorsque plusieurs classeurs sont ouverts et affichés dans la liste, la liste ne peut pas être rafraichie à la fermeture d'un classeur.
                Case Not EstClasseurOuvert(ComboFic1.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " le " & LabelFic1.Caption & " n'est pas ouvert dans Excel.")
                ' Le nom de la table doit être renseigné si le champ "Commence par" est vide
                Case ComboTable.Text = "" And TextBoxCommencePar.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Aucune table n'a été sélectionnée.")
                ' Le répertoire / nom de fichier doit être renseigné si la sortie n'est pas le presse-papiers
                Case Trim$(TextBoxNomFichier.Text) = "" And StrComp(ComboBoxSortie.Text, FORM_ECRITURE_FLUX_FICHIER) = 0
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Le " & LabelNomFichier.Caption & " n'est pas renseigné.")
                ' Si le champ "Comment par" est renseigné alors le répertoire cible doit exister
                Case TextBoxCommencePar.Text <> "" And Not RepertoireExiste(TextBoxNomFichier.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Le répertoire n'existe pas.")
                Case Else
                    Call FormExporterRequeteSQL(RenseignerZoneCommSQL)
            End Select
            
        ' Vérifier le contenu des tables par rapport au format attendu dans un fichier CSV
        Case FORM_EXEC_VERIFIER_CSV
            ' Vérifie que les informations obligatoires sont renseignées
            Select Case True
                ' Le nom du fichier source doit être renseigné
                Case ComboFic1.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " " & LabelFic1.Caption & " non renseigné.")
                ' Si le classeur sélectionné n'est plus ouvert dans Excel.
                ' Classeur fermé par l'utilisateur lorsque plusieurs classeurs sont ouverts et affichés dans la liste, la liste ne peut pas être rafraichie à la fermeture d'un classeur.
                Case Not EstClasseurOuvert(ComboFic1.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " le " & LabelFic1.Caption & " n'est pas ouvert dans Excel.")
                ' Le nom de la table doit être renseigné si le champ "Commence par" est vide
                Case ComboTable.Text = "" And TextBoxCommencePar.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Aucune table n'a été sélectionnée.")
                ' Séparateur CSV "Autre" choisi, mais la valeur alternative n'est pas renseignée
                Case StrComp(ComboSeparateur.Text, FORM_SEPARATEUR_CSV_AUTRE) = 0 And TextBoxSeparateur.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Aucun autre séparateur n'a été renseigné.")
                Case Else
                    Call FormVerifierFichierCSV(RenseignerZoneCommCSV)
            End Select
        
        ' Vérifier le contenu des tables par rapport au format attendu dans une requête SQL
        Case FORM_EXEC_VERIFIER_SQL
            ' Vérifie que les informations obligatoires sont renseignées
            Select Case True
                ' Le nom du fichier source doit être renseigné
                Case ComboFic1.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " " & LabelFic1.Caption & " non renseigné.")
                ' Si le classeur sélectionné n'est plus ouvert dans Excel.
                ' Classeur fermé par l'utilisateur lorsque plusieurs classeurs sont ouverts et affichés dans la liste, la liste ne peut pas être rafraichie à la fermeture d'un classeur.
                Case Not EstClasseurOuvert(ComboFic1.Text)
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " le " & LabelFic1.Caption & " n'est pas ouvert dans Excel.")
                ' Le nom de la table doit être renseigné si le champ "Commence par" est vide
                Case ComboTable.Text = "" And TextBoxCommencePar.Text = ""
                    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Aucune table n'a été sélectionnée.")
                Case Else
                    Call FormVerifierRequeteSQL(RenseignerZoneCommSQL)
            End Select
            
    End Select
        
    Call ActualiserTauxProgres(100)
    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Fin du traitement.")
    
    ' Si un classeur a été ouvert lors d'une importation, alors la liste des classeurs doit être réactualisée
    Call ActualiserListeClasseurs
    
    dFinTrt = Now
    Call AfficherTexte(Format$(Now, "hh:mm:ss") & " Durée du traitement : " & Format$(dFinTrt - dDebutTrt, "hh:mm:ss"))
    Call AfficherTexteComplet
    
    ' Les boutons "fichier" et "Exécuter" sont réactivés
    BtnExec.Enabled = True
    BtnChoisirFichier.Enabled = True
    Fermeture.Enabled = True
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ComboBoxExec_Change
' Rôle      :  Ajuster les objets affichés en fonction de la fonctionnalité choisie
'-------------------------------------------------------------------------------------------------------------------------
Private Sub ComboBoxExec_Change()

    Select Case ComboBoxExec.Text
    
        Case FORM_EXEC_VERIFIER_CSV
            ' Classeur 1
            LabelFic1.Caption = "Classeur source"
            LabelFic1.Visible = True
            ComboFic1.Visible = True
            ' Classeur 2
            LabelFic2.Visible = False
            ComboFic2.Visible = False
            ' Table
            LabelTable.Visible = True
            ComboTable.Visible = True
            ' Commençant par
            LabelCommencant.Visible = True
            TextBoxCommencePar.Visible = True
            ' Nom du fichier / répertoire
            LabelNomFichier.Visible = False
            TextBoxNomFichier.Visible = False
            BtnChoisirFichier.Visible = False
            ' Options visibles
            MultiPage.Pages(1).Visible = True
            ' Encodage
            LabelEncodage.Visible = False
            ComboEncodage.Visible = False
            ' Fin de ligne
            LabelFinLigne.Visible = False
            ComboFinLigne.Visible = False
            ' Séparateur CSV
            ComboSeparateur.Visible = True
            If StrComp(ComboSeparateur.Text, FORM_SEPARATEUR_CSV_AUTRE) = 0 Then
                TextBoxSeparateur.Visible = True
            Else
                TextBoxSeparateur.Visible = False
            End If
            ' Entete du fichier
            LabelEntete.Visible = False
            ComboEntete.Visible = False
            ' Séparateur de décimales
            LabelSepDec.Visible = False
            LabelSepDecHoro.Visible = False
            ComboSepDec.Visible = False
            ComboSepDecHoro.Visible = False
            ' Indicateur de texte
            LabelIndicTxt.Visible = False
            ComboIndicTxt.Visible = False
            ' Parser
            LabelParser.Visible = False
            ComboBoxParser.Visible = False
            ' Ecriture du résultat
            LabelSortie.Visible = False
            ComboBoxSortie.Visible = False
            ' Ecriture du résultat
            LabelSortie.Visible = False
            ComboBoxSortie.Visible = False
            LabelOptions.Visible = True
            ' Supprimer les espaces inutiles
            CheckBoxRTrim.Visible = True
            CheckBoxLTrim.Visible = True
            ' Afficher les options de comparaison
            CheckBoxInserer.Visible = False
            CheckBoxReporter.Visible = False
            CheckBoxSupprimer.Visible = False
            CheckBoxColorier.Visible = False
            ' Générer un compte-rendu
            CheckBoxGenererCR.Visible = False
            ' Vérification des colonnes lors de l'importation
            CheckBoxVerifCol.Visible = False
            ' Choix de la couleur pour marquer les différences lors d'une comparaison
            BtnChoisirCouleur.Visible = False
            TextBoxCouleur.Visible = False
        
        Case FORM_EXEC_EXPORTER_CSV
            ' Classeur 1
            LabelFic1.Caption = "Classeur source"
            LabelFic1.Visible = True
            ComboFic1.Visible = True
            ' Classeur 2
            LabelFic2.Visible = False
            ComboFic2.Visible = False
            ' Table
            LabelTable.Visible = True
            ComboTable.Visible = True
            ' Si l'exportation vers le presse-papiers a été choisie alors on ne peut exporter qu'une table
            If StrComp(ComboBoxSortie.Text, FORM_ECRITURE_FLUX_PRESSE_PAPIERS) = 0 Then
                LabelNomFichier.Visible = False
                TextBoxNomFichier.Visible = False
                BtnChoisirFichier.Visible = False
                ' Commençant par
                TextBoxCommencePar.Visible = False
                TextBoxCommencePar.Text = ""
                LabelCommencant.Visible = False
            Else
                LabelNomFichier.Visible = True
                TextBoxNomFichier.Visible = True
                TextBoxNomFichier.Value = NomRepertoireFichier(ComboTable.Text, TextBoxCommencePar.Text, TextBoxNomFichier.Value, "Csv")
                BtnChoisirFichier.Visible = True
                ' Commençant par
                TextBoxCommencePar.Visible = True
                LabelCommencant.Visible = True
            End If
            ' Nom du fichier / répertoire
            If TextBoxCommencePar.Text = "" Then
                LabelNomFichier.Caption = "Fichier cible"
            Else
                LabelNomFichier.Caption = "Répertoire cible"
            End If
            ' Options visibles
            MultiPage.Pages(1).Visible = True
            ' Encodage
            LabelEncodage.Visible = True
            ComboEncodage.Visible = True
            ' Fin de ligne
            LabelFinLigne.Visible = True
            ComboFinLigne.Visible = True
            ' Séparateur CSV
            LabelSeparateur.Visible = True
            ComboSeparateur.Visible = True
            If StrComp(ComboSeparateur.Text, FORM_SEPARATEUR_CSV_AUTRE) = 0 Then
                TextBoxSeparateur.Visible = True
            Else
                TextBoxSeparateur.Visible = False
            End If
            ' Entete du fichier
            LabelEntete.Visible = True
            ComboEntete.Visible = True
            ' Séparateur de décimales
            LabelSepDec.Visible = True
            LabelSepDecHoro.Visible = True
            ComboSepDec.Visible = True
            ComboSepDecHoro.Visible = True
            ' Indicateur de texte
            LabelIndicTxt.Visible = True
            ComboIndicTxt.Visible = True
            ' Parser
            LabelParser.Visible = False
            ComboBoxParser.Visible = False
            ' Ecriture du résultat
            LabelSortie.Visible = True
            ComboBoxSortie.Visible = True
            LabelOptions.Visible = True
            ' Supprimer les espaces inutiles
            CheckBoxRTrim.Visible = True
            CheckBoxLTrim.Visible = True
            ' Afficher les options de comparaison
            CheckBoxInserer.Visible = False
            CheckBoxReporter.Visible = False
            CheckBoxSupprimer.Visible = False
            CheckBoxColorier.Visible = False
            ' Générer un compte-rendu
            CheckBoxGenererCR.Visible = True
            ' Vérification des colonnes lors de l'importation
            CheckBoxVerifCol.Visible = False
            ' Choix de la couleur pour marquer les différences lors d'une comparaison
            BtnChoisirCouleur.Visible = False
            TextBoxCouleur.Visible = False
            
        Case FORM_EXEC_IMPORTER_CSV
            ' Classeur 1
            LabelFic1.Caption = "Classeur cible"
            LabelFic1.Visible = True
            ComboFic1.Visible = True
            ' Classeur 2
            LabelFic2.Visible = False
            ComboFic2.Visible = False
            ' Table
            LabelTable.Visible = True
            ComboTable.Visible = True
            ' Commençant par
            If (StrComp(ComboEntete.Text, FORM_ENTETE_FICHIER_LISTE_COLONNES) = 0 Or StrComp(ComboEntete.Text, FORM_ENTETE_FICHIER_SANS) = 0) And _
                StrComp(ComboBoxExec.Text, FORM_EXEC_IMPORTER_CSV) = 0 Then
                ' Importation d'un dossier impossible si le fichier CSV ne contient pas le nom de la table
                TextBoxCommencePar.Visible = False
                TextBoxCommencePar.Text = ""
                LabelCommencant.Visible = False
            Else
                TextBoxCommencePar.Visible = True
                LabelCommencant.Visible = True
            End If
            ' Nom du fichier / répertoire
            If TextBoxCommencePar.Text = "" Then
                LabelNomFichier.Caption = "Fichier source"
            Else
                LabelNomFichier.Caption = "Répertoire source"
            End If
            LabelNomFichier.Visible = True
            TextBoxNomFichier.Value = NomRepertoireFichier(ComboTable.Text, TextBoxCommencePar.Text, TextBoxNomFichier.Value, "Csv")
            TextBoxNomFichier.Visible = True
            BtnChoisirFichier.Visible = True
            ' Options visibles
            MultiPage.Pages(1).Visible = True
            ' Encodage
            LabelEncodage.Visible = True
            ComboEncodage.Visible = True
            ' Séparateur CSV
            LabelSeparateur.Visible = True
            ComboSeparateur.Visible = True
            If StrComp(ComboSeparateur.Text, FORM_SEPARATEUR_CSV_AUTRE) = 0 Then
                TextBoxSeparateur.Visible = True
            Else
                TextBoxSeparateur.Visible = False
            End If
            ' Entete du fichier
            LabelEntete.Visible = True
            ComboEntete.Visible = True
            ' Parser
            LabelParser.Visible = True
            ComboBoxParser.Visible = True
            ' Ecriture du résultat
            LabelSortie.Visible = False
            ComboBoxSortie.Visible = False
            ' Séparateur de décimales
            LabelSepDec.Visible = True
            LabelSepDecHoro.Visible = True
            ComboSepDec.Visible = True
            ComboSepDecHoro.Visible = True
            ' Indicateur de texte
            LabelIndicTxt.Visible = True
            ComboIndicTxt.Visible = True
            LabelOptions.Visible = True
            ' Supprimer les espaces inutiles
            If StrComp(ComboBoxParser.Text, FORM_PARSER_SPLIT) = 0 Then
                CheckBoxRTrim.Visible = True
                CheckBoxLTrim.Visible = True
                ' Fin de ligne
                LabelFinLigne.Visible = True
                ComboFinLigne.Visible = True
            Else
                CheckBoxRTrim.Visible = False
                CheckBoxLTrim.Visible = False
                ' Fin de ligne
                LabelFinLigne.Visible = False
                ComboFinLigne.Visible = False
            End If
            ' Afficher les options de comparaison
            CheckBoxInserer.Visible = False
            CheckBoxReporter.Visible = False
            CheckBoxSupprimer.Visible = False
            CheckBoxColorier.Visible = False
            ' Générer un compte-rendu
            CheckBoxGenererCR.Visible = True
            ' Vérification des colonnes lors de l'importation
            CheckBoxVerifCol.Visible = True
            ' Choix de la couleur pour marquer les différences lors d'une comparaison
            BtnChoisirCouleur.Visible = False
            TextBoxCouleur.Visible = False
    
        Case FORM_EXEC_CHARGER_CSV
            ' Classeur 1
            LabelFic1.Caption = "Contrat Interface"
            LabelFic1.Visible = True
            ComboFic1.Visible = True
            ' Classeur 2
            LabelFic2.Visible = False
            ComboFic2.Visible = False
            ' Table
            LabelTable.Visible = True
            ComboTable.Visible = True
            ' Commençant par
            TextBoxCommencePar.Visible = False
            TextBoxCommencePar.Text = ""
            LabelCommencant.Visible = False
            ' Nom du fichier
            LabelNomFichier.Caption = "Fichier source"
            LabelNomFichier.Visible = True
            TextBoxNomFichier.Value = NomRepertoireFichier(ComboTable.Text, TextBoxCommencePar.Text, TextBoxNomFichier.Value, "Csv")
            TextBoxNomFichier.Visible = True
            BtnChoisirFichier.Visible = True
            ' Options visibles
            MultiPage.Pages(1).Visible = True
            ' Encodage
            LabelEncodage.Visible = True
            ComboEncodage.Visible = True
            ' Séparateur CSV
            LabelSeparateur.Visible = True
            ComboSeparateur.Visible = True
            If StrComp(ComboSeparateur.Text, FORM_SEPARATEUR_CSV_AUTRE) = 0 Then
                TextBoxSeparateur.Visible = True
            Else
                TextBoxSeparateur.Visible = False
            End If
            ' Entete du fichier
            LabelEntete.Visible = True
            ComboEntete.Visible = True
            ' Séparateur de décimales
            LabelSepDec.Visible = True
            LabelSepDecHoro.Visible = True
            ComboSepDec.Visible = True
            ComboSepDecHoro.Visible = True
            ' Indicateur de texte
            LabelIndicTxt.Visible = True
            ComboIndicTxt.Visible = True
            ' Parser
            LabelParser.Visible = True
            ComboBoxParser.Visible = True
            ' Ecriture du résultat
            LabelSortie.Visible = False
            ComboBoxSortie.Visible = False
            LabelOptions.Visible = True
            ' Supprimer les espaces inutiles
            If StrComp(ComboBoxParser.Text, FORM_PARSER_SPLIT) = 0 Then
                CheckBoxRTrim.Visible = True
                CheckBoxLTrim.Visible = True
                ' Fin de ligne
                LabelFinLigne.Visible = True
                ComboFinLigne.Visible = True
            Else
                CheckBoxRTrim.Visible = False
                CheckBoxLTrim.Visible = False
                ' Fin de ligne
                LabelFinLigne.Visible = False
                ComboFinLigne.Visible = False
            End If
            ' Afficher les options de comparaison
            CheckBoxInserer.Visible = False
            CheckBoxReporter.Visible = False
            CheckBoxSupprimer.Visible = False
            CheckBoxColorier.Visible = False
            ' Générer un compte-rendu
            CheckBoxGenererCR.Visible = False
            ' Vérification des colonnes lors de l'importation
            CheckBoxVerifCol.Visible = False
            ' Choix de la couleur pour marquer les différences lors d'une comparaison
            BtnChoisirCouleur.Visible = False
            TextBoxCouleur.Visible = False
        
        Case FORM_EXEC_COMPARER_2_CLASSEURS
            ' Classeur 1
            LabelFic1.Caption = "Classeur 1"
            LabelFic1.Visible = True
            ComboFic1.Visible = True
            ' Classeur 2
            LabelFic2.Caption = "Classeur 2"
            LabelFic2.Visible = True
            ComboFic2.Visible = True
            ' Table
            LabelTable.Visible = True
            ComboTable.Visible = True
            ' Commençant par
            LabelCommencant.Visible = True
            TextBoxCommencePar.Visible = True
            ' Nom du fichier / répertoire
            LabelNomFichier.Visible = False
            TextBoxNomFichier.Visible = False
            BtnChoisirFichier.Visible = False
            ' Options visibles
            MultiPage.Pages(1).Visible = True
            ' Encodage
            LabelEncodage.Visible = False
            ComboEncodage.Visible = False
            ' Fin de ligne
            LabelFinLigne.Visible = False
            ComboFinLigne.Visible = False
            ' Séparateur CSV
            LabelSeparateur.Visible = False
            ComboSeparateur.Visible = False
            TextBoxSeparateur.Visible = False
            ' Entete du fichier
            LabelEntete.Visible = False
            ComboEntete.Visible = False
            ' Séparateur de décimales
            LabelSepDec.Visible = False
            LabelSepDecHoro.Visible = False
            ComboSepDec.Visible = False
            ComboSepDecHoro.Visible = False
            ' Indicateur de texte
            LabelIndicTxt.Visible = False
            ComboIndicTxt.Visible = False
            ' Parser
            LabelParser.Visible = False
            ComboBoxParser.Visible = False
            ' Ecriture du résultat
            LabelSortie.Visible = False
            ComboBoxSortie.Visible = False
            LabelOptions.Visible = True
            ' Supprimer les espaces inutiles
            CheckBoxRTrim.Visible = True
            CheckBoxLTrim.Visible = True
            ' Afficher les options de comparaison
            CheckBoxInserer.Visible = True
            CheckBoxReporter.Visible = True
            CheckBoxSupprimer.Visible = True
            CheckBoxColorier.Visible = True
            ' Générer un compte-rendu
            CheckBoxGenererCR.Visible = False
            ' Vérification des colonnes lors de l'importation
            CheckBoxVerifCol.Visible = False
            ' Choix de la couleur pour marquer les différences lors d'une comparaison
            BtnChoisirCouleur.Visible = True
            TextBoxCouleur.Visible = True
            
        Case FORM_EXEC_VERIFIER_SQL
            ' Classeur 1
            LabelFic1.Caption = "Classeur source"
            LabelFic1.Visible = True
            ComboFic1.Visible = True
            ' Classeur 2
            LabelFic2.Visible = False
            ComboFic2.Visible = False
            ' Table
            LabelTable.Visible = True
            ComboTable.Visible = True
            ' Commençant par
            LabelCommencant.Visible = True
            TextBoxCommencePar.Visible = True
            ' Nom du fichier / répertoire
            LabelNomFichier.Visible = False
            TextBoxNomFichier.Visible = False
            BtnChoisirFichier.Visible = False
            ' Options visibles
            MultiPage.Pages(1).Visible = True
            ' Encodage
            LabelEncodage.Visible = False
            ComboEncodage.Visible = False
            ' Fin de ligne
            LabelFinLigne.Visible = False
            ComboFinLigne.Visible = False
            ' Séparateur CSV
            LabelSeparateur.Visible = False
            ComboSeparateur.Visible = False
            TextBoxSeparateur.Visible = False
            ' Entete du fichier
            LabelEntete.Visible = False
            ComboEntete.Visible = False
            ' Séparateur de décimales
            LabelSepDec.Visible = False
            LabelSepDecHoro.Visible = False
            ComboSepDec.Visible = False
            ComboSepDecHoro.Visible = False
            ' Indicateur de texte
            LabelIndicTxt.Visible = False
            ComboIndicTxt.Visible = False
            ' Parser
            LabelParser.Visible = False
            ComboBoxParser.Visible = False
            ' Ecriture du résultat
            LabelSortie.Visible = False
            ComboBoxSortie.Visible = False
            LabelOptions.Visible = True
            ' Supprimer les espaces inutiles
            CheckBoxRTrim.Visible = True
            CheckBoxLTrim.Visible = True
            ' Afficher les options de comparaison
            CheckBoxInserer.Visible = False
            CheckBoxReporter.Visible = False
            CheckBoxSupprimer.Visible = False
            CheckBoxColorier.Visible = False
            ' Générer un compte-rendu
            CheckBoxGenererCR.Visible = False
            ' Vérification des colonnes lors de l'importation
            CheckBoxVerifCol.Visible = False
            ' Choix de la couleur pour marquer les différences lors d'une comparaison
            BtnChoisirCouleur.Visible = False
            TextBoxCouleur.Visible = False
    
        Case FORM_EXEC_EXPORTER_SQL
            ' Classeur 1
            LabelFic1.Caption = "Classeur source"
            LabelFic1.Visible = True
            ComboFic1.Visible = True
            ' Classeur 2
            LabelFic2.Visible = False
            ComboFic2.Visible = False
            ' Table
            LabelTable.Visible = True
            ComboTable.Visible = True
            If StrComp(ComboBoxSortie.Text, FORM_ECRITURE_FLUX_PRESSE_PAPIERS) = 0 Then
                LabelNomFichier.Visible = False
                TextBoxNomFichier.Visible = False
                BtnChoisirFichier.Visible = False
                TextBoxCommencePar.Visible = False
                TextBoxCommencePar.Text = ""
                LabelCommencant.Visible = False
            Else
                LabelNomFichier.Visible = True
                TextBoxNomFichier.Visible = True
                TextBoxNomFichier.Value = NomRepertoireFichier(ComboTable.Text, TextBoxCommencePar.Text, TextBoxNomFichier.Value, "sql")
                BtnChoisirFichier.Visible = True
                ' Commençant par
                LabelCommencant.Visible = True
                TextBoxCommencePar.Visible = True
            End If
            ' Nom du fichier / répertoire
            If TextBoxCommencePar.Text = "" Then
                LabelNomFichier.Caption = "Fichier cible"
            Else
                LabelNomFichier.Caption = "Répertoire cible"
            End If
            ' Options visibles
            MultiPage.Pages(1).Visible = True
            ' Encodage
            LabelEncodage.Visible = True
            ComboEncodage.Visible = True
            ' Fin de ligne
            LabelFinLigne.Visible = True
            ComboFinLigne.Visible = True
            ' Séparateur CSV
            LabelSeparateur.Visible = False
            ComboSeparateur.Visible = False
            TextBoxSeparateur.Visible = False
            ' Entete du fichier
            LabelEntete.Visible = False
            ComboEntete.Visible = False
            ' Séparateur de décimales
            LabelSepDec.Visible = False
            LabelSepDecHoro.Visible = False
            ComboSepDec.Visible = False
            ComboSepDecHoro.Visible = False
            ' Indicateur de texte
            LabelIndicTxt.Visible = False
            ComboIndicTxt.Visible = False
            ' Parser
            LabelParser.Visible = False
            ComboBoxParser.Visible = False
            ' Ecriture du résultat
            LabelSortie.Visible = True
            ComboBoxSortie.Visible = True
            LabelOptions.Visible = True
            ' Supprimer les espaces inutiles
            CheckBoxRTrim.Visible = True
            CheckBoxLTrim.Visible = True
            ' Afficher les options de comparaison
            CheckBoxInserer.Visible = False
            CheckBoxReporter.Visible = False
            CheckBoxSupprimer.Visible = False
            CheckBoxColorier.Visible = False
            ' Générer un compte-rendu
            CheckBoxGenererCR.Visible = True
            ' Vérification des colonnes lors de l'importation
            CheckBoxVerifCol.Visible = False
            ' Choix de la couleur pour marquer les différences lors d'une comparaison
            BtnChoisirCouleur.Visible = False
            TextBoxCouleur.Visible = False
            
        Case FORM_EXEC_CREER_TABLES
            ' Classeur 1
            LabelFic1.Caption = "Classeur cible"
            LabelFic1.Visible = True
            ComboFic1.Visible = True
            ' Classeur 2
            LabelFic2.Visible = False
            ComboFic2.Visible = False
            ' Table
            LabelTable.Visible = False
            ComboTable.Visible = False
            ' Commençant par
            TextBoxCommencePar.Visible = False
            LabelCommencant.Visible = False
            ' Nom du fichier
            LabelNomFichier.Visible = False
            TextBoxNomFichier.Visible = False
            BtnChoisirFichier.Visible = False
            ' Options visibles
            MultiPage.Pages(1).Visible = False
            ' Vérification des colonnes lors de l'importation
            CheckBoxVerifCol.Visible = False
            ' Choix de la couleur pour marquer les différences lors d'une comparaison
            BtnChoisirCouleur.Visible = False
            TextBoxCouleur.Visible = False
        
        Case FORM_EXEC_COPIER_MDD
            ' Classeur 1
            LabelFic1.Caption = "Classeur source"
            LabelFic1.Visible = True
            ComboFic1.Visible = True
            ' Classeur 2
            LabelFic2.Caption = "Classeur cible"
            LabelFic2.Visible = True
            ComboFic2.Visible = True
            ' Table
            LabelTable.Visible = False
            ComboTable.Visible = False
            ' Commençant par
            TextBoxCommencePar.Visible = False
            LabelCommencant.Visible = False
            ' Nom du fichier
            LabelNomFichier.Visible = False
            TextBoxNomFichier.Visible = False
            BtnChoisirFichier.Visible = False
            ' Options visibles
            MultiPage.Pages(1).Visible = False
            ' Vérification des colonnes lors de l'importation
            CheckBoxVerifCol.Visible = False
            ' Choix de la couleur pour marquer les différences lors d'une comparaison
            BtnChoisirCouleur.Visible = False
            TextBoxCouleur.Visible = False
        
        Case FORM_EXEC_GENERER_REQUETE
            ' Classeur 1
            LabelFic1.Caption = "Classeur source"
            LabelFic1.Visible = True
            ComboFic1.Visible = True
            ' Classeur 2
            LabelFic2.Visible = False
            ComboFic2.Visible = False
            ' Table
            LabelTable.Visible = True
            ComboTable.Visible = True
            ' Commençant par
            LabelCommencant.Visible = True
            TextBoxCommencePar.Visible = True
            If StrComp(ComboBoxSortie.Text, FORM_ECRITURE_FLUX_PRESSE_PAPIERS) = 0 Then
                LabelNomFichier.Visible = False
                TextBoxNomFichier.Visible = False
                BtnChoisirFichier.Visible = False
                TextBoxCommencePar.Visible = False
                TextBoxCommencePar.Text = ""
                LabelCommencant.Visible = False
            Else
                LabelNomFichier.Visible = True
                TextBoxNomFichier.Visible = True
                TextBoxNomFichier.Value = NomRepertoireFichier(ComboTable.Text, TextBoxCommencePar.Text, TextBoxNomFichier.Value, "sql")
                BtnChoisirFichier.Visible = True
                TextBoxCommencePar.Visible = True
                LabelCommencant.Visible = True
            End If
            ' Nom du fichier / répertoire
            If TextBoxCommencePar.Text = "" Then
                LabelNomFichier.Caption = "Fichier cible"
            Else
                LabelNomFichier.Caption = "Répertoire cible"
            End If
            ' Options visibles
            MultiPage.Pages(1).Visible = True
            ' Encodage
            LabelEncodage.Visible = True
            ComboEncodage.Visible = True
            ' Fin de ligne
            LabelFinLigne.Visible = True
            ComboFinLigne.Visible = True
            ' Séparateur CSV
            LabelSeparateur.Visible = False
            ComboSeparateur.Visible = False
            TextBoxSeparateur.Visible = False
            ' Entete du fichier
            LabelEntete.Visible = False
            ComboEntete.Visible = False
            ' Séparateur de décimales
            LabelSepDec.Visible = False
            LabelSepDecHoro.Visible = False
            ComboSepDec.Visible = False
            ComboSepDecHoro.Visible = False
            ' Indicateur de texte
            LabelIndicTxt.Visible = False
            ComboIndicTxt.Visible = False
            ' Parser
            LabelParser.Visible = False
            ComboBoxParser.Visible = False
            ' Ecriture du résultat
            LabelSortie.Visible = True
            ComboBoxSortie.Visible = True
            LabelOptions.Visible = False
            ' Supprimer les espaces inutiles
            CheckBoxRTrim.Visible = False
            CheckBoxLTrim.Visible = False
            ' Afficher les options de comparaison
            CheckBoxInserer.Visible = False
            CheckBoxReporter.Visible = False
            CheckBoxSupprimer.Visible = False
            CheckBoxColorier.Visible = False
            ' Générer un compte-rendu
            CheckBoxGenererCR.Visible = False
            ' Vérification des colonnes lors de l'importation
            CheckBoxVerifCol.Visible = False
            ' Choix de la couleur pour marquer les différences lors d'une comparaison
            BtnChoisirCouleur.Visible = False
            TextBoxCouleur.Visible = False
    
    End Select

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ComboBoxParser_Change
' Rôle      : Masquer/afficher la suppression des espaces inutiles en fonction du parser
'-------------------------------------------------------------------------------------------------------------------------
Private Sub ComboBoxParser_Change()
            
    If StrComp(ComboBoxParser.Text, FORM_PARSER_SPLIT) = 0 Then
        ' Le parser Split ne gère pas les indicateurs de texte
        ComboIndicTxt.Visible = False
        LabelIndicTxt.Visible = False
        ComboIndicTxt.Text = FORM_INDIC_AUCUN
        CheckBoxRTrim.Visible = True
        CheckBoxLTrim.Visible = True
        ' Fin de ligne
        LabelFinLigne.Visible = True
        ComboFinLigne.Visible = True
    Else
        ComboIndicTxt.Visible = True
        LabelIndicTxt.Visible = True
        CheckBoxRTrim.Visible = False
        CheckBoxLTrim.Visible = False
        ' Fin de ligne
        LabelFinLigne.Visible = False
        ComboFinLigne.Visible = False
    End If

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ComboBoxSortie_Change
' Rôle      : Si la sortie du flux est le presse-papiers alors il n'est pas possible de faire des actions sur des noms de tables génériques
' Résultat  : Modifie les options proposées en fonction du flux de sortie
'-------------------------------------------------------------------------------------------------------------------------
Private Sub ComboBoxSortie_Change()

    ' Si export vers le presse-papiers alors on masque la saisie du nom du fichier
    If StrComp(ComboBoxSortie.Text, FORM_ECRITURE_FLUX_PRESSE_PAPIERS) = 0 Then
        ' Désactiver la saisie du nom du fichier
        LabelNomFichier.Visible = False
        TextBoxNomFichier.Visible = False
        BtnChoisirFichier.Visible = False
        TextBoxCommencePar.Visible = False
        TextBoxCommencePar.Text = ""
        LabelCommencant.Visible = False
    Else
        ' Activer la saisie des noms de fichier
        LabelNomFichier.Visible = True
        TextBoxNomFichier.Visible = True
        BtnChoisirFichier.Visible = True
        TextBoxCommencePar.Visible = True
        LabelCommencant.Visible = True
    End If

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ComboEntete_Change
' Rôle      : Si l'en-tête choisi ne contient pas le nom de la table alors l'importation de fichiers commençant par la saisie de l'utilisateur
'             ne peut pas être réalisée car le système ne pourra pas déterminer dans quelle table les données devront être enregistrées.
' Résultat  : Affiche ou masque la zone de saisie "Commence par"
'-------------------------------------------------------------------------------------------------------------------------
Private Sub ComboEntete_Change()

    If (StrComp(ComboEntete.Text, FORM_ENTETE_FICHIER_LISTE_COLONNES) = 0 Or _
       StrComp(ComboEntete.Text, FORM_ENTETE_FICHIER_SANS) = 0) And StrComp(ComboBoxExec.Text, FORM_EXEC_IMPORTER_CSV) = 0 Then
        ' Importation d'un dossier impossible si le fichier CSV ne contient pas le nom de la table
        TextBoxCommencePar.Visible = False
        TextBoxCommencePar.Text = ""
        LabelCommencant.Visible = False
    Else
        TextBoxCommencePar.Visible = True
        LabelCommencant.Visible = True
    End If

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ComboSeparateur_Change
' Rôle      : Affiche ou masque la zone de saisie "Autre séparateur"
' Résultat  : Si le séparateur CSV "Autre" est choisi alors un champ de saisie est affiché
'-------------------------------------------------------------------------------------------------------------------------
Private Sub ComboSeparateur_Change()

    ' Si le séparateur de fichier CSV choisi est "Autre" alors on affiche le champ de saisie du séparateur
    If StrComp(ComboSeparateur.Value, FORM_SEPARATEUR_CSV_AUTRE) = 0 Then
        TextBoxSeparateur.Visible = True
    Else
        TextBoxSeparateur.Visible = False
    End If
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ComboTable_Change
' Rôle      : Gérer la modification du nom de la table
' Résultat  : Le formulaire n'est plus visible de l'utilisateur
'-------------------------------------------------------------------------------------------------------------------------
Private Sub ComboTable_Change()

    ' Réactualiser le nom du fichier avec le nouveau nom de table
    Select Case ComboBoxExec.Text
        Case FORM_EXEC_IMPORTER_CSV, FORM_EXEC_EXPORTER_CSV, FORM_EXEC_CHARGER_CSV
            TextBoxNomFichier.Value = NomRepertoireFichier(ComboTable.Text, TextBoxCommencePar.Text, TextBoxNomFichier.Value, "Csv")
        Case FORM_EXEC_EXPORTER_SQL, FORM_EXEC_GENERER_REQUETE
            TextBoxNomFichier.Value = NomRepertoireFichier(ComboTable.Text, TextBoxCommencePar.Text, TextBoxNomFichier.Value, "sql")
    End Select
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : Fermeture_Click
' Rôle      : Gérer le clic sur le bouton "Fermer"
' Résultat  : Le formulaire n'est plus visible de l'utilisateur
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Fermeture_Click()
    
    Call Masquer

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ComboFic1_Change
' Rôle      : Si le nom du fichier sélectionné change alors on réactualise la liste des tables présentes dans le fichier
'-------------------------------------------------------------------------------------------------------------------------
Private Sub ComboFic1_Change()

    Dim wbClasseur As Workbook, wsFeuille As Worksheet, IcCombo As Long
    ' Liste des tables
    Dim tsListeTables As New TS_Tableau, sNomTable As String
    Dim sNomTableListeDeroulante As String
    ' Table de travail pour récupérer le nom de la feuille sur laquelle elle est présente
    Dim tsTable As New TS_Tableau
    
    ' Si la liste déroulante est vide alors on quitte la procédure
    If ComboFic1.ListCount = 0 Then
        Exit Sub
    End If
   
    ' Mettre à jour la liste des tables à partir du fichier sélectionné
    sNomTableListeDeroulante = ComboTable.Text
    ComboTable.Clear
    
    ' Si le classeur n'est plus ouvert dans Excel (fermé par l'utilisateur)
    If Not EstClasseurOuvert(ComboFic1.Text) Then
        Call AfficherTexte("Le classeur """ & ComboFic1.Text & """ a été fermé et n'est plus disponible. Le formulaire doit être fermé puis relancé afin de pouvoir poursuivre les traitements.")
        Exit Sub
    End If
    
    Set wbClasseur = Workbooks(ComboFic1.Text)
    IcCombo = 0
    
    ' Vérifie si la liste des tables est présente dans le classeur
    On Error Resume Next
    tsListeTables.Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, wbClasseur, TS_CTR_INTERFACE_NOM_FEUILLE
    Select Case Err.Number
        ' La liste des tables n'existe pas dans ce fichier (fichier CSV chargé depuis le formulaire)
        Case -400
            ' Mettre à jour la liste des tables à partir du fichier sélectionné
            IcCombo = -1
            ' Pour chaque feuille du classeur, rechercher les onglets avec le mot clé "Table" en colonne A
            For Each wsFeuille In wbClasseur.Worksheets
                If StrComp(wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_LIB_TABLE).Value, CI_LIBELLE_NOM_TABLE) = 0 And _
                   wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_NOM_TABLE).Value <> "" Then
                    ComboTable.AddItem wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_NOM_TABLE).Value
                    IcCombo = IcCombo + 1
                    ' Si le nom de la table était renseigné et qu'il est présent dans le nouveau classeur sélectionné alors la nouvelle liste déroulante pointera sur le même nom de table
                    If sNomTableListeDeroulante = "" Then
                        If StrComp(wsFeuille.Name, ActiveSheet.Name) = 0 Then
                            ComboTable.ListIndex = IcCombo
                            sNomTableListeDeroulante = LCase$(ComboTable.Text)
                        End If
                    Else
                        If StrComp(ComboTable.List(IcCombo), sNomTableListeDeroulante) = 0 Then
                            ComboTable.ListIndex = IcCombo
                        End If
                    End If
                End If
            Next wsFeuille
        ' Liste des tables présentes, on ajoute le contenu dans la liste déroulante
        Case 0
            For IcCombo = 1 To tsListeTables.ListObject.ListRows.Count
                ' Récupère le nom de la table dans la liste des tables
                sNomTable = tsListeTables.LigneParPosition(IcCombo).ColumnByName(TS_LISTE_TABLES_NOM_TABLE).Value
                ' Ajoute le nom de la table dans la liste déroulante
                ComboTable.AddItem sNomTable
                ' Si le nom de la table n'est pas renseigné alors la liste déroulante pointe sur la table présente dans la feuille active.
                If sNomTableListeDeroulante = "" Then
                    ' Au lieu de boucler sur toutes les feuilles du classeur, on crée un objet tsTable qui va pointer sur la feuille contenant la table de travail
                    tsTable.Init sNomTable, "", wbClasseur
                    ' Si le nom de la feuille qui contient le tableau structuré est identique au nom de la feuille active alors la liste déroulante pointe sur cette table
                    If StrComp(tsTable.ListObject.DataBodyRange.Worksheet.Name, ActiveSheet.Name) = 0 Then
                        ComboTable.ListIndex = IcCombo - 1
                        sNomTableListeDeroulante = sNomTable
                    End If
                Else
                    ' Si le nom de la table était renseigné dans le formulaire avant réactualisation de la liste des classeurs, et qu'il est présent dans le nouveau classeur sélectionné
                    ' alors la nouvelle liste déroulante pointera sur le même nom de table.
                    If StrComp(ComboTable.List(IcCombo - 1), sNomTableListeDeroulante) = 0 Then
                        ComboTable.ListIndex = IcCombo - 1
                    End If
                End If
            Next IcCombo
        Case Else
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & _
                " Erreur lors du chargement de la liste des tables." & vbCrLf & _
                "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description)
    End Select
    On Error GoTo 0
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ComboFic2_Change
' Rôle      : Le classeur 1 ne peut pas être identique au classeur 2.
' Résultat  : Si le nom choisi est identique au classeur 1 alors le nom de classeur 1 est modifié
'-------------------------------------------------------------------------------------------------------------------------
Private Sub ComboFic2_Change()

    Dim wbClasseur As Workbook, IcCombo As Long

    ' Si la liste déroulante est vide alors on quitte la procédure
    If ComboFic2.ListCount = 0 Then
        Exit Sub
    End If
    
    ' Si le classeur n'est plus ouvert dans Excel (fermé par l'utilisateur)
    If Not EstClasseurOuvert(ComboFic2.Text) Then
        Exit Sub
    End If
    
    If ComboFic2.Text = "" Then
        If ComboFic2.ListCount > 1 Then
        End If
    Else
        ' Réactualiser le nom de fichier de l'autre liste déroulante
        If StrComp(ComboFic2.Text, ComboFic1.Text) = 0 Then
            For IcCombo = 0 To ComboFic2.ListCount - 1
                If StrComp(ComboFic1.Text, ComboFic2.List(IcCombo)) <> 0 Then
                    ComboFic2.ListIndex = IcCombo
                    Exit For
                End If
            Next IcCombo
        End If
    End If
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : TextBoxCommencePar_Change
' Rôle      : Vérifie le contenu de la saisie "Commence par"
'             Si le champ est renseigné alors l'utilisateur doit trenseigner un répertoire de travail sinon un fichier.
'             Le champ de saisie ne peut contenir que des caractères alphanumériques ou un trait de soulignement.
' Résultat  : le formulaire est modifié en fonction de la saisie.
'-------------------------------------------------------------------------------------------------------------------------
Private Sub TextBoxCommencePar_Change()
    
    Dim IcCar As Long, sCar As String, sNouvelleVal As String, IcCombo As Long
    
    ' Si le champ de saisie "Commençant par" n'est pas renseigné
    If Trim$(TextBoxCommencePar.Text) = "" Then
        ComboTable.Enabled = True
        TextBoxCommencePar.Text = ""
        ' Modifier le libellé de saisie d'un nom de fichier / répertoire
        Select Case ComboBoxExec.Text
            Case FORM_EXEC_IMPORTER_CSV
                LabelNomFichier.Caption = "Fichier source"
            Case FORM_EXEC_EXPORTER_CSV, FORM_EXEC_EXPORTER_SQL, FORM_EXEC_GENERER_REQUETE
                LabelNomFichier.Caption = "Fichier cible"
        End Select
        ' Afficher de nouveau la copie vers le presse-papiers
        LabelSortie.Visible = True
        ComboBoxSortie.Visible = True
    Else
        ComboTable.Enabled = False
        ' seuls les caractères alphanumériques et le trait de soulignement sont autorisés
        sNouvelleVal = ""
        For IcCar = 1 To Len(TextBoxCommencePar.Text)
            sCar = Mid$(TextBoxCommencePar.Text, IcCar, 1)
            If InStr(1, "ABCDEFGHIJKLMNOPQRSTUVWXYZ_0123456789", sCar) > 0 Then
                sNouvelleVal = sNouvelleVal & sCar
            End If
        Next IcCar
        TextBoxCommencePar.Text = LCase$(sNouvelleVal)
        ' Modifier le libellé de saisie d'un nom de fichier / répertoire
        Select Case ComboBoxExec.Text
            Case FORM_EXEC_IMPORTER_CSV
                LabelNomFichier.Caption = "Répertoire source"
            Case FORM_EXEC_EXPORTER_CSV, FORM_EXEC_EXPORTER_SQL, FORM_EXEC_GENERER_REQUETE
                LabelNomFichier.Caption = "Répertoire cible"
        End Select
        ' Masquer la copie vers le presse-papiers (incompatible aveec une liste de tables)
        LabelSortie.Visible = False
        ComboBoxSortie.Visible = False
    End If
    
    Select Case ComboBoxExec.Text
        Case FORM_EXEC_IMPORTER_CSV, FORM_EXEC_EXPORTER_CSV, FORM_EXEC_CHARGER_CSV
            TextBoxNomFichier.Value = NomRepertoireFichier(ComboTable.Text, TextBoxCommencePar.Text, TextBoxNomFichier.Value, "Csv")
        Case FORM_EXEC_EXPORTER_SQL, FORM_EXEC_GENERER_REQUETE
            TextBoxNomFichier.Value = NomRepertoireFichier(ComboTable.Text, TextBoxCommencePar.Text, TextBoxNomFichier.Value, "sql")
    End Select
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : UserForm_Activate
' Rôle      : Activation du formulaire.
'             Renseigner les valeurs des listes déroulantes
'             Récupérer les préférences afin d'initialiser les valeurs pré affichées des listes déroulantes
' Résultat  : Le formulaire est prérenseigné avec les préférences de l'utilisateur
'-------------------------------------------------------------------------------------------------------------------------
Private Sub UserForm_Activate()

    Dim sEncodage As String, sSeparateurLigne As String, sSeparateurCSV As String, sEnteteFichier As String, sSeparateurDecimales As String
    Dim sIndicTexte As String, sSeparateurDecimalesHoro As String, sParserCsv As String, sEcritureFlux As String
    ' Préférences de l'utilisateur renseignées dans l'onglet "Préférences"
    Dim Preferences As New Preferences
    Dim IcCombo As Long

    Formulaire.Caption = "Gérer les tables (structure, données) du classeur """ & ActiveWorkbook.Name & """."
    Version.Caption = "Version : " & VERSION_GERER_TABLES_MODELE
    
    ' Mettre à jour la liste des classeurs ouverts
    Call ActualiserListeClasseurs
    
    ' Récupérer les préférences renseignées par l'utilisateur
    With Preferences
        .NomClasseur = ActiveWorkbook.Name
        sEncodage = .LibelleEncodage
        sSeparateurLigne = .LibelleSeparateurLigne
        sSeparateurCSV = .LibelleSeparateurCSV
        sEnteteFichier = .LibelleEnteteFichierCSV
        sSeparateurDecimales = .LibelleSeparateurDecimales
        sSeparateurDecimalesHoro = .LibelleSeparDecimalesHorodatage
        sIndicTexte = .LibelleIndicateurTexte
        CheckBoxRTrim = .SupprimerEspacesInutilesDroite
        CheckBoxLTrim = .SupprimerEspacesInutilesGauche
        CheckBoxGenererCR.Value = .GenererCompteRendu
        ' Détermine le répertoire de travail
        sRepertoireTravail = .RepertoireTravail
        TextBoxNomFichier.Value = sRepertoireTravail
        CheckBoxVerifCol.Value = .VerificationListeColonnes
        TextBoxCouleur.BackColor = .CouleurSurlignageComparaison
        sParserCsv = .LibelleParserCsv
        sEcritureFlux = .LibelleEcritureFlux
    End With
    Set Preferences = Nothing
    
    ' Ajout des encodages dans la liste déroulante
    With ComboEncodage
        .Clear
        .AddItem FORM_ENCODAGE_ADODB_UTF8
        .AddItem FORM_ENCODAGE_ADODB_UTF8_BOM
        .AddItem FORM_ENCODAGE_ADODB_UTF7
        .AddItem FORM_ENCODAGE_ADODB_WINDOWS_1250
        .AddItem FORM_ENCODAGE_ADODB_WINDOWS_1251
        .AddItem FORM_ENCODAGE_ADODB_WINDOWS_1252
        .ListIndex = 0
        For IcCombo = 0 To .ListCount - 1
            If StrComp(.List(IcCombo), sEncodage) = 0 Then
                .ListIndex = IcCombo
                Exit For
            End If
        Next IcCombo
    End With

    ' Ajout des fins de ligne
    With ComboFinLigne
        .Clear
        .AddItem FORM_FIN_DE_LIGNE_WINDOW
        .AddItem FORM_FIN_DE_LIGNE_UNIX
        .AddItem FORM_FIN_DE_LIGNE_MAC
        .ListIndex = 0
        For IcCombo = 0 To .ListCount - 1
            If StrComp(.List(IcCombo), sSeparateurLigne) = 0 Then
                .ListIndex = IcCombo
                Exit For
            End If
        Next IcCombo
    End With
    
    ' Ajout des séparateurs
    With ComboSeparateur
        .Clear
        .AddItem FORM_SEPARATEUR_CSV_POINT_VIRGULE
        .AddItem FORM_SEPARATEUR_CSV_VIRGULE
        .AddItem FORM_SEPARATEUR_CSV_ESPACE
        .AddItem FORM_SEPARATEUR_CSV_TABULATION
        .AddItem FORM_SEPARATEUR_CSV_AUTRE
        .ListIndex = 0
        For IcCombo = 0 To .ListCount - 1
            If StrComp(.List(IcCombo), sSeparateurCSV) = 0 Then
                .ListIndex = IcCombo
                Exit For
            End If
        Next IcCombo
    End With
    
    ' Ajout de la liste des en-têtes
    With ComboEntete
        .Clear
        .AddItem FORM_ENTETE_FICHIER_SANS
        .AddItem FORM_ENTETE_FICHIER_NOM_TABLE
        .AddItem FORM_ENTETE_FICHIER_LISTE_COLONNES
        .AddItem FORM_ENTETE_FICHIER_NOM_TABLE_LISTE_COLONNES
        .ListIndex = 0
        For IcCombo = 0 To .ListCount - 1
            If StrComp(.List(IcCombo), sEnteteFichier) = 0 Then
                .ListIndex = IcCombo
                Exit For
            End If
        Next IcCombo
    End With
    
    ' Ajout des séparateurs de décimales pour les nombres
    With ComboSepDec
        .Clear
        .AddItem FORM_SEPARATEUR_DECIMALES_VIRGULE
        .AddItem FORM_SEPARATEUR_DECIMALES_POINT
        .ListIndex = 0
        For IcCombo = 0 To .ListCount - 1
            If StrComp(.List(IcCombo), sSeparateurDecimales) = 0 Then
                .ListIndex = IcCombo
                Exit For
            End If
        Next IcCombo
    End With
    
    ' Ajout des séparateurs de décimales pour l'horodatage
    With ComboSepDecHoro
        .Clear
        .AddItem FORM_SEPARATEUR_DECIMALES_VIRGULE
        .AddItem FORM_SEPARATEUR_DECIMALES_POINT
        .ListIndex = 0
        For IcCombo = 0 To .ListCount - 1
            If StrComp(.List(IcCombo), sSeparateurDecimalesHoro) = 0 Then
                .ListIndex = IcCombo
                Exit For
            End If
        Next IcCombo
    End With
    
    ' Ajout des indicateurs de texte
    With ComboIndicTxt
        .Clear
        .AddItem FORM_INDIC_AUCUN
        .AddItem FORM_INDIC_APOSTROPHE
        .AddItem FORM_INDIC_GUILLEMET
        .ListIndex = 0
        For IcCombo = 0 To .ListCount - 1
            If StrComp(.List(IcCombo), sIndicTexte) = 0 Then
                .ListIndex = IcCombo
                Exit For
            End If
        Next IcCombo
    End With
    
    ' Ajout de la liste des fonctionnalités
    With ComboBoxExec
        .Clear
        .AddItem FORM_EXEC_IMPORTER_CSV
        .AddItem FORM_EXEC_VERIFIER_CSV
        .AddItem FORM_EXEC_EXPORTER_CSV
        .AddItem FORM_EXEC_CHARGER_CSV
        .AddItem FORM_EXEC_COMPARER_2_CLASSEURS
        .AddItem FORM_EXEC_VERIFIER_SQL
        .AddItem FORM_EXEC_EXPORTER_SQL
        .AddItem FORM_EXEC_GENERER_REQUETE
        .AddItem FORM_EXEC_CREER_TABLES
        .AddItem FORM_EXEC_COPIER_MDD
        .ListIndex = 0
    End With
    
    ' Ajout de la liste des Parser (pour l'importation de fichiers CSV)
    With ComboBoxParser
        .Clear
        .AddItem FORM_PARSER_SPLIT
        .AddItem FORM_PARSER_OPEN_TEXT
        .ListIndex = 0
        For IcCombo = 0 To .ListCount - 1
            If StrComp(.List(IcCombo), sParserCsv) = 0 Then
                .ListIndex = IcCombo
                Exit For
            End If
        Next IcCombo
    End With
    
    ' Ajout de la liste des flux pour écrire le résultat d'exportation
    With ComboBoxSortie
        .Clear
        .AddItem FORM_ECRITURE_FLUX_FICHIER
        .AddItem FORM_ECRITURE_FLUX_PRESSE_PAPIERS
        .ListIndex = 0
        For IcCombo = 0 To .ListCount - 1
            If StrComp(.List(IcCombo), sEcritureFlux) = 0 Then
                .ListIndex = IcCombo
                Exit For
            End If
        Next IcCombo
    End With
    
    ImgBarreProgression.Width = 0
    Me.MultiPage.Value = 0
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : Afficher
' Rôle      : Affiche le formulaire
' Résultat  : Le formulaire est affiché et visible par l'utilisateur.
'-------------------------------------------------------------------------------------------------------------------------
Public Sub Afficher()
    
    ' Afficher le formulaire
    Me.Show 0
    ' Réduire la barre au minimum et afficher 0%
    iTauxPrecedent = -1
    Call ActualiserTauxProgres(0)
    ' Effacer le contenu de la console
    Call EffacerTexte
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : Masquer
' Rôle      : Masque le formulaire
' Résultat  : Le formulaire est fermé et n'est plus visible de l'utilisateur.
'-------------------------------------------------------------------------------------------------------------------------
Public Sub Masquer()
    
    Unload Me

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ActualiserTauxProgres
' Rôle      : Actualise la barre de progression lorsque le taux est modifié
' Paramètre : iTaux (Integer) -> taux de progression du traitement (entre 1 et 100)
' Résultat  : Le formulaire est affiché.
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ActualiserTauxProgres(iTaux As Integer)

    ' Si variation du taux alors on rafraichît la barre de progression
    If iTaux <> iTauxPrecedent Then
        iTauxPrecedent = iTaux
        ' Pourcentage affiché en noir (lorsque le fond est blanc) puis en blanc (sur fond bleu)
        If iTaux < 53 Then
            textePourcentage.ForeColor = vbBlack
        Else
            textePourcentage.ForeColor = vbWhite
        End If
        ' Modifier la longueur de la barre
        ImgBarreProgression.Width = (iTaux * textePourcentage.Width) / 100
        ' Modifier le pourcentage affiché
        textePourcentage = iTaux & " %"
        ' Rafraichir le formulaire
        DoEvents
    End If

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : AfficherTexte
' Rôle      : Actualiser le texte affiché dans la console en concaténant le nouveau texte en paramètre et en ne sélectionnant que les 15 dernières lignes ajoutées.
' Paramètre : sTexte (String) -> Texte à afficher dans la console du formulaire
' Résultat  : Les 15 dernières lignes sont affichées dans la console
'-------------------------------------------------------------------------------------------------------------------------
Public Sub AfficherTexte(sTexte As String)

    Dim sTabTxt() As String, iLigne As Integer, iNbLig As Integer, sTxtConsole As String
    
    ' Constitue le texte complet pour afficher le compte-rendu final
    sTexteComplet = sTexteComplet & IIf(sTexteComplet = "", "", vbCrLf) & sTexte
    
    ' Découpe le texte par ligne à partir du contenu affiché dans la console et du texte à ajouter
    sTabTxt = Split(Console & IIf(Console = "", "", vbCrLf) & sTexte, vbCrLf)
    
    ' Seules les 15 dernières lignes peuvent être affichées
    iNbLig = 0
    ' Texte à afficher dans la console
    sTxtConsole = ""

    ' Concatène les 15 (FORM_NB_LIGNES_CONSOLE) dernières lignes du texte à afficher
    For iLigne = UBound(sTabTxt) To LBound(sTabTxt) Step -1
        ' Calcule le nb de lignes nécessaires par blocs de texte
        iNbLig = iNbLig + 1 + (Len(sTabTxt(iLigne)) - 1) \ FORM_NB_CARACTERES_PAR_LIGNE
        ' Si l'ajout du bloc ne dépasse pas la limite d'affichage de la console
        If iNbLig <= FORM_NB_LIGNES_CONSOLE Then
            sTxtConsole = sTabTxt(iLigne) & IIf(sTxtConsole = "", "", vbCrLf) & sTxtConsole
        Else
            ' Limite atteinte, on cesse de concaténer des blocs de texte
            Exit For
        End If
    Next iLigne
    ' Réactualisation de la console
    Console = sTxtConsole
    DoEvents
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : AfficherTexteComplet
' Rôle      : Actualiser le texte affiché dans la console en concaténant le nouveau texte en paramètre
' Paramètre : sTexte (String) -> Texte à afficher dans la console du formulaire
' Résultat  : Tout le texte est affiché dans la console
'-------------------------------------------------------------------------------------------------------------------------
Public Sub AfficherTexteComplet()

    ' Réactualisation de la console
    Console = sTexteComplet
    DoEvents
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : EffacerTexte
' Rôle      : Effacer le texte de la console
' Paramètre : sTexte (String) -> Texte à afficher dans la console du formulaire
' Résultat  : Les 15 dernières lignes sont affichées dans la console
'-------------------------------------------------------------------------------------------------------------------------
Public Sub EffacerTexte()
    
    Console = ""
    sTexteComplet = ""
    DoEvents

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ActualiserListeClasseurs
' Rôle      : Réactualiser la liste des classeurs ouverts par ajout / suppression afin d'éviter un événement de modification qui mettrait à jour la liste des tables.
'             La MAJ de la liste des tables entraîne une perte du nom de la table sélectionnée.
' Résultat  : Les listes déraoulantes des classeurs sont réacualisées avec les noms des classeurs ouverts
'-------------------------------------------------------------------------------------------------------------------------
Private Sub ActualiserListeClasseurs()
    
    Dim wbClasseur As Workbook, sNomClasseur As String, IcFic1 As Integer, IcFic2 As Integer
    Dim dListeClasseurs As New Dictionary, bClasseurExiste As Boolean
    
    ' Les listes déroulantes qui contiennent les fichiers ouverts dans Excel sont préremplies
    For Each wbClasseur In Workbooks
        ' Vérifie s'il s'agit d'un classeur avec un contrat d'interface et des préférences => contient des  tables gérées par les macros
        ' ou d'un classeur qui contient un fichier CSV ouvert par macro
        If EstFeuilleExistante(wbClasseur, PREF_NOM_FEUILLE_PREFERENCES) And EstFeuilleExistante(wbClasseur, TS_CTR_INTERFACE_NOM_FEUILLE) Or _
           StrComp(wbClasseur.Worksheets(1).Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_LIB_TABLE).Value, CI_LIBELLE_NOM_TABLE) = 0 Then
            
            ' Nom du classeur
            sNomClasseur = wbClasseur.Name
            dListeClasseurs(sNomClasseur) = True
            
            ' Vérifie si le classeur est présent dans la liste ComboFic1 des classeurs
            bClasseurExiste = False
            For IcFic1 = 0 To ComboFic1.ListCount - 1
                If StrComp(ComboFic1.List(IcFic1), sNomClasseur) = 0 Then
                    bClasseurExiste = True
                    ' Si la liste déroulante est vide et Si le nom du classeur actif correspond au nom du classeur ajouté alors on présélectionne le classeur actif
                    If ComboFic1.Text = "" Then
                        If StrComp(ComboFic1.Text, ActiveWorkbook.Name) = 0 Then
                            ComboFic1.ListIndex = IcFic1
                        End If
                    End If
                    Exit For
                End If
            Next IcFic1
            ' Classeur absent de la liste déroulante alors on l'ajoute
            If Not bClasseurExiste Then
                ' Ajout du classeur dans la liste déroulante "Classeur 1"
                ComboFic1.AddItem sNomClasseur
                ' Si la liste déroulante est vide et Si le nom du classeur actif correspond au nom du classeur ajouté alors on présélectionne le classeur actif
                If ComboFic1.Text = "" Then
                    If StrComp(sNomClasseur, ActiveWorkbook.Name) = 0 Then
                        ComboFic1.ListIndex = ComboFic1.ListCount - 1
                    End If
                End If
            End If
            
            ' Vérifie si le classeur est présent dans la liste ComboFic2 des classeurs
            bClasseurExiste = False
            For IcFic2 = 0 To ComboFic2.ListCount - 1
                If StrComp(ComboFic2.List(IcFic2), sNomClasseur) = 0 Then
                    bClasseurExiste = True
                    Exit For
                End If
            Next IcFic2
            ' Classeur absent de la liste déroulante alors on l'ajoute
            If Not bClasseurExiste Then
                ' Ajout du classeur dans la liste déroulante "Classeur 2"
                ComboFic2.AddItem sNomClasseur
            End If
        End If
    Next wbClasseur
    
    ' Supprimer les classeurs fermés des listes déroulantes (depuis le dernier élément vers le premier afin de ne pas se retrouver avec un indice hors tableau)
    For IcFic1 = ComboFic1.ListCount - 1 To 0 Step -1
        If Not dListeClasseurs.Exists(ComboFic1.List(IcFic1)) Then
            ComboFic1.RemoveItem IcFic1
        End If
    Next IcFic1
    For IcFic2 = ComboFic2.ListCount - 1 To 0 Step -1
        If Not dListeClasseurs.Exists(ComboFic2.List(IcFic2)) Then
            ComboFic2.RemoveItem IcFic2
        End If
    Next IcFic2
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : RenseignerZoneCommCSV
' Rôle      : Recopie les données saisies par l'utilisateur dans une zone de communication standardisée pour d'autres modules
' Paramètre : ZoneCommFormCSV -> Zone de communication pour les modules de gestion des fichiers CSV
' Résultat  : Les valeurs de la zone de communication sont renseignées
'-------------------------------------------------------------------------------------------------------------------------
Private Function RenseignerZoneCommCSV() As ZoneCommFormCSV

    ' 1ère page du formulaire : Gérer
    
    ' Nom des classeurs
    RenseignerZoneCommCSV.NomClasseur1 = ComboFic1.Text
    RenseignerZoneCommCSV.NomClasseur2 = ComboFic2.Text
    ' Nom de la table à traiter
    RenseignerZoneCommCSV.NomTable = ComboTable.Text
    RenseignerZoneCommCSV.CommencePar = TextBoxCommencePar.Text
    ' Nom du fichier ou du répertoire
    RenseignerZoneCommCSV.NomFichierRepertoire = Trim$(TextBoxNomFichier.Text)
    
    ' 2ème page du formulaire : options
    
    ' Encodage du fichier CSV
    RenseignerZoneCommCSV.EncodageAdodb = ConvertirEncodage(ComboEncodage.Text)
    ' Séparateur de fin de ligne
    RenseignerZoneCommCSV.SeparateurLigne = ConvertirSeparateurLigne(ComboFinLigne.Text)
    ' Séparateur du fichier CSV
    RenseignerZoneCommCSV.SeparateurCSV = ConvertirSeparateurCSV(ComboSeparateur.Text)
    RenseignerZoneCommCSV.SeparateurCsvAutre = TextBoxSeparateur.Text
    ' En-tête présent (avec le nom de la table, le nom des colonnes, les 2)
    RenseignerZoneCommCSV.EnteteFichierCSV = ConvertirEnteteCSV(ComboEntete.Text)
    ' Séparateur des décimales
    RenseignerZoneCommCSV.SeparateurDecimales = ConvertirSeparateurDecimales(ComboSepDec.Text)
    RenseignerZoneCommCSV.SeparDecimalesHorodatage = ConvertirSeparateurDecimales(ComboSepDecHoro.Text)
    ' Indicateur de texte
    RenseignerZoneCommCSV.IndicateurTexte = ConvertirIndicateurTexte(ComboIndicTxt.Text)
    ' Suppression des espaces inutiles
    RenseignerZoneCommCSV.SupprimerEspacesInutilesDroite = CheckBoxRTrim.Value
    RenseignerZoneCommCSV.SupprimerEspacesInutilesGauche = CheckBoxLTrim.Value
    ' Copier dans le presse-papiers
    RenseignerZoneCommCSV.EcrireContenu = ConvertirEcritureFlux(ComboBoxSortie.Text)
    ' Parser CSV
    RenseignerZoneCommCSV.ParserCsv = ConvertirParserCsv(ComboBoxParser)
    ' Option de comparaison
    RenseignerZoneCommCSV.ComparaisonInserer = CheckBoxInserer.Value
    RenseignerZoneCommCSV.ComparaisonModifier = CheckBoxReporter.Value
    RenseignerZoneCommCSV.ComparaisonSupprimer = CheckBoxSupprimer.Value
    RenseignerZoneCommCSV.ComparaisonColorier = CheckBoxColorier.Value
    ' Générer un compte-rendu
    RenseignerZoneCommCSV.GenererCompteRendu = CheckBoxGenererCR.Value
    ' Vérification des colonnes
    RenseignerZoneCommCSV.VerificationListeColonnes = CheckBoxVerifCol.Value
    ' Couleur de surlignage
    RenseignerZoneCommCSV.CouleurSurlignage = TextBoxCouleur.BackColor
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : RenseignerZoneCommSQL
' Rôle      : Recopie les données saisies par l'utilisateur dans une zone de communication standardisée pour d'autres modules
' Paramètre : ZoneCommFormSQL -> Zone de communication pour les modules de gestion des requêtes SQL
' Résultat  : Les valeurs de la zone de communication sont renseignées
'-------------------------------------------------------------------------------------------------------------------------
Private Function RenseignerZoneCommSQL() As ZoneCommFormSQL

    ' 1ère page du formulaire : Gérer
    
    ' Nom des classeurs
    RenseignerZoneCommSQL.NomClasseur1 = ComboFic1.Text
    ' Nom de la table à traiter
    RenseignerZoneCommSQL.NomTable = ComboTable.Text
    RenseignerZoneCommSQL.CommencePar = TextBoxCommencePar.Text
    ' Nom du fichier ou du répertoire
    RenseignerZoneCommSQL.NomFichierRepertoire = Trim$(TextBoxNomFichier.Text)
    
    ' 2ème page du formulaire : options
    
    ' Encodage du fichier SQL
    RenseignerZoneCommSQL.Encodage = ConvertirEncodage(ComboEncodage.Text)
    ' Séparateur de fin de ligne
    RenseignerZoneCommSQL.SeparateurLigne = ConvertirSeparateurLigne(ComboFinLigne.Text)
    ' Suppression des espaces inutiles
    RenseignerZoneCommSQL.SupprimerEspacesInutilesDroite = CheckBoxRTrim.Value
    RenseignerZoneCommSQL.SupprimerEspacesInutilesGauche = CheckBoxLTrim.Value
    ' Copier dans le presse-papiers
    RenseignerZoneCommSQL.EcrireContenu = ConvertirEcritureFlux(ComboBoxSortie.Text)
    ' Générer un compte-rendu
    RenseignerZoneCommSQL.GenererCompteRendu = CheckBoxGenererCR.Value

End Function

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : NomRepertoireFichier
' Rôle      : Récupère le nom du répertoire / du fichier à afficher dans le champ de saisie du fichier / répertoire
' Résultat  : Nom à afficher dans la TextBox "Fichier / Répertoire"
'-------------------------------------------------------------------------------------------------------------------------
' Détermine le nom du répertoire / fichier qui doit être affiché
Private Function NomRepertoireFichier(NomTable As String, CommencePar As String, sNomRepertoireFichier As String, extension As String) As String

    If CommencePar <> "" Then
        If sNomRepertoireFichier = "" Then
            NomRepertoireFichier = sRepertoireTravail
        Else
            NomRepertoireFichier = GetDirectory(sNomRepertoireFichier)
        End If
    Else
        If sNomRepertoireFichier = "" Then
            NomRepertoireFichier = sRepertoireTravail & IIf(NomTable <> "", NomTable & "." & extension, "")
        Else
            NomRepertoireFichier = GetDirectory(sNomRepertoireFichier) & IIf(NomTable <> "", NomTable & "." & extension, "")
        End If
    End If
    
End Function
