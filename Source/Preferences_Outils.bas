Attribute VB_Name = "Preferences_Outils"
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
' Gestion des fonctionnalités pour la feuille des préférences
'-------------------------------------------------------------------------------------------------------------------------

' +--------------------------------+-------------------------------------------------------------------------------------+
' | Fonction / Procédure           | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | ChoisirRepertoireTravail       | Choisir le répertoire dans une boite de dialogue et renseigner les préférences      |
' | BoutonChoisirCouleur           | Macro déclenchée par le bouton de choix d'une couleur de surlignage                 |
' +--------------------------------+-------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ChoisirRepertoireTravail
' Rôle      : Macro déclenchée par le bouton de sélection d'un répertoire de travail dans l'onglet "Préférences"
' Résultat  : Modification du répertoire de travail
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ChoisirRepertoireTravail()

    ' Objet AdoDB pour afficher une fenêtre de saisie
    Dim oRepertoire As New ADODB, sRepertoire As String
    Dim Preferences As New Preferences
    
    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    Call InitialiserTraitement
    
    ' Récupérer les préférences renseignées par l'utilisateur
    With Preferences
        .NomClasseur = ActiveWorkbook.Name
        sRepertoire = .RepertoireTravail
    End With
    
    ' Ouvrir la boite de dialogue de sélection d'un répertoire
    With oRepertoire
        If RepertoireExiste(sRepertoire) And sRepertoire <> "" Then
            .NomInitialFichier = sRepertoire & "\"
        Else
            .NomInitialFichier = Environ("OneDrive") & "\Documents\"
        End If
        .TitreBoiteDeDialogue = "Sélectionner le répertoire"
        .SelectionnerRepertoire
        sRepertoire = .Repertoire
    End With
    
    ' Si le répertoire est renseigné alors on modifie les préférences
    If sRepertoire <> "" Then
        With Preferences
            .RepertoireTravail = sRepertoire & "\"
            .AutoFit
        End With
    End If
    
    Call TerminerTraitement
    Set oRepertoire = Nothing
    Set Preferences = Nothing
    
    Exit Sub
    
    ' Gestion des erreurs
Dysfonctionnement:
    
    MsgBox "Un grain de sable s'est glissé dans la mécanique bien huilée de MAJ du répertoire de travail." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
        "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description, vbCritical
    Formulaire.AfficherTexteComplet
    
    Call TerminerTraitement
    
    Set oRepertoire = Nothing
    Set Preferences = Nothing
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : BoutonChoisirCouleur
' Rôle      : Macro déclenchée par le bouton de choix d'une couleur de surlignage
' Résultat  : Modification de la couleur de surlignage
'-------------------------------------------------------------------------------------------------------------------------
Public Sub BoutonChoisirCouleur()

    Dim Couleur As Long
    Dim Preferences As New Preferences

    ' Afficher la palette et récupérer le numéro de la couleur choisie
    Couleur = ChoisirCouleur()
    If Couleur <> -1 Then
    ' Récupérer les préférences renseignées par l'utilisateur
        With Preferences
            .NomClasseur = ActiveWorkbook.Name
            .CouleurSurlignageComparaison = Couleur
        End With
    End If
    Set Preferences = Nothing
    
End Sub
