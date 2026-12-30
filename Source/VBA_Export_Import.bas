Attribute VB_Name = "VBA_Export_Import"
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
' |  1.03   | 20/12/2026 | Création du module de sauvegarde / restauration du code VBA                                   |
' +---------+------------+-----------------------------------------------------------------------------------------------+

Option Explicit

' +----------------------------------------------------------------------------------------------------------------------+
' | Prérequis pour l'exécution de ces macros :                                                                           |
' | L'accès aux modèles d'objet des projets VBA doit être approuvé.                                                      |
' | 1. Sélectionne : Fichier > Options.                                                                                  |
' | 2. Ouvre Centre de gestion de la confidentialité.                                                                    |
' | 3. Sélectionne "Paramètres du Centre de gestion de la confidentialité."                                              |
' | 4. Ouvre Paramètres des macros.                                                                                      |
' | 5. Coche la case : Accès approuvé au modèle d 'objet du projet VBA                                                   |
' +----------------------------------------------------------------------------------------------------------------------+

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ExporterProjetVBA
' Rôle      : Exporter tous les modules, classes dans un dossier
' Résultat  : Sauvegarde du projet VBA dans un dossier local
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ExporterProjetVBA()

    ' Classeur de travail
    Dim wbClasseur As Workbook
    ' Composants du classeur
    Dim oComposants As Object, oComposant As Object
    Dim sNomComposant As String, lNbComposants As Long
    ' Répertoire de travail
    Dim sDossier As String, sFichier As String, sExtension As String

    On Error GoTo GestionErreur

    ' Définir le classeur de travail
    Set wbClasseur = ActiveWorkbook
    If wbClasseur Is Nothing Then
        Err.Raise 5, , "Aucun classeur actif."
    End If
    If Len(wbClasseur.path) = 0 Then
        Err.Raise 5, , "Le classeur doit être enregistré."
    End If

    ' Accéder aux composants VBA
    ' Modifier l'option
    Set oComposants = wbClasseur.VBProject.VBComponents
    
    ' Créer le dossier des sauvegardes
    sDossier = ConvertirUrlOneDrive(wbClasseur.path) & "\Gérer Tables\"
    If Dir$(sDossier, vbDirectory) = "" Then
        MkDir sDossier
    End If
    
    ' Parcourir tous les composants
    For Each oComposant In oComposants
        sNomComposant = oComposant.Name
        Select Case oComposant.Type
            Case 1
                sExtension = ".bas"
            Case 2
                sExtension = ".cls"
            Case 3
                sExtension = ".frm"
            Case 100 ' ThisWorkbook et feuilles
                sExtension = ".cls"
            Case Else
                sExtension = ""
        End Select
        If Len(sExtension) > 0 Then
            sFichier = sDossier & "\" & sNomComposant & sExtension
            oComposant.Export sFichier
            lNbComposants = lNbComposants + 1
        End If
    Next oComposant

    MsgBox lNbComposants & " composants exportés." & vbCrLf & sDossier, vbInformation

    Exit Sub

GestionErreur:

    MsgBox "Erreur : " & Err.Number & vbCrLf & Err.Description & vbCrLf & vbCrLf & "Composant : " & sNomComposant & vbCrLf & "Fichier : " & sFichier, vbCritical

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ImporterClassesEtModulesVBA
' Rôle      : Importer tous les modules, classes dans le classeur actif
' Résultat  : Restauration d'un projet VBA sauvegardé dans un dossier local
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ImporterClassesEtModulesVBA()

    ' Classeur de travail
    Dim wbClasseur As Workbook, vbProjet As Object
    ' Composants VBA
    Dim oComposant As Object, sNomComposant As String
    Dim lNbComposants As Long, lNbComposIgnores As Long
    ' Répertoire de travail
    Dim sDossier As String, sFichier As String, vExtension As Variant, vExtensions As Variant
    Dim dlg As FileDialog
    
    On Error GoTo GestionErreur

    ' Classeur de destination
    Set wbClasseur = ActiveWorkbook
    ' Selection du dossier
    Set dlg = Application.FileDialog(msoFileDialogFolderPicker)
    With dlg
        .Title = "Selectionner le dossier des composants VBA"
        .AllowMultiSelect = False
        If .Show <> -1 Then Exit Sub
        sDossier = .SelectedItems(1)
    End With
    If sDossier = "" Then Exit Sub

    ' Acces au projet VBA
    Set vbProjet = wbClasseur.VBProject
    ' Extensions a importer
    vExtensions = Array("cls", "bas", "frm")

    ' Parcours des extensions
    For Each vExtension In vExtensions
        sFichier = Dir$(sDossier & "\*." & vExtension)
        Do While Len(sFichier) > 0

            ' Nom du composant sans extension
            sNomComposant = Left$(sFichier, Len(sFichier) - 4)
            ' Verification de l'existence du composant
            Set oComposant = Nothing
            On Error Resume Next
            Set oComposant = vbProjet.VBComponents(sNomComposant)
            On Error GoTo GestionErreur
            If oComposant Is Nothing Then
                ' Importation
                vbProjet.VBComponents.Import sDossier & "\" & sFichier
                lNbComposants = lNbComposants + 1
            Else
                ' Ne jamais supprimer un module de document
                If oComposant.Type <> 100 And sNomComposant <> "VBA_Export_Import" Then
                    vbProjet.VBComponents.Remove oComposant
                    vbProjet.VBComponents.Import sDossier & "\" & sFichier
                    lNbComposants = lNbComposants + 1
                Else
                    lNbComposIgnores = lNbComposIgnores + 1
                End If
            End If
            sFichier = Dir$()
        Loop
    Next vExtension

    MsgBox lNbComposants & " composants importés." & vbCrLf & lNbComposIgnores & " composants ignorés.", vbInformation

    Exit Sub

GestionErreur:

    MsgBox "Erreur " & Err.Number & vbCrLf & Err.Description & vbCrLf & "Fichier : " & sFichier, vbCritical

End Sub

Private Function ConvertirUrlOneDrive(Chemin As String) As String

    Dim sListeDossiers() As String, iNbDossiers As Integer, lPosDoc As Long, sRepertoire As String
    
    ' Si le chemin du fichier commence par http
    If StrComp(Left$(Chemin, 4), "http") = 0 Then
        Select Case True
        ' Espace personnel sur SharePoint (i.e. OneDrive Commercial)
        Case Chemin Like "https://*-my.sharepoint.com/personal/*"
            ' Recherche la chaîne "/Documents/documents" afin d'obtenir le début de l'arborescence dans le dossier des documents
            lPosDoc = InStr(1, Chemin, "/Documents/Documents/") + Len("/Documents")
            ' Le répertoire local est récupéré à partir du 2ème /Documents
            sRepertoire = Mid$(Chemin, lPosDoc, Len(Chemin) - lPosDoc + 1)
            ConvertirUrlOneDrive = Environ("OneDriveCommercial") & Replace$(sRepertoire, "/", "\")
        Case Chemin Like "https://d.docs.live.net/*"
            ' Recherche la chaîne "/documents" afin d'obtenir le début de l'arborescence dans le dossier des documents
            lPosDoc = InStr(1, Chemin, "/Documents/")
            ' Le répertoire local est récupéré à partir du 2ème /Documents
            sRepertoire = Mid$(Chemin, lPosDoc, Len(Chemin) - lPosDoc + 1)
            ConvertirUrlOneDrive = Environ("OneDrive") & Replace$(sRepertoire, "/", "\")
        End Select
    Else
        ConvertirUrlOneDrive = Chemin
    End If
    
End Function
