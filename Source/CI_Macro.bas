Attribute VB_Name = "CI_Macro"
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
' |  1.04   | 24/12/2026 | Vérifier que le contrat d'interface existe dans le classeur de travail                        |
' |         |            | Vérifie si une colonne de la clé primaire est Null                                            |
' |         |            | Ajout des fonctions : ClasseurAvecContratInterface et ClePrimaireEstNulle                     |
' |         |            | Séparation de la gestion des filtres et de la protection                                      |
' +---------+------------+-----------------------------------------------------------------------------------------------+

'-------------------------------------------------------------------------------------------------------------------------
' Macro : macros communes à la gestion des fichiers CSV et des tables SQL
'-------------------------------------------------------------------------------------------------------------------------

' +--------------------------------+-------------------------------------------------------------------------------------+
' | Fonction / Procédure           | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | AjouterLigneContratInterface   | Ajouter une ou plusieurs nouvelles lignes dans le contrat d'interface               |
' | SupprimerLigneContratInterface | Supprimer une ou plusieurs lignes dans le contrat d'interface                       |
' | ReactualiserTables             | Créer les nouvelles tables dans de nouvelles feuilles                               |
' | ReactualiseListeTables         | Dans le contrat d'interface, réactualise la liste des tables disponibles lors de    |
' |                                | l'ajout / suppression de lignes (point d'entrée pour les boutons)                   |
' | CreerActualiserTables          | Dans le contrat d'interface, réactualise la liste des tables disponibles lors de    |
' |                                | l'ajout / suppression de lignes (sous module)                                       |
' | CreerBouton                    | Créer les boutons en haut de la feuille qui contient une table                      |
' | ValeursListeFormat             | Retourne la liste des formats pour la liste déroulante d'un type de données         |
' | ClasseurAvecContratInterface   | Vérifie que le classeur possède un contrat d'interface                              |
' | ClePrimaireEstNulle            | Vérifie qu'une colonne de la clé primaire n'est pas null                            |
' +----------------------------------------------------------------------------------------------------------------------+

' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -459   | Le contrat d'interface n'existe pas dans le classeur.                                                       |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

' Désactiver la gestion événementielle de la feuille "Contrat Interface" avec un booléne (EnableEvents ne fonctionne pas correctement, lors de la suppression de lignes dans le tableau structuré, toutes les cellules supprimées déclenchent une modification de feuille)
Global DesactiverEvenement As Boolean

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ClasseurAvecContratInterface
' Rôle      : Vérifie que le classeur possède un contrat d'interface
' Résultat  : Retourne Vrai si le classeur a un contrat d'interface (feuille et tableau structuré) sinon Faux
'-------------------------------------------------------------------------------------------------------------------------
Public Function ClasseurAvecContratInterface(Classeur As Workbook) As Boolean

    Dim wsFeuille As Worksheet, ObjTableauStructure As ListObject
  
    ' Vérifie que la feuille qui contient le contrat d'interface existe
    If EstFeuilleExistante(Classeur, TS_CTR_INTERFACE_NOM_FEUILLE) Then
        Set wsFeuille = Classeur.Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE)
        ' Parcourt toutes les listes d'objets
        For Each ObjTableauStructure In wsFeuille.ListObjects
            If StrComp(ObjTableauStructure.Name, TS_CTR_INTERFACE_NOM) = 0 Then
                ClasseurAvecContratInterface = True
                Exit For
            End If
        Next ObjTableauStructure
    End If
        
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ClePrimaireEstNulle
' Rôle      : Vérifie qu'une colonne de la clé primaire n'est pas null
' Résultat  : Retourne Vrai si la valeur d'une colonne de la clé primaire est Null
'-------------------------------------------------------------------------------------------------------------------------
Public Function ClePrimaireEstNulle(ByVal Valeur As Variant) As Boolean

    If IsNull(Valeur) Or IsEmpty(Valeur) Then
        ClePrimaireEstNulle = True
        Exit Function
    End If

    Select Case VarType(Valeur)
        Case vbString
            ClePrimaireEstNulle = (Len(Trim$(Valeur)) = 0) Or (StrComp(Trim$(Valeur), "Null", vbTextCompare) = 0)
    End Select

End Function

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : AjouterLigneContratInterface
' Rôle      : Insérer une nouvelle ligne dans le contrat d'interface
' Résultat  : Une ligne est ajoutée après la cellule sélectionnée
'-------------------------------------------------------------------------------------------------------------------------
Public Sub AjouterLigneContratInterface()

    ' Tableau structuré avec le contrat d'interface
    Dim tsContratInterface As New TS_Tableau
    ' Ligne après laquelle ajouter une nouvelle ligne
    Dim lLigne As Long, aListeLignes() As Variant, IcLig As Long, lLignePrec As Long, lLigneRef As Long, xlRow As TS_Ligne, lLigneEnteteTabStruct As Long
    ' Protection de la feuille
    Dim ProtectionCI As New ProtectionState
    ' Liste des tables
    Dim tsListeTables As New TS_Tableau
    ' Filtres sauvegardés afin de les restaurer en fin de traitement ou si une erreur se produit
    Dim bFiltresSauvegardes As Boolean, bFeuilleDeprotegee As Boolean
    
    bFiltresSauvegardes = False
    bFeuilleDeprotegee = False
    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    Call InitialiserTraitement
    DesactiverEvenement = True
    
    ' Vérifie que le classeur contient un onglet avec le contrat d'interface
    If Not ClasseurAvecContratInterface(ActiveWorkbook) Then
        Err.Raise -459, "CI_Macro.AjouterLigneContratInterface", "Le contrat d'interface n'existe pas dans le classeur """ & ActiveWorkbook.Name & """."
    End If
    
    ' Déprotéger la feuille afin de pouvoir insérer une ligne
    With ProtectionCI
        .LoadFromWorksheet Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE)
        .UnprotectWorksheet Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End With
    bFeuilleDeprotegee = True
    
    ' Créer un objet Tableau structuré qui va pointer sur le contrat d'interface
    With tsContratInterface
        .Init TS_CTR_INTERFACE_NOM, TS_CTR_INTERFACE_NOM_TABLE, ActiveWorkbook, TS_CTR_INTERFACE_NOM_FEUILLE
        ' Sauvegarder les filtres, puis les supprimer. Si des filtres sont appliqués alors les mauvaises cellules seront modifiées
        .SauvegarderFiltres
        .EffacerFiltres
    End With

   ' Effacer le filtre de la liste des tables
    With tsListeTables
        .Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, ActiveWorkbook, TS_CTR_INTERFACE_NOM_FEUILLE
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    bFiltresSauvegardes = True

    ' Récupère la liste des lignes sélectionnées après l'en-tête
    lLigneEnteteTabStruct = tsContratInterface.HeaderRowRange
    aListeLignes() = ListeLignesSelectionnees(lLigneEnteteTabStruct - 1)
    
    ' Traiter toutes les lignes sélectionnées du numéro le plus grand vers le plus petit (si on insère une ligne après la plus petite alors on décale les numéros suivants, et la lite  devient inexacte)
    For IcLig = UBound(aListeLignes) To LBound(aListeLignes) Step -1
        lLigne = aListeLignes(IcLig) - lLigneEnteteTabStruct + 1
        ' Si plusieurs lignes contigues sont sélectionnées alors on insère après la dernière ligne du groupe
        If lLigne = lLignePrec - 1 Then
            lLignePrec = lLigne
            ' Ajouter une ligne dans le tableau structuré
            Set xlRow = tsContratInterface.AjouterLigne(lLigneRef)
        Else
            ' Ajouter une ligne dans le tableau structuré
            Set xlRow = tsContratInterface.AjouterLigne(lLigne)
            lLigneRef = lLigne
            lLignePrec = lLigne
        End If
        ' Mise en forme de toutes les cellules de la ligne ajoutée
        Call MiseEnFormeCelluleCI(xlRow.ColumnByName(TS_CTR_INTERFACE_NOM_TABLE), xlLeft, xlCenter, "", "General")
        Call MiseEnFormeCelluleCI(xlRow.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT), xlLeft, xlCenter, "", "General")
        Call MiseEnFormeCelluleCI(xlRow.ColumnByName(TS_CTR_INTERFACE_TYPE_DONNEES), xlLeft, xlCenter, "=TypeDonnees", "@")
        Call MiseEnFormeCelluleCI(xlRow.ColumnByName(TS_CTR_INTERFACE_LONGUEUR), xlRight, xlCenter, "", "0")
        Call MiseEnFormeCelluleCI(xlRow.ColumnByName(TS_CTR_INTERFACE_CLE_PRIMAIRE), xlCenter, xlCenter, "=Choix", "General")
        Call MiseEnFormeCelluleCI(xlRow.ColumnByName(TS_CTR_INTERFACE_NULL), xlCenter, xlCenter, "=Choix", "General")
        Call MiseEnFormeCelluleCI(xlRow.ColumnByName(TS_CTR_INTERFACE_FORMAT), xlLeft, xlCenter, "", "General")
        Call MiseEnFormeCelluleCI(xlRow.ColumnByName(TS_CTR_INTERFACE_TABLE_REFERENCEE), xlLeft, xlCenter, "=ListeTables", "General")
        Call MiseEnFormeCelluleCI(xlRow.ColumnByName(TS_CTR_INTERFACE_CLE_ETRANGERE), xlLeft, xlCenter, "", "General")
    Next IcLig
    
    ' Positionner le curseur sur la dernière ligne ajoutée
    tsContratInterface.LigneParPosition(lLigne).Range(1, 1).Select
    
    ' Restaurer les filtres
    tsContratInterface.RestaurerFiltres
    tsListeTables.RestaurerFiltres
    
    ' Protéger de nouveau la feuille
    ProtectionCI.ApplyToWorksheet Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    
    Call TerminerTraitement
    Set tsContratInterface = Nothing
    Set ProtectionCI = Nothing
    DesactiverEvenement = False
    
    Exit Sub
    
Dysfonctionnement:
    
    MsgBox "Un grain de sable s'est glissé dans la mécanique bien huilée d'ajout de nouvelles lignes." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
           "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description, vbCritical, "Ajouter une nouvelle ligne"

    ' Désactiver l'interception des erreurs afin d'éviter une boucle infinie, le traitement doit se poursuivre jusqu'à sa fin
    On Error Resume Next
    
    If bFiltresSauvegardes Then
        ' Restaurer les filtres
        tsContratInterface.RestaurerFiltres
        tsListeTables.RestaurerFiltres
    End If
    If bFeuilleDeprotegee Then
        ' Protéger la feuille
        ProtectionCI.ApplyToWorksheet Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End If
    
    Call TerminerTraitement
    
    Set ProtectionCI = Nothing
    Set tsContratInterface = Nothing
    DesactiverEvenement = False
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : MiseEnFormeCelluleCI
' Rôle      : Mettre en forme une cellule du contrat d'interface
' Résultat  : La cellule est formattée par défaut
'-------------------------------------------------------------------------------------------------------------------------
Private Sub MiseEnFormeCelluleCI(Cellule As Range, AlignementHorizontal As Long, AlignementVertical As Long, ListeDeroulante As String, FormatLocal As String)
    
    With Cellule
        ' Format de la cellule
        .NumberFormat = FormatLocal
        ' Verrouillage de la cellule
        .Locked = False
        ' formule masquée avec une feuille de calcul protégée
        .FormulaHidden = False
        ' Alignement du texte
        .HorizontalAlignment = AlignementHorizontal
        .VerticalAlignment = AlignementVertical
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
        ' Police de caractères
        With .Font
            .Name = "Calibri"
            .FontStyle = "Normal"
            .Size = 11
            .Strikethrough = False
            .Superscript = False
            .Subscript = False
            .OutlineFont = False
            .Shadow = False
            .Underline = xlUnderlineStyleNone
            .ThemeColor = xlThemeColorLight1
            .TintAndShade = 0
            .ThemeFont = xlThemeFontMinor
        End With
        ' Liste déroulante si demandé
        If ListeDeroulante <> "" Then
            With .Validation
                .Delete
                .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=ListeDeroulante
                .IgnoreBlank = True
                .InCellDropdown = True
                .InputTitle = ""
                .ErrorTitle = ""
                .InputMessage = ""
                .ErrorMessage = ""
                .ShowInput = True
                .ShowError = True
            End With
        End If
    End With
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : SupprimerLigneContratInterface
' Rôle      : Supprimer une ligne dans le contrat d'interface
' Résultat  : La ligne sélectionnée est supprimée
'-------------------------------------------------------------------------------------------------------------------------
Public Sub SupprimerLigneContratInterface()

    ' Tableau structuré avec le contrat d'interface
    Dim tsContratInterface As New TS_Tableau
    ' Ligne après laquelle ajouter une nouvelle ligne
    Dim lLigne As Long, aListeLignes() As Variant, IcLig As Long, lLigneEnteteTabStruct As Long
    ' Protection de la feuille
    Dim ProtectionCI As New ProtectionState
    ' Liste des tables
    Dim tsListeTables As New TS_Tableau
    ' Filtres sauvegardés afin de les restaurer en fin de traitement ou si une erreur se produit
    Dim bFiltresSauvegardes As Boolean, bFeuilleDeprotegee As Boolean
    
    bFiltresSauvegardes = False
    bFeuilleDeprotegee = False
    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    Call InitialiserTraitement
    DesactiverEvenement = True
    
    ' Vérifie que le classeur contient un onglet avec le contrat d'interface
    If Not ClasseurAvecContratInterface(ActiveWorkbook) Then
        Err.Raise -459, "CI_Macro.SupprimerLigneContratInterface", "Le contrat d'interface n'existe pas dans le classeur """ & ActiveWorkbook.Name & """."
    End If
    
    ' Déprotéger la feuille afin de pouvoir insérer une ligne
    With ProtectionCI
        .LoadFromWorksheet Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE)
        .UnprotectWorksheet Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End With
    bFeuilleDeprotegee = True
    
    ' Créer un objet "Contrat interface"
    With tsContratInterface
        .Init TS_CTR_INTERFACE_NOM, TS_CTR_INTERFACE_NOM_TABLE, ActiveWorkbook, TS_CTR_INTERFACE_NOM_FEUILLE
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    
   ' Effacer le filtre de la liste des tables
    With tsListeTables
        .Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, ActiveWorkbook, TS_CTR_INTERFACE_NOM_FEUILLE
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    bFiltresSauvegardes = True
    
    ' Récupère la liste des lignes sélectionnées après l'en-tête
    lLigneEnteteTabStruct = tsContratInterface.HeaderRowRange
    aListeLignes() = ListeLignesSelectionnees(lLigneEnteteTabStruct)
    
    ' Pour chaque ligne sélectionnée, la supprimer du tableau structuré (à partir de la fin du tableau vers le début afin de pas supprimer les mauvaises lignes)
    For IcLig = UBound(aListeLignes) To LBound(aListeLignes) Step -1
        lLigne = aListeLignes(IcLig) - lLigneEnteteTabStruct
        tsContratInterface.LigneParPosition(lLigne).Delete
    Next IcLig
    
    ' Si le tableau structuré du contrat d'interface est vide alors on ajoute une ligne
    If tsContratInterface.ListObject.DataBodyRange Is Nothing Then
        tsContratInterface.AjouterLigne
    End If
    ' Positionner le curseur sur la dernière ligne traitée
    If lLigne > tsContratInterface.ListObject.DataBodyRange.Rows.Count Then
        tsContratInterface.LigneParPosition(tsContratInterface.ListObject.DataBodyRange.Rows.Count).Range(1, 1).Select
    Else
        ' Si aucune ligne sélectionnée alors on se positionne sur la première ligne
        If lLigne = 0 Then lLigne = 1
        tsContratInterface.LigneParPosition(lLigne).Range(1, 1).Select
    End If
    
    Call ReactualiserTablesCles(tsContratInterface, tsListeTables)
    
    ' Ajuster la largeur des colonnes
    With tsContratInterface
        .AutoFit
        ' Restaurer les filtres
        .RestaurerFiltres
    End With
    tsListeTables.RestaurerFiltres
    
    ' Protéger de nouveau la feuille
    ProtectionCI.ApplyToWorksheet Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    
    Set tsContratInterface = Nothing
    Set ProtectionCI = Nothing
    Set tsListeTables = Nothing
    
    Call TerminerTraitement
    DesactiverEvenement = False
    
    Exit Sub
    
Dysfonctionnement:
    
    MsgBox "Un grain de sable s'est glissé dans la mécanique bien huilée de suppression de ligne." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
           "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description, vbCritical, "Supprimer une ligne"

    ' Désactiver l'interception des erreurs afin d'éviter une boucle infinie, le traitement doit se poursuivre jusqu'à sa fin
    On Error Resume Next
    
    If bFiltresSauvegardes Then
        ' Restaurer les filtres
        tsContratInterface.RestaurerFiltres
        tsListeTables.RestaurerFiltres
    End If
    If bFeuilleDeprotegee Then
        ' Protéger la feuille
        ProtectionCI.ApplyToWorksheet Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End If
    
    Call TerminerTraitement
    
    Set ProtectionCI = Nothing
    Set tsContratInterface = Nothing
    DesactiverEvenement = False
    Set tsListeTables = Nothing
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ReactualiserTables
' Rôle      : Créer un nouvel onglet pour chaque nouvelle table présente dans le contrat d'interface, et mettre à jour les tables existantes.
'             Appel de la macro depuis un bouton dans la feuille "Contrat Interface"
' Résultat  : Nouvelles tables du contrat d'interface sont créées dans des nouveaux onglets.
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ReactualiserTables()
    
    ' Horodatage du traitement
    Dim dDebutTrt As Date, dFinTrt As Date
    
    dDebutTrt = Now
    
    ' Gestion des erreurs
    On Error GoTo Dysfonctionnement
    Call InitialiserTraitement
    
    ' Afficher le formulaire de progression du traitement
    With Formulaire
        .Afficher
        ' Désactiver les saisies du formulaire et renseigner les valeurs
        ' Fonctionnalité exécutée
        With .ComboBoxExec
            .Value = FORM_EXEC_CREER_TABLES
            .Enabled = False
        End With
        ' Nom du classeur de travail
        With .ComboFic1
            .Value = ActiveWorkbook.Name
            .Enabled = False
        End With
    End With
    
    ' Appel de la macro d'actualisation et création des tables
    Call CreerActualiserTables(ActiveWorkbook)
    
    Formulaire.ActualiserTauxProgres (100)
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Fin du traitement.")
    
    dFinTrt = Now
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Durée du traitement : " & Format$(dFinTrt - dDebutTrt, "hh:mm:ss"))
    Formulaire.AfficherTexteComplet
    Call TerminerTraitement
    
    Exit Sub
    
Dysfonctionnement:
    
    MsgBox "Un grain de sable s'est glissé dans la mécanique bien huilée de création des nouvelles tables." & vbCrLf & "Source : " & Err.Source & vbCrLf & _
           "Numéro d'erreur : " & Err.Number & vbCrLf & "Description : " & Err.Description, vbCritical, "Création des nouvelles feuilles de saisie"
    
    Call TerminerTraitement

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : CreerActualiserTables
' Rôle      : Créer un nouvel onglet pour chaque nouvelle table présente dans le contrat d'interface, et mettre à jour les
'             tables existantes
' Pramètres : Classeur (workbook)
' Résultat  : Nouvelles tables du contrat d'interface sont créées dans des nouveaux onglets.
'-------------------------------------------------------------------------------------------------------------------------
Public Sub CreerActualiserTables(Classeur As Workbook)

    ' Tableau structuré qui contient le contrat d'interface
    Dim tsContratInterface As TS_Tableau, rColonne As Range, lcColonne As listColumn
    Dim xlRowTsCI As TS_Ligne, IcLig As Long, IcDernLig As Long
    Dim bColonneExiste As Boolean, bAjoutColonne As Boolean
    ' Liste des tables
    Dim tsListeTables As TS_Tableau
    ' Données du contrat d'interface
    Dim sNomTable As String, sAttribut As String, sNomOnglet As String, sLongueur As String, sClePrimaire As String, sColNullable As String
    Dim sFormat As String, sType As String, lAlignementHoriz As Long, sFormatLocal As String, bEstNull As Boolean
    Dim lNumDernColTS As Long, sNomTablePrec As String, bNouvelleTable As Boolean, Colonne As listColumn
    ' Tableau structuré de la table
    Dim tsTable As New TS_Tableau, xlRow As TS_Ligne
    Dim wsFeuille As Worksheet
    Dim lNbColTabStruct As Long, lNbColSuppr As Long
    ' Protection de la feuille "Contrat Interface"
    Dim ProtectionCI As New ProtectionState
    ' Contrat d'interface
    Dim ContratInterfaceCSV As New CSV_Contrat_Interface
    ' Suivi de l'avancement du traitement
    Dim iProgression As Integer, iProgressionPrec As Integer, bErreurTrouvee As Boolean
    Dim aNombres() As String, lLngPartieDecimale As Long
    
    ' Vérifie que le classeur contient un onglet avec le contrat d'interface
    If Not ClasseurAvecContratInterface(Classeur) Then
        Set tsContratInterface = Nothing
        Set ProtectionCI = Nothing
        Set tsTable = Nothing
        Set ContratInterfaceCSV = Nothing
        Set tsListeTables = Nothing
        Err.Raise -459, "CI_Macro.CreerActualiserTables", "Le contrat d'interface n'existe pas dans le classeur """ & Classeur.Name & """."
    End If
    
    ' Se positionner sur le tableau du contrat d'interface
    Set tsContratInterface = New TS_Tableau
    With tsContratInterface
        .Init TS_CTR_INTERFACE_NOM, TS_CTR_INTERFACE_NOM_TABLE, Classeur, TS_CTR_INTERFACE_NOM_FEUILLE
        If .IsEmpty Then
            ' Contrat d'interface vide, on arrête le traitement
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Le contrat d'interface est vide.")
            ' Protéger de nouveau la feuille
            Set tsContratInterface = Nothing
            Set ProtectionCI = Nothing
            Set tsTable = Nothing
            Set ContratInterfaceCSV = Nothing
            Set tsListeTables = Nothing
            Exit Sub
        End If
    End With
    
    ' Déprotéger la feuille afin de pouvoir insérer une ligne
    With ProtectionCI
        .LoadFromWorksheet Classeur.Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE)
        .UnprotectWorksheet Classeur.Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    End With
    
    ' Se positionner sur le tableau du contrat d'interface
    With tsContratInterface
        .SauvegarderFiltres
        .EffacerFiltres
    End With
    
    ' Effacer le filtre de la liste des tables
    Set tsListeTables = New TS_Tableau
    With tsListeTables
        .Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, Classeur, TS_CTR_INTERFACE_NOM_FEUILLE
        .SauvegarderFiltres
        .EffacerFiltres
    End With

    ' Dernière ligne du contrat d'interface
    IcDernLig = tsContratInterface.ListObject.ListRows.Count
    bErreurTrouvee = False
    ' Supprimer les lignes sans nom de table et vérifier les saisies
    For IcLig = IcDernLig To 1 Step -1
        Set xlRowTsCI = tsContratInterface.LigneParPosition(IcLig)
        ' Récupérer les informations de la table (nom, attributs)
        sNomTable = xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_NOM_TABLE).Value
        sAttribut = xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT).Value
        sType = xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_TYPE_DONNEES).Value
        sLongueur = xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).Value
        sClePrimaire = xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_CLE_PRIMAIRE).Value
        sColNullable = xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_NULL).Value
        sFormat = xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_FORMAT).Value
        If sNomTable = "" Then
            ' Si tableau vide alors on ne supprime pas la ligne
            If IcDernLig > 1 Then
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Suppression de la ligne " & IcLig & " du contrat d'interface (Nom de table non renseigné).")
                tsContratInterface.LigneParPosition(IcLig).Delete
            End If
        Else
            If sAttribut = "" Then
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Un attribut n'est pas renseigné dans la table """ & sNomTable & """.")
                bErreurTrouvee = True
            End If
            ' Longueur de l'attribut obligatoire
            Select Case sType
                Case "char", "varchar", "decimal"
                    ' La longueur est obligatoire
                    Select Case True
                        Case sLongueur = ""
                            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Longueur non renseignée pour la colonne """ & sAttribut & """ de la table """ & sNomTable & """.")
                            bErreurTrouvee = True
                        Case Not IsNumeric(sLongueur)
                            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Longueur non numérique pour la colonne """ & sAttribut & """ de la table """ & sNomTable & """.")
                            bErreurTrouvee = True
                    End Select
            End Select
            ' Le type de données est obligatoire
            If sType = "" Then
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Le type de données est obligatoire pour l'attribut """ & sAttribut & """ de la table """ & sNomTable & """.")
                bErreurTrouvee = True
            End If
            ' La colonne "clé primaire" doit contenir les valeurs oui ou non
            If StrComp(sClePrimaire, FORM_CHOIX_OUI) <> 0 And StrComp(sClePrimaire, FORM_CHOIX_NON) <> 0 Then
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " La clé primaire doit être définie pour l'attribut """ & sAttribut & """ de la table """ & sNomTable & """.")
                bErreurTrouvee = True
            End If
            ' La colonne "Nullable" doit contenir les valeurs oui ou non
            If StrComp(sColNullable, FORM_CHOIX_OUI) <> 0 And StrComp(sColNullable, FORM_CHOIX_NON) <> 0 Then
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " La valeur Null doit être définie pour l'attribut """ & sAttribut & """ de la table """ & sNomTable & """.")
                bErreurTrouvee = True
            End If
        End If
    Next IcLig
    
    ' Si aucune erreur n'a été trouvée alors on poursuit le traitement
    If Not bErreurTrouvee Then
    
        ' Initialiser les variables de rupture
        sNomTablePrec = ""
        bNouvelleTable = False
        
        ' Parcourir toutes les tables et tous les attributs présents dans le contrat d'interface
        For IcLig = 1 To IcDernLig
        
            ' Réactualiser le formulaire de progression du traitement
            iProgression = CInt(IcLig / IcDernLig * 100)
            If iProgression <> iProgressionPrec Then
                iProgressionPrec = iProgression
                Formulaire.ActualiserTauxProgres (iProgression)
            End If
        
            Set xlRowTsCI = tsContratInterface.LigneParPosition(IcLig)
            
            ' Récupérer les informations de la table (nom, attributs)
            sNomTable = Trim$(xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_NOM_TABLE).Value)
            ' Limite d'Excel, les noms des feuilles ne doivent pas avoir plus de 31 caractères
            sNomOnglet = Left$(sNomTable, 31)
            sAttribut = Trim$(xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT).Value)
            sType = Trim$(xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_TYPE_DONNEES).Value)
            sLongueur = Trim$(xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).Value)
            sFormat = Trim$(xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_FORMAT).Value)
            bEstNull = IIf(StrComp(Trim$(xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_NULL).Value), FORM_CHOIX_OUI) = 0, True, False)
                
            ' Rupture sur le nom de la table ? Si oui alors il s'agit d'une table pas encore taitée
            If StrComp(sNomTable, sNomTablePrec) <> 0 Then
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Traitement de la table " & sNomTable & ".")
                ' Si une nouvelle table a été ajoutée alors on crée un tableau structuré avec le nom de la table
                If bNouvelleTable Then
                    ' Créer le tableau structuré
                    Call CreerTS(wsFeuille, CI_NUMERO_LIGNE_NOM_COLONNE, lNumDernColTS, sNomTablePrec)
                End If
                sNomTablePrec = sNomTable
                lNumDernColTS = 0
                ' Existe-t-il un onglet avec le nom de la table ?
                If Not EstFeuilleExistante(Classeur, sNomOnglet) Then
                    ' C'est une nouvelle table dans le classeur : ajout d'un nouvel onglet au classeur
                    bNouvelleTable = True
                    ' Création d'un nouvel onglet avant le premier
                    Set wsFeuille = Classeur.Worksheets.Add(Before:=Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE))
                    wsFeuille.Name = sNomOnglet
                    ' Remplir la ligne d'en-tête de l'onglet
                    wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_LIB_TABLE).Value = CI_LIBELLE_NOM_TABLE
                    wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_TABLE, CI_NUMERO_COLONNE_NOM_TABLE).Value = sNomTable
                    
                    ' Ajout du bouton qui ouvre le formulaire
                    Call CreerBouton(wsFeuille, "AfficherFormulaire", "Gérer les tables", 50, 0, 100, 15)
                    
                    ' Ajout du bouton Importer un fichier CSV
                    Call CreerBouton(wsFeuille, "ImporterFichierCSV", "Importer CSV", 170, 0, 100, 15)
                    
                    ' Ajout du bouton Exporter vers un fichier CSV
                    Call CreerBouton(wsFeuille, "ExporterFichierCSV", "Exporter CSV", 290, 0, 100, 15)
                    
                    ' Ajout du bouton Exporter vers une requête SQL
                    Call CreerBouton(wsFeuille, "ExporterRequeteSql", "Exporter SQL", 410, 0, 100, 15)
                    bAjoutColonne = True
                Else
                    ' Table déjà existante dans le classeur, on pointe dessus afin d'ajouter de nouvelles colonnes si nécessaire
                    bNouvelleTable = False
                    ' Pointer su le tableau structuré qui contient la table
                    tsTable.Init sNomTable, TS_CTR_INTERFACE_NOM_TABLE, Classeur
                    ' Récupérer le nom de la feuille qui contient la table
                    Set wsFeuille = tsTable.ListObject.Range.Worksheet
                    ' Charger le contrat d'interface de la table afin de vérifier l'existence des colonnes présentes dans le tableau structuré
                    With ContratInterfaceCSV
                        .Classeur = Classeur
                        .NomTableauStructureCI = TS_CTR_INTERFACE_NOM
                        .NomTable = sNomTable
                    End With
                    ' Pour chaque colonne du tableau structuré, on vérifie que le nom de la colonne est présent dans le contrat d'interface afin de supprimer la colonne si elle est absente
                    lNbColTabStruct = tsTable.ListObject.ListColumns.Count
                    lNbColSuppr = 0
                    For Each lcColonne In tsTable.ListObject.ListColumns
                        If Not ContratInterfaceCSV.NomColonneExiste(lcColonne.Name) Then
                            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " -> Suppression de la colonne " & lcColonne.Name & ".")
                            lcColonne.Delete
                            lNbColSuppr = lNbColSuppr + 1
                        End If
                    Next lcColonne
                    ' Si toutes les colonnes ont été supprimées alors le tableau structuré n'existe plus, il doit être créé de nouveau
                    If lNbColSuppr = lNbColTabStruct Then
                        bNouvelleTable = True
                        bAjoutColonne = True
                        lNumDernColTS = 0
                    End If
                    tsTable.AutoFit
                End If
            End If
            
            ' Incrémente le numéro de la colonne à créer
            lNumDernColTS = lNumDernColTS + 1
            
            ' Si c'est une table déjà présente alors on vérifie si une colonne a été ajoutée
            If Not bNouvelleTable Then
                ' Le nom de la colonne du contrat d'interface est déjà présent dans le tableau structuré ?
                bColonneExiste = False
                For Each lcColonne In tsTable.ListObject.ListColumns
                    If StrComp(lcColonne.Name, sAttribut) = 0 Then
                        bColonneExiste = True
                        Exit For
                    End If
                Next lcColonne
                ' Si le nom de la colonne n'a pas été trouvée alors on ajoute une nouvelle colonne dans le tableau structuré
                If Not bColonneExiste Then
                    tsTable.AjouterColonne sAttribut, lNumDernColTS
                    bAjoutColonne = True
                Else
                    bAjoutColonne = False
                End If
            End If
            
            ' Création des colonnes dans la table
            If bAjoutColonne Then
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " -> Ajout de la colonne " & sAttribut & ".")
                Select Case sType
                    Case "char", "varchar", "text", "boolean"
                        lAlignementHoriz = xlLeft
                        sFormatLocal = "@"
                    Case "smallint", "integer", "bigint"
                        lAlignementHoriz = xlRight
                        sFormatLocal = "0"
                    Case "real", "double"
                        lAlignementHoriz = xlRight
                        sFormatLocal = "# ##0,00"
                    Case "decimal", "numeric"
                        lAlignementHoriz = xlRight
                        sLongueur = Replace$(sLongueur, ".", ",")
                        aNombres = Split(sLongueur, ",")
                        If UBound(aNombres) = 1 Then
                            lLngPartieDecimale = CLng(aNombres(1))
                        Else
                            lLngPartieDecimale = 0
                        End If
                        sFormatLocal = "# ##0" & IIf(lLngPartieDecimale > 0, "," & Application.WorksheetFunction.Rept("0", lLngPartieDecimale), "")
                    Case "date"
                        lAlignementHoriz = xlRight
                        sFormatLocal = "jj/mm/aaaa"
                    Case "time"
                        lAlignementHoriz = xlRight
                        sFormatLocal = "hh:mm:ss"
                    Case "timestamp"
                        lAlignementHoriz = xlRight
                        sFormatLocal = "jj/mm/aaaa hh:mm:ss,000"
                End Select
                With wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_COLONNE, lNumDernColTS)
                    .Value = sAttribut
                    .HorizontalAlignment = xlCenter
                    .VerticalAlignment = xlCenter
                End With
                If bNouvelleTable Then
                    ' Aligner la future première ligne du tableau structué
                    With wsFeuille.Cells(CI_NUMERO_LIGNE_NOM_COLONNE + 1, lNumDernColTS)
                        .HorizontalAlignment = lAlignementHoriz
                        .VerticalAlignment = xlTop
                        .NumberFormatLocal = sFormatLocal
                    End With
                Else
                    ' Aligner toute la colonne si la colonne est ajoutée dans une table déjà créée
                    With tsTable.Colonne(sAttribut).listColumn.DataBodyRange
                        .HorizontalAlignment = lAlignementHoriz
                        .VerticalAlignment = xlTop
                        .NumberFormatLocal = sFormatLocal
                    End With
                End If
                tsTable.AutoFit
            End If
        Next IcLig
        
        ' Si une nouvelle table a été ajoutée alors on crée un tableau structuré avec le nom de la table
        If bNouvelleTable Then
            ' Créer le tableau structuré
            Call CreerTS(wsFeuille, CI_NUMERO_LIGNE_NOM_COLONNE, lNumDernColTS, sNomTable)
            Range(sNomTable & "[#All]").Columns.AutoFit
        End If
    End If
    
    Call ReactualiseListeTables(Classeur)
    
    ' Restaurer les filtres
    tsContratInterface.RestaurerFiltres
    tsListeTables.RestaurerFiltres
    
    ' Protéger de nouveau la feuille
    ProtectionCI.ApplyToWorksheet Classeur.Worksheets(TS_CTR_INTERFACE_NOM_FEUILLE), MOT_DE_PASSE_FEUILLE_PROTEGEE
    
    Set tsContratInterface = Nothing
    Set ProtectionCI = Nothing
    Set tsTable = Nothing
    Set ContratInterfaceCSV = Nothing
    Set tsListeTables = Nothing
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ReactualiseListeTables
' Rôle      : Réactualise la liste déroulante des noms de table
' Résultat  : Nouvelles tables du contrat d'interface sont créées dans des nouveaux onglets
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ReactualiseListeTables(Classeur As Workbook)

    ' Tableau structuré qui contient le contrat d'interface
    Dim tsContratInterface As TS_Tableau, xlRowTsCI As New TS_Ligne, IcLig As Long, IcDernLig As Long
    ' Tableau structuré avec la liste des tables
    Dim tsListeTables As TS_Tableau, sNomTable As String, xlRowTable As TS_Ligne, xlRow As TS_Ligne
    ' Sauvegarde de la liste des tables, alias, schémas
    Dim dListeTable As New Dictionary, vNomTable As Variant, IcLstTab As Long, ContenuListeTables As TS_Liste_tables
    
    ' Se positionner sur le tableau du contrat d'interface
    Set tsContratInterface = New TS_Tableau
    tsContratInterface.Init TS_CTR_INTERFACE_NOM, TS_CTR_INTERFACE_NOM_TABLE, Classeur, TS_CTR_INTERFACE_NOM_FEUILLE
    
    Set tsListeTables = New TS_Tableau
    tsListeTables.Init TS_LISTE_TABLES_NOM, TS_LISTE_TABLES_NOM_TABLE, Classeur, TS_CTR_INTERFACE_NOM_FEUILLE
    
    ' Dernière ligne du contrat d'interface
    IcDernLig = tsContratInterface.ListObject.ListRows.Count
    
    ' Parcourir toutes les tables et tous les attributs présents dans le contrat d'interface
    For IcLig = 1 To IcDernLig
        Set xlRowTsCI = tsContratInterface.LigneParPosition(IcLig)
        ' Récupérer les informations de la table (nom, attributs)
        sNomTable = xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_NOM_TABLE).Value
        If (Not dListeTable.Exists(sNomTable)) And Trim$(sNomTable) <> "" Then
            ' Pointer sur la ligne qui contient le nom de la table
            Set xlRow = tsListeTables.LigneParIndex(sNomTable)
            Set ContenuListeTables = New TS_Liste_tables
            ' Si le nom de la table a été trouvé
            If Not tsListeTables.LigneNonTrouvee Then
                ContenuListeTables.Schema = xlRow.ColumnByName(TS_LISTE_TABLES_SCHEMA).Value
                ContenuListeTables.Alias = xlRow.ColumnByName(TS_LISTE_TABLES_ALIAS).Value
            End If
            dListeTable.Add sNomTable, ContenuListeTables
            Set ContenuListeTables = Nothing
        End If
    Next IcLig
    
    ' Effacer le contenu de la liste des tables
    tsListeTables.Delete
    
    For Each vNomTable In dListeTable.Keys
        Set xlRowTable = tsListeTables.AjouterLigne
        xlRowTable.ColumnByName(TS_LISTE_TABLES_NOM_TABLE).Value = vNomTable
        If dListeTable.Exists(vNomTable) Then
            Set ContenuListeTables = dListeTable(vNomTable)
            xlRowTable.ColumnByName(TS_LISTE_TABLES_ALIAS).Value = ContenuListeTables.Alias
            xlRowTable.ColumnByName(TS_LISTE_TABLES_SCHEMA).Value = ContenuListeTables.Schema
        End If
    Next vNomTable

    ' Vérifier que toutes les tables renseignées dans la colonne "Table référencée" existent toujours après réactualisation
    For IcLig = 1 To IcDernLig
        Set xlRowTsCI = tsContratInterface.LigneParPosition(IcLig)
        ' Récupérer les informations de la table référencée
        sNomTable = xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_TABLE_REFERENCEE).Value
        If sNomTable <> "" Then
            Set xlRowTable = tsListeTables.LigneParIndex(sNomTable)
            ' Si la table référencée n'existe plus alors on efface le contenu de la cellule
            If tsListeTables.LigneNonTrouvee Then
                xlRowTsCI.ColumnByName(TS_CTR_INTERFACE_TABLE_REFERENCEE).Cells.ClearContents
            End If
        End If
    Next IcLig
    
    ' Tri par ordre alphabétique
    With tsListeTables.ListObject.Sort
        .SortFields.Clear
        .SortFields.Add Key:=Range(TS_LISTE_TABLES_NOM & "[" & TS_LISTE_TABLES_NOM_TABLE & "]"), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
    
    ' Ajuster la largeur de la colonne
    tsListeTables.AutoFit
    
    Set tsContratInterface = Nothing
    Set tsListeTables = Nothing
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : CreerBouton
' Rôle      : Ajouter un bouton dans la feuille active afin de pouvoir exécuter une macro donnée
' Paramètre : wsFeuille -> Objet Feuille dans lequel sera ajouté le bouton
'             NomMacro  -> Nom de la macro à exécuter lors d'un clic sur le bouton
'             LibBtn    -> Libellé affiché sur le bouton
'             PosHoriz  -> Position horizontale du bouton dans la feuille
'             PosVertic -> Position verticale du bouton dans la feuille
'             Longueur  -> Longueur du bouton
'             Hauteur   -> Hauteur du bouton
' Résultat  : Bouton créé
'-------------------------------------------------------------------------------------------------------------------------
Private Sub CreerBouton(wsFeuille As Worksheet, NomMacro As String, LibBtn As String, PosHoriz As Double, PosVertic As Double, Longueur As Double, Hauteur As Double)

    ' Ajout du bouton
    With wsFeuille
        .Buttons.Add(PosHoriz, PosVertic, Longueur, Hauteur).Select
        With Selection
            .OnAction = NomMacro
            .Characters.Text = LibBtn
            With .Characters(Start:=1, Length:=12).Font
                .Name = "Calibri"
                .FontStyle = "Normal"
                .Size = 11
                .Strikethrough = False
                .Superscript = False
                .Subscript = False
                .OutlineFont = False
                .Shadow = False
                .Underline = xlUnderlineStyleNone
                .ColorIndex = 1
            End With
            .Placement = xlFreeFloating
            .PrintObject = False
        End With
    End With
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ValeursListeFormat
' Rôle      : Retourne la liste des formats pour la liste déroulante d'un type de données
' Paramètre : wsFeuille [Worksheet] - Objet feuille qui contient la cellule à inspecter
'             Cellule [Range]       - Objet Cellule dont on veut déterminer si une liste déroulante est présente
' Résultat  : La fonction retourne True si la cellule contient une liste déroulante
'-------------------------------------------------------------------------------------------------------------------------
Public Function ValeursListeFormat(sTypeFormat As String) As String

    Dim tsListeFormat As New TS_Tableau, xlRow As TS_Ligne
    
    ' Initialiser le tableau structuré
    With tsListeFormat
        .Init DV_TAB_STRUCT_FORMAT_DONNEES, DV_TAB_STRUCT_COL_TYPE_FORMAT, ActiveWorkbook
        .EffacerFiltres
    End With
    ' Rechercher la première valeur de la liste déroulante
    Set xlRow = tsListeFormat.PremiereLigneParIndex(sTypeFormat)
    While Not tsListeFormat.FinRechercheParIndex
        ' Concaténer toutes les valeurs de la liste déroulante
        ValeursListeFormat = ValeursListeFormat & IIf(ValeursListeFormat = "", "", ",") & xlRow.ColumnByName(DV_TAB_STRUCT_COL_FORMAT_DONNEES).Value
        ' Rechercher la valeur suivante
        Set xlRow = tsListeFormat.LigneSuivanteParIndex
    Wend
    ' Libérer les ressources
    Set tsListeFormat = Nothing
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : ReactualiserTablesCles
' Rôle      : Réactualise la liste des tables, et des clés étrangères
'             Le tableau structuré doit être sans filtre et la feuille qui le contient ne doit pas être verrouillée
' Paramètre : tsContratInterface [xlTable] - Objet tableau structuré Contrat Interface
'             tsListeTables [xlTable]      - Objet tableau structuré Liste Tables
' Résultat  : MAJ des listes
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ReactualiserTablesCles(tsContratInterface As TS_Tableau, tsListeTables As TS_Tableau)

    ' Nom du tableau structuré du contrat d'interface
    Dim rCleEtrangere As Range, rTableRef As Range
    Dim xlRowContratInterface As TS_Ligne, lNumLigCI As Long, sNomTable As String, sNomColonne As String, sListeColonnes As String
    ' Liste des tables
    Dim IcListeTable As Long, xlRowTableRef As TS_Ligne
    ' Liste des tables dont la CP a ét modifiée
    Dim dListeColonnes As New Dictionary
    Dim lNumLigListeTables As Long

     ' Réactualiser la liste des tables avec la dernière saisie
    Call ReactualiseListeTables(tsContratInterface.ListObject.Parent.Parent)
   
    ' Pour chaque ligne du tableau structuré
    For lNumLigCI = 1 To tsContratInterface.ListObject.ListRows.Count
        ' Pointer sur la ligne modifiée
        Set xlRowContratInterface = tsContratInterface.LigneParPosition(lNumLigCI)
        ' Pointer sur la colonne qui contient la clé étrangère
        Set rCleEtrangere = xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_CLE_ETRANGERE)
        Set rTableRef = xlRowContratInterface.ColumnByName(TS_CTR_INTERFACE_TABLE_REFERENCEE)
        ' Si la table référencée a été supprimée alors on supprime la liste déroulante des clés étrangères
        If rTableRef.Value = "" Then
            With rCleEtrangere
                .Validation.Delete
                .ClearContents
            End With
        End If
        ' Pour toutes les tables présentes dans le contrat d'interface (afin de gérer aussi les suppressions de clés)
        For lNumLigListeTables = 1 To tsListeTables.ListObject.ListRows.Count
            sNomTable = tsListeTables.LigneParPosition(lNumLigListeTables).ColumnByName(TS_LISTE_TABLES_NOM_TABLE).Value
            If Not dListeColonnes.Exists(sNomTable) Then
                sListeColonnes = ""
                ' Rechercher toutes les clés primaires de la table sélectionnée si cela n'a pas déjà été fait
                ' Pointer sur la première ligne de la table
                Set xlRowTableRef = tsContratInterface.PremiereLigneParIndex(sNomTable)
                ' Parcourir tous les attributs de la table
                While Not tsContratInterface.FinRechercheParIndex
                    ' Récupère le nom de la colonne qui est potentiellement une clé primaire
                    sNomColonne = xlRowTableRef.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT)
                    ' Si la colonne fait partie de la clé primaire
                    If StrComp(xlRowTableRef.ColumnByName(TS_CTR_INTERFACE_CLE_PRIMAIRE), FORM_CHOIX_OUI) = 0 Then
                        ' On l'ajoute à la liste des clés primaires
                        sListeColonnes = sListeColonnes & IIf(sListeColonnes = "", "", ",") & sNomColonne
                    End If
                    Set xlRowTableRef = tsContratInterface.LigneSuivanteParIndex
                Wend
                dListeColonnes(sNomTable) = sListeColonnes
            Else
                sListeColonnes = dListeColonnes(sNomTable)
            End If
            ' Vérifier si la liste déroulante correspond à la table dont la clé primaire a été modifiée
            If StrComp(rTableRef.Value, sNomTable) = 0 Then
                If sListeColonnes = "" Then
                    ' Aucune liste de colonnes pour cette table, on supprime la liste déroulante
                    With rCleEtrangere
                        .ClearContents
                        .Validation.Delete
                    End With
                Else
                    ' Créer la liste déroulante avec les clés primaires de la table dans la colonne de la clé étrangère
                    Call AjouterListeDeroulante(rCleEtrangere, sListeColonnes, True, True, True)
                    ' Si la clé étrangère renseignée n'existe pas dans la liste des colonnes de la nouvelle table alors on la supprime
                    If InStr(1, "," & sListeColonnes & ",", "," & rCleEtrangere.Value & ",") = 0 Then
                        rCleEtrangere.ClearContents
                    End If
                End If
            End If
        Next lNumLigListeTables
    Next lNumLigCI

End Sub
