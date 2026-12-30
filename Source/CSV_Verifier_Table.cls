VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CSV_Verifier_Table"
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
' | Module de classe : CSV_Verifier_Table                                                                                |
' | Descritpion      : Vérifie le contenu d'une table avant de l'exporter vers un fichier CSV.                           |
' |                    Contrôle le format des données, leur valeur par rapport au type de la donnée.                     |
' |                    Détecte les doublons dans les clés primaires.                                                     |
' |                    Contrôle que les clés étrangères existent.                                                        |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Nom                            | Type               | Description                                                    |
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | NomClasseur                    | String             | Nom du classeur                                                |
' | NomTable                       | String             | Nom de la table à exporter                                     |
' | SeparateurCsv                  | SeparateurCsvEnum  | Séparateur du fichier CSV                                      |
' | SeparateurCsvAutre             | String             | Autre séparateur de fichier CSV                                |
' | SupprimerEspacesInutilesGauche | Boolean            | Suppression des espaces inutiles à gauche                      |
' | SupprimerEspacesInutilesDroite | Boolean            | Suppression des espaces inutiles à droite                      |
' +--------------------------------+--------------------+----------------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | VerifierTable                  | Contrôle le contenu d'une table. Les données doivent être compatibles avec          |
' |                                | le type de données attendu par un fichier CSV.                                      |
' +--------------------------------+-------------------------------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -550   | Le classeur dont le nom est & NomClasseur & n'est pas ouvert.                                               |
' | -551   | Le nom du classeur source n'est pas renseigné.                                                              |
' | -552   | Le nom de la table à vérifier n'est pas renseigné.                                                          |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text
Option Base 1

' Classeur qui contient la table à mettre à jour
Private pWbClasseur As Workbook
Private pNomFeuille As String
' Tableau structuré qui contient la table
Private ptsTable As New TS_Tableau
' Contrat d'interface de la structure du fichier CSV
Private pContratInterfaceCSV As New CSV_Contrat_Interface
' Compte-rendu de la vérification de la table
Dim pCompteRendu As CompteRendu

' Caractéristiques d'un fichier CSV
Private CSV_Caracteristiques As CSV_Caracteristiques

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomClasseur
' Rôle      : Nom du classeur Excel depuis lequel sera exporté le fichier CSV
' Paramètre : NomClasseur (string)
' Erreurs   : -550 Classeur non ouvert
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomClasseur(NomClasseur As String)
    
    Dim bClasseurExiste As Boolean, wbClasseur As Workbook
        
    For Each wbClasseur In Workbooks
        If StrComp(wbClasseur.Name, NomClasseur) = 0 Then
            CSV_Caracteristiques.NomClasseur = NomClasseur
            Set pWbClasseur = wbClasseur
            bClasseurExiste = True
            Exit For
        End If
    Next wbClasseur
    If Not bClasseurExiste Then
        Err.Raise -550, "CSV_Verifier_Table.NomClasseur", "Le classeur dont le nom est """ & NomClasseur & """ n'est pas ouvert."
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomTable
' Rôle      : charge le contrat d'interface de la table dans un dictionnaire
' Paramètre : NomTable (string)
' Erreurs   : -250 Classeur non défini
'             -251 Nom de table non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomTable(NomTable As String)

    Dim wsFeuille As Worksheet, bTableExiste As Boolean
    
   CSV_Caracteristiques.NomTable = Trim$(NomTable)
   
    ' Rechercher le tableau structuré qui contient la table
    ptsTable.Init CSV_Caracteristiques.NomTable, "", pWbClasseur
    pNomFeuille = ptsTable.ListObject.Range.Worksheet.Name
   
    ' Charger le contrat d'interface
    With pContratInterfaceCSV
        .Classeur = pWbClasseur
        .NomTableauStructureCI = TS_CTR_INTERFACE_NOM
        .NomTable = CSV_Caracteristiques.NomTable
    End With
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurCsv
' Rôle      : Séparateur du fichier CSV
' Paramètre : SeparateurCsv (SeparateurCsvEnum)
' Erreurs   : -255 séparateur CSV invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparateurCSV(SeparateurCSV As SeparateurCsvEnum)

    CSV_Caracteristiques.SeparateurCSV = SeparateurCSV
    pContratInterfaceCSV.SeparateurCSV = SeparateurCSV

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurCsvAutre
' Rôle      : Autre séparateur du fichier CSV
' Paramètre : SeparateurCsvAutre (String)
' Erreurs   : -256 autre séparateur CSV non renseigné
'             -257 le type de séparateur CSV n'est pas "Autre"
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparateurCsvAutre(SeparateurCsvAutre As String)

    CSV_Caracteristiques.SeparateurCsvAutre = SeparateurCsvAutre
    pContratInterfaceCSV.SeparateurCsvAutre = SeparateurCsvAutre
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SupprimerEspacesInutilesGauche
' Rôle      : Suppression des espaces inutiles à gauche
' Paramètre : SupprimerEspacesInutilesGauche (Boolean)
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Property Let SupprimerEspacesInutilesGauche(SupprimerEspacesInutilesGauche As Boolean)

    CSV_Caracteristiques.SupprimerEspacesInutilesGauche = SupprimerEspacesInutilesGauche
    pContratInterfaceCSV.SupprimerEspacesInutilesGauche = SupprimerEspacesInutilesGauche
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SupprimerEspacesInutilesDroite
' Rôle      : Suppression des espaces inutiles à droite
' Paramètre : SupprimerEspacesInutilesDroite(Boolean)
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Property Let SupprimerEspacesInutilesDroite(SupprimerEspacesInutilesDroite As Boolean)

    CSV_Caracteristiques.SupprimerEspacesInutilesDroite = SupprimerEspacesInutilesDroite
    pContratInterfaceCSV.SupprimerEspacesInutilesDroite = SupprimerEspacesInutilesDroite
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : VerifierTable
' Rôle      : Vérifie une table
' Propriétés obligatoires :
'   - NomClasseur
'   - NomTable
'   - SeparateurCsv
'   - SeparateurCsvAutre
'   - SupprimerEspacesInutilesGauche
'   - SupprimerEspacesInutilesDroite
' Paramètre : N/A
' Résultat  : Compte rendu de vérification
' Erreurs   : -551 nom du fichier non renseigné
'             -552 nom de la table non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Public Sub VerifierTable()
    
    ' Suivi de l'avancement du traitement
    Dim iProgression As Integer, iProgressionPrec As Integer
    ' Ligne d'un tableau structuré
    Dim xlRowTsSrc As TS_Ligne, sAdrCol As String
    ' Numéro de lignes et colonnes par tableau structuré
    Dim IcLig As Long, IcDernLig As Long, IcCol As Long, IcDernCol As Long, sListeCol As String
    ' Donnée de la table au format Excel et de sa conversion
    Dim vDataExcel As Variant, vDataExcel2 As Variant, sDataCsv As String, bErreurTrouvee As Boolean, sDescriptionErreur As String
    ' Dictionnaire des clés primaires afin de détecter les doublons
    Dim dClePrimaire As Dictionary, bClePrimaire As Boolean, sClePrimaire As String, bTableSansCP As Boolean
    ' Liste des colonnes de la table
    Dim ListeColonnes As Collection, sListeColCP As String
    
    ' Vérifier que les paramètres obligatoires sont renseignés
    Select Case True
        Case CSV_Caracteristiques.NomClasseur = ""
            Err.Raise -551, "CSV_Verifier_Table.VerifierTable", "Le nom du classeur source n'est pas renseigné."
        Case CSV_Caracteristiques.NomTable = ""
            Err.Raise -552, "CSV_Verifier_Table.VerifierTable", "Le nom de la table à vérifier n'est pas renseigné."
    End Select
    
    ' Créer le classeur de rapport s'il n'existe pas déjà
    If pCompteRendu Is Nothing Then
        Set pCompteRendu = New CompteRendu
        pCompteRendu.CompteRenduType = CR_TYPE_VERIFICATION
        pCompteRendu.CreerCompteRenduVerification
    End If
    
    IcDernLig = ptsTable.ListObject.ListRows.Count
    
    ' Récupère la liste des colonnes
    Set ListeColonnes = pContratInterfaceCSV.ListeColonnes
    IcDernCol = ListeColonnes.Count
    ' Vérifie si la table contient au moins une colonne clé primaire
    If pContratInterfaceCSV.ListeClesPrimaires.Count = 0 Then
        bTableSansCP = True
    Else
        bTableSansCP = False
    End If
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Contrôler les données de la table """ & CSV_Caracteristiques.NomTable & """ dans le classeur """ & CSV_Caracteristiques.NomClasseur & """.")
    
    For IcLig = 1 To IcDernLig
    
        ' Réactualiser le formulaire de progression du traitement
        iProgression = CInt(IcLig / IcDernLig * 100)
        If iProgression <> iProgressionPrec Then
            iProgressionPrec = iProgression
            Formulaire.ActualiserTauxProgres (iProgression)
        End If
        
        ' Pointer sur la ligne à traiter
        Set xlRowTsSrc = ptsTable.LigneParPosition(IcLig)
        ' Réinitialise la clé primaire
        sClePrimaire = ""
        sListeColCP = ""
        
        ' Parcourir toutes les colonnes
        For IcCol = 1 To IcDernCol
            ' Lecture de la valeur de la colonne (format Excel et brute)
            With xlRowTsSrc.ColumnByName(ListeColonnes.Item(IcCol))
                vDataExcel = .Value
                vDataExcel2 = .Value2
            End With
            ' Vérifier la valeur par rapport au type de donnée, et récupérer l'information si la colonne est une clé primaire
            If Not pContratInterfaceCSV.ConvertirDonneeVersCsv(vDataExcel, vDataExcel2, ListeColonnes.Item(IcCol), sDataCsv, bClePrimaire, sDescriptionErreur) Then
                bErreurTrouvee = True
                ' Si une erreur a été détectée lors des contrôles précédents
                sAdrCol = xlRowTsSrc.ColumnByName(ListeColonnes.Item(IcCol)).Address
                pCompteRendu.AjouterLigne
                pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_VERIF_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_VERIF_NUM_COL_NOM_COL, Valeur:=ListeColonnes.Item(IcCol)
                pCompteRendu.CreerLienHyperTexteVerification NumeroColonne:=CR_VERIF_NUM_COL_ADRESSE, _
                    Adresse:=pWbClasseur.FullName, _
                    SousAdresse:="'" & pNomFeuille & "'!" & sAdrCol, _
                    TexteAffiche:=sAdrCol
                pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_VERIF_NUM_COL_VALEUR, Valeur:=Left$(vDataExcel, 32)
                pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_VERIF_NUM_COL_DESCRIPTION, Valeur:=sDescriptionErreur
            End If
            ' Si la colonne fait partie de la clé primaire alors on concatène sa valeur à la clé primaire afin de vérifier l'unicité
            If bClePrimaire Then
                sClePrimaire = sClePrimaire & IIf(sClePrimaire = "", "", ";") & "[" & Len(vDataExcel2) & "]" & ":" & vDataExcel2
                sListeColCP = sListeColCP & IIf(sListeColCP = "", "", " / ") & ListeColonnes.Item(IcCol)
            End If
        Next IcCol
        
        ' Si la table n'a pas de clé primaire alors on ne vérifie pas l'unicité des clés primaires
        If Not bTableSansCP Then
            ' Vérifie l'unicité des clés primaires
            If dClePrimaire Is Nothing Then
                Set dClePrimaire = New Dictionary
            End If
            If dClePrimaire.Exists(sClePrimaire) Then
                bErreurTrouvee = True
                ' Clé primaire en double
                pCompteRendu.AjouterLigne
                pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_VERIF_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
                pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_VERIF_NUM_COL_NOM_COL, Valeur:=sListeColCP
                pCompteRendu.CreerLienHyperTexteVerification NumeroColonne:=CR_VERIF_NUM_COL_ADRESSE, _
                    Adresse:=pWbClasseur.FullName, _
                    SousAdresse:="'" & pNomFeuille & "'!$A$" & (IcLig + CI_NUMERO_LIGNE_NOM_COLONNE), _
                    TexteAffiche:="$A$" & (IcLig + CI_NUMERO_LIGNE_NOM_COLONNE)
                pCompteRendu.CreerLienHyperTexteVerification NumeroColonne:=CR_VERIF_NUM_COL_ADRESSE2, _
                    Adresse:=pWbClasseur.FullName, _
                    SousAdresse:="'" & pNomFeuille & "'!$A$" & (dClePrimaire(sClePrimaire) + CI_NUMERO_LIGNE_NOM_COLONNE), _
                    TexteAffiche:="$A$" & (dClePrimaire(sClePrimaire) + CI_NUMERO_LIGNE_NOM_COLONNE)
                pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_VERIF_NUM_COL_VALEUR, Valeur:=sClePrimaire
                pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_VERIF_NUM_COL_DESCRIPTION, Valeur:="La clé primaire est en doublon à la ligne " & dClePrimaire(sClePrimaire) + CI_NUMERO_LIGNE_NOM_COLONNE & " et " & IcLig + CI_NUMERO_LIGNE_NOM_COLONNE & "."
            Else
                ' Ajout d'une nouvelle clé primaire dans le dictionnaire
                dClePrimaire.Add sClePrimaire, IcLig
            End If
        End If
        
    Next IcLig
    
    ' Si aucune erreur n'a été trouvée pendant les contrôles
    If Not bErreurTrouvee Then
        pCompteRendu.AjouterLigne
        pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_VERIF_NUM_COL_NOM_TABLE, Valeur:=CSV_Caracteristiques.NomTable
        pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_VERIF_NUM_COL_DESCRIPTION, Valeur:="Aucune erreur n'a été détectée."
    End If
    
    ' Ajuster le contenu du tableau structuré
    pCompteRendu.AutoFit
    
    ' Libère proprement les objets internes.
    Set dClePrimaire = Nothing
    Set ListeColonnes = Nothing
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : Class_Initialize
' Rôle      : Initialise les valeurs par défaut
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Class_Initialize()

    ' Initier les caractéristiques du fichier CSV
    Set CSV_Caracteristiques = New CSV_Caracteristiques
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : Class_Terminate
' Rôle      : Libère proprement les objets internes.
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Class_Terminate()
    
    Set pContratInterfaceCSV = Nothing
    Set ptsTable = Nothing
    Set CSV_Caracteristiques = Nothing

End Sub

