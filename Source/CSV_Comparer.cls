VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CSV_Comparer"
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
' |  1.04   | 22/12/2026 | Si le contrat d'interface n'existe pas dans les 2 classeurs alors générer une erreur          |
' |         | 27/12/2026 | Audit : Construction des clés primaires composites avec une représentation qui conserve les   |
' |         |            | limites de chaque composant.                                                                  |
' |         |            | Arrêt de la comparaison si un doublon est détecté dans une clé primaire.                      |
' +---------+------------+-----------------------------------------------------------------------------------------------+
'
' +----------------------------------------------------------------------------------------------------------------------+
' | Module de classe : CSV_Comparer                                                                                      |
' | Descritpion      : Comparer les tables de 2 fichiers CSV et faire un compte-rendu avec les écarts                    |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Nom                            | Type               | Description                                                    |
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | NomClasseur1                   | String             | Définit le classeur source 1 et vérifie qu’il est ouvert       |
' | NomClasseur2                   | String             | Définit le classeur source 2 et vérifie qu’il est ouvert       |
' | NomTable                       | String             | Nom de la table à comparer (ListObject)                        |
' | SupprimerEspacesInutilesGauche | Boolean            | Supprime les espaces à gauche avant comparaison                |
' | SupprimerEspacesInutilesDroite | Boolean            | Supprime les espaces à droite avant comparaison                |
' | ColorierDifferences            | Boolean            | Colorier les cellules en différence                            |
' | CouleurSurlignage              | Long               | Couleur de surlignage des différences lors d'une comparaison   |
' | InsererLignesManquantes        | Boolean            | Copier les lignes manquantes dans le classeur 1                |
' | SupprimerLignesSupplementaires | Boolean            | Suppr les lignes en plus dans le classeur 1                    |
' | ModifierValeur                 | Boolean            | Mettre à jour les données dans le classeur 1                   |
' +--------------------------------+--------------------+----------------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | ComparerTable()                | Compare les deux tables et génère un compte-rendu structuré                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -450   | Le classeur dont le nom est & NomClasseur & n'est pas ouvert.                                               |
' | -451   | Le classeur dont le nom est & NomClasseur & n'est pas ouvert.                                               |
' | -452   | Le classeur doit être défini avant le nom de la table.                                                      |
' | -453   | Le nom de la table n'est pas renseigné.                                                                     |
' | -454   | La table & pNomTable & est vide dans le fichier & pNomClasseur1                                             |
' | -455   | La table & pNomTable & est vide dans le fichier & pNomClasseur2                                             |
' | -456   | Le nom du classeur source 1 n'est pas renseigné.                                                            |
' | -457   | Le nom du classeur source 2 n'est pas renseigné.                                                            |
' | -458   | Le nom de la table à comparer n'est pas renseigné.                                                          |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text
Option Base 1

' Classeurs et feuilles qui contiennent la table à comparer
Private pNomClasseur1 As String
Private pWbClasseur1 As Workbook
Private pNomClasseur2 As String
Private pWbClasseur2 As Workbook
Private pNomFeuille1 As String
Private pNomFeuille2 As String
' Nom de la table
Private pNomTable As String
' Contrat d'interface de la structure du fichier CSV
Private pContratInterfaceCSV As New CSV_Contrat_Interface
' Tableau structuré qui contient les données du fichier CSV à traiter
Private ptsTable1 As New TS_Tableau
Private ptsTable2 As New TS_Tableau
' Compte-rendu de la comparaison
Private pCompteRendu As CompteRendu

' Option de comparaison
' Insérer dans le classeur 1 les lignes présentes dans le classeur 2 et absentes du classeur 1
Public InsererLignesManquantes As Boolean
' Modifier dans le classeur 1 les lignes en différence avec classeur 2
Public ModifierValeur As Boolean
' Colorier les différences entre les 2 fichiers
Public ColorierDifferences As Boolean
' Supprimer les lignes présentes dans le classeur 1 et absentes du classeur 2
Public SupprimerLignesSupplementaires As Boolean
' Activer la suppression des espaces à gauche dans les données.
Public SupprimerEspacesInutilesGauche As Boolean
' Activer la suppression des espaces à droite dans les données.
Public SupprimerEspacesInutilesDroite As Boolean
' Couleur de surlignage des différences
Public CouleurSurlignage As Long

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomClasseur1
' Rôle      : Définit le classeur Excel source n°1 et vérifie qu'il est ouvert.
' Paramètre : NomClasseur (String) – nom du classeur ouvert dans Excel.
' Erreurs   : -450 si le classeur n'est pas ouvert.
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomClasseur1(NomClasseur As String)
    
    Dim bClasseurExiste As Boolean, wbClasseur As Workbook
        
    For Each wbClasseur In Workbooks
        If StrComp(wbClasseur.Name, NomClasseur) = 0 Then
            pNomClasseur1 = NomClasseur
            Set pWbClasseur1 = wbClasseur
            bClasseurExiste = True
            Exit For
        End If
    Next wbClasseur
    If Not bClasseurExiste Then
        Err.Raise -450, "CSV_Comparer_Table.NomClasseur", "Le classeur dont le nom est """ & NomClasseur & """ n'est pas ouvert."
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomClasseur2
' Rôle      : Définit le classeur Excel source n°2 et vérifie qu'il est ouvert.
' Paramètre : NomClasseur (String)
' Erreurs   : -451 si le classeur n'est pas ouvert.
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomClasseur2(NomClasseur As String)
    
    Dim bClasseurExiste As Boolean, wbClasseur As Workbook
        
    For Each wbClasseur In Workbooks
        If StrComp(wbClasseur.Name, NomClasseur) = 0 Then
            pNomClasseur2 = NomClasseur
            Set pWbClasseur2 = wbClasseur
            bClasseurExiste = True
            Exit For
        End If
    Next wbClasseur
    If Not bClasseurExiste Then
        Err.Raise -451, "CSV_Comparer_Table.NomClasseur", "Le classeur dont le nom est """ & NomClasseur & """ n'est pas ouvert."
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Nom de la table à comparer
'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomTable
' Rôle      : Définit le nom de la table à comparer et charge les deux ListObjects.
' Paramètre : NomTable (String)
' Erreurs   : -452 classeur non défini
'             -453 nom de table vide
'             -454 table vide dans fichier 1
'             -455 table vide dans fichier 2
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomTable(NomTable As String)

    Dim wsFeuille As Worksheet, bTableExiste As Boolean
    
    Select Case True
        Case pNomClasseur1 = "" Or pNomClasseur2 = ""
            Err.Raise -452, "CSV_Comparer_Table.NomTable", "Le classeur doit être défini avant le nom de la table."
        Case Trim$(NomTable) = ""
            Err.Raise -453, "CSV_Comparer_Table.NomTable", "Le nom de la table n'est pas renseigné."
    End Select
   
   ' Enregistrer le nom de la table
    pNomTable = NomTable
    ' Charger le contrat d'interface
    If EstFeuilleExistante(pWbClasseur1, TS_CTR_INTERFACE_NOM_FEUILLE) Then
        With pContratInterfaceCSV
            .Classeur = pWbClasseur1
            .NomTableauStructureCI = TS_CTR_INTERFACE_NOM
            .NomTable = pNomTable
        End With
    Else
        With pContratInterfaceCSV
            .Classeur = pWbClasseur2
            .NomTableauStructureCI = TS_CTR_INTERFACE_NOM
            .NomTable = pNomTable
        End With
    End If
    
    ' Rechercher le tableau structuré qui contient la table dans le classeur 1
    ptsTable1.Init pNomTable, "", pWbClasseur1
    ' Si le tableau structuré est vide alors on arrête le traitement
    If ptsTable1.ListObject.ListRows.Count = 0 Then
        Err.Raise -454, "CSV_Comparer.NomTable", "La table """ & pNomTable & """ est vide dans le fichier """ & pNomClasseur1 & """."
    End If
    pNomFeuille1 = ptsTable1.ListObject.DataBodyRange.Worksheet.Name
    
    ' Rechercher le tableau structuré qui contient la table dans le classeur 2
    ptsTable2.Init pNomTable, "", pWbClasseur2
    ' Si le tableau structuré est vide alors on arrête le traitement
    If ptsTable2.ListObject.ListRows.Count = 0 Then
        Err.Raise -455, "CSV_Comparer.NomTable", "La table """ & pNomTable & """ est vide dans le fichier """ & pNomClasseur2 & """."
    End If
    pNomFeuille2 = ptsTable2.ListObject.DataBodyRange.Worksheet.Name
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ComparerTable
' Rôle      : Compare deux tables Excel (ListObjects) selon un contrat d’interface.
' Étapes    :
'   1. Vérification des paramètres obligatoires
'   2. Détermination des clés primaires
'   3. Détection des doublons de clés primaires dans chaque fichier
'   4. Comparaison des lignes communes
'   5. Détection des lignes manquantes dans chaque fichier
'   6. Génération du compte-rendu structuré
' Résultat  : Un classeur de compte-rendu listant tous les écarts détectés.
' Erreurs   : -456 classeur 1 non défini
'             -457 classeur 2 non défini
'             -458 table non définie
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ComparerTable()
    
    ' Suivi de l'avancement du traitement
    Dim iProgression As Integer, iProgressionPrec As Integer
    Dim IcCleFic1 As Long, IcCleFic2 As Long, IcDernCleFic1 As Long, IcDernCleFic2 As Long
    ' Ligne des tableaux structurés avec les données à comparer
    Dim xlRow1 As TS_Ligne, xlRow2 As TS_Ligne, sAdrCol1 As String, sAdrCol2 As String
    ' Numéro de lignes par tableau structuré
    Dim IcLig1 As Long, IcDernLig1 As Long, IcLig2 As Long, IcDernLig2 As Long
    ' Numéro des colonnes (de la clé primaire, des autres données)
    Dim IcCol As Long, IcDernAutresCol As Long, IcClePrim As Long, IcDernClePrim As Long, sNomCol As String
    ' Donnée à comparer convertie en chaîne de caractères
    Dim sData1 As String, sData2 As String
    ' Dictionnaire avec l'ensemble des clés primaires de chaque table
    Dim dClePrimaire1 As New Dictionary, sClePrimaire As String, vClePrimaire As Variant, sListeColCP As String
    Dim dClePrimaire2 As New Dictionary
    ' Liste des colonnes qui constituent la clé primaire et les données à comparer
    Dim ListeClesPrimaires As New Collection, ListeAutresColonnes As New Collection
    ' Liste des clés primaires à supprimer du fichier 1
    Dim dListeClePrimSuppr As New Dictionary, aListeClePrimSuppr() As Variant, IcListeCleSupp As Long
    ' Erreur trouvée
    Dim bErreurTrouvee As Boolean, bCleDoublon As Boolean
    
    ' Vérifier que les paramètres obligatoires sont renseignés
    Select Case True
        Case pNomClasseur1 = ""
            Err.Raise -456, "CSV_Comparer_Table.ComparerTable", "Le nom du classeur source 1 n'est pas renseigné."
        Case pNomClasseur2 = ""
            Err.Raise -457, "CSV_Comparer_Table.ComparerTable", "Le nom du classeur source 2 n'est pas renseigné."
        Case pNomTable = ""
            Err.Raise -458, "CSV_Comparer_Table.ComparerTable", "Le nom de la table à comparer n'est pas renseigné."
    End Select
    
    ' Créer le classeur de rapport s'il n'existe pas déjà
    If pCompteRendu Is Nothing Then
        Set pCompteRendu = New CompteRendu
        pCompteRendu.CompteRenduType = CR_TYPE_COMPARAISON
        pCompteRendu.CreerCompteRenduComparaison pNomClasseur1, pNomClasseur2
    End If
    
    ' Nombre de lignes dans les 2 tableaux structurés qui contiennent les fichiers CSV
    IcDernLig1 = ptsTable1.ListObject.ListRows.Count
    IcDernLig2 = ptsTable2.ListObject.ListRows.Count
    bErreurTrouvee = False
    bCleDoublon = False
    
    ' Récupère la liste des clés primaires
    Set ListeClesPrimaires = pContratInterfaceCSV.ListeClesPrimaires
    IcDernClePrim = ListeClesPrimaires.Count
    If IcDernClePrim = 0 Then
        ' Si aucune clé primaire alors toutes les colonnes constituent la clé primaire. La comparaison sera faite en fonction de la présence ou non de la clé dans l'autre fichier
        Set ListeClesPrimaires = pContratInterfaceCSV.ListeColonnes
        IcDernClePrim = ListeClesPrimaires.Count
        sListeColCP = "Table sans clé primaire"
    Else
        ' Concaténation de toutes les colonnes dans la CP
        sListeColCP = ""
        For IcClePrim = 1 To IcDernClePrim
            sListeColCP = sListeColCP & IIf(sListeColCP = "", "", ";") & ListeClesPrimaires.Item(IcClePrim)
        Next IcClePrim
    End If
    ' Récupère la liste des autres colonnes (que les clés primaires)
    Set ListeAutresColonnes = pContratInterfaceCSV.ListeAutresColonnes
    IcDernAutresCol = ListeAutresColonnes.Count
    
    ' Récupérer les clés primaires de la table dans le classeur 1
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Etape 1/4 : Déterminer les clés primaires de la table """ & pNomTable & """ du classeur """ & pNomClasseur1 & """.")
    For IcLig1 = 1 To IcDernLig1
        ' Réactualiser le formulaire de progression du traitement
        iProgression = CInt(IcLig1 / IcDernLig1 * 100)
        If iProgression <> iProgressionPrec Then
            iProgressionPrec = iProgression
            Formulaire.ActualiserTauxProgres (iProgression)
        End If
        ' Pointer sur la ligne à traiter
        Set xlRow1 = ptsTable1.LigneParPosition(IcLig1)
        ' Réinitialise la clé primaire
        sClePrimaire = ""
        ' Parcourir toutes les colonnes qui constituent la CP
        For IcClePrim = 1 To IcDernClePrim
            ' Lecture de la valeur de la colonne
            sData1 = CStr(xlRow1.ColumnByName(ListeClesPrimaires.Item(IcClePrim)).Value2)
            If SupprimerEspacesInutilesGauche Then
                sData1 = LTrim$(sData1)
            End If
            If SupprimerEspacesInutilesDroite Then
                sData1 = RTrim$(sData1)
            End If
            sClePrimaire = sClePrimaire & IIf(sClePrimaire = "", "", ";") & "[" & Len(sData1) & "]" & ":" & sData1
        Next IcClePrim
        ' Vérifie l'unicité de la clé primaire
        If dClePrimaire1.Exists(sClePrimaire) Then
            bErreurTrouvee = True
            bCleDoublon = True
            ' Clé primaire en double
            pCompteRendu.AjouterLigne
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_NOM_TABLE, Valeur:=pNomTable
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_NOM_COL, Valeur:=sListeColCP
            pCompteRendu.CreerLienHyperTexteComparaison NumeroColonne:=CR_COMPAR_NUM_COL_FIC1_ADRESSE, _
                Adresse:=pWbClasseur1.FullName, _
                SousAdresse:="'" & pNomFeuille1 & "'!$A$" & (IcLig1 + CI_NUMERO_LIGNE_NOM_COLONNE), _
                TexteAffiche:="$A$" & (IcLig1 + CI_NUMERO_LIGNE_NOM_COLONNE)
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_FIC1_VALEUR, Valeur:=sClePrimaire
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_COMMENTAIRE, Valeur:="Clé primaire en doublon avec la ligne " & (dClePrimaire1(sClePrimaire) + CI_NUMERO_LIGNE_NOM_COLONNE)
        Else
            ' Ajout d'une nouvelle clé primaire dans le dictionnaire
            dClePrimaire1.Add sClePrimaire, IcLig1
        End If
    Next IcLig1
    
    ' Récupérer les clés primaires de la table dans le classeur 2
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Etape 2/4 : Déterminer les clés primaires de la table """ & pNomTable & """ du classeur """ & pNomClasseur2 & """.")
    For IcLig2 = 1 To IcDernLig2
        ' Réactualiser le formulaire de progression du traitement
        iProgression = CInt(IcLig2 / IcDernLig2 * 100)
        If iProgression <> iProgressionPrec Then
            iProgressionPrec = iProgression
            Formulaire.ActualiserTauxProgres (iProgression)
        End If
        ' Pointer sur la ligne à traiter
        Set xlRow2 = ptsTable2.LigneParPosition(IcLig2)
        ' Réinitialise la clé primaire
        sClePrimaire = ""
        ' Parcourir toutes les colonnes qui constituent la CP
        For IcClePrim = 1 To IcDernClePrim
            ' Lecture de la valeur de la colonne
            sData2 = CStr(xlRow2.ColumnByName(ListeClesPrimaires.Item(IcClePrim)).Value2)
            If SupprimerEspacesInutilesGauche Then
                sData2 = LTrim$(sData2)
            End If
            If SupprimerEspacesInutilesDroite Then
                sData2 = RTrim$(sData2)
            End If
            sClePrimaire = sClePrimaire & IIf(sClePrimaire = "", "", ";") & "[" & Len(sData2) & "]" & ":" & sData2
        Next IcClePrim
        ' Vérifie l'unicité de la clé primaire
        If dClePrimaire2.Exists(sClePrimaire) Then
            bErreurTrouvee = True
            bCleDoublon = True
            ' Clé primaire en double
            pCompteRendu.AjouterLigne
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_NOM_TABLE, Valeur:=pNomTable
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_NOM_COL, Valeur:=sListeColCP
            pCompteRendu.CreerLienHyperTexteComparaison NumeroColonne:=CR_COMPAR_NUM_COL_FIC2_ADRESSE, _
                Adresse:=pWbClasseur2.FullName, _
                SousAdresse:="'" & pNomFeuille2 & "'!$A$" & (IcLig2 + CI_NUMERO_LIGNE_NOM_COLONNE), _
                TexteAffiche:="$A$" & (IcLig2 + CI_NUMERO_LIGNE_NOM_COLONNE)
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_FIC2_VALEUR, Valeur:=sClePrimaire
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_COMMENTAIRE, Valeur:="Clé primaire en doublon avec la ligne " & (dClePrimaire2(sClePrimaire) + CI_NUMERO_LIGNE_NOM_COLONNE)
        Else
            ' Ajout d'une nouvelle clé primaire dans le dictionnaire
            dClePrimaire2.Add sClePrimaire, IcLig2
        End If
    Next IcLig2
    
    ' Si un doublon a été trouvé parmi les clés primaires alors le traitement est stoppé
    If bCleDoublon Then
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Doublon(s) détecté(s) dans les clés primaires. Fin de la comparaison.")
        pCompteRendu.AjouterLigne
        pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_NOM_TABLE, Valeur:=pNomTable
        pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_COMMENTAIRE, Valeur:="Doublon(s) détecté(s) dans les clés primaires : Fin de la comparaison."
        ' Ajuster le contenu du tableau structuré
        pCompteRendu.AutoFit
        ' Libérer les ressources
        Set dClePrimaire1 = Nothing
        Set dClePrimaire2 = Nothing
        Set ListeAutresColonnes = Nothing
        Set ListeClesPrimaires = Nothing
        Set dListeClePrimSuppr = Nothing
        Exit Sub
    End If
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Etape 3/4 : Comparer et rechercher les clés primaires présentes dans le fichier 1 et absentes du fichier 2.")
    
    ' Pour chaque clé primaire du fichier1, rechercher la même clé primaire dans le fichier2, et comparer les autres données
    IcCleFic1 = 0
    IcDernCleFic1 = dClePrimaire1.Count
    For Each vClePrimaire In dClePrimaire1.Keys
        
        ' Réactualiser le formulaire de progression du traitement
        IcCleFic1 = IcCleFic1 + 1
        iProgression = CInt(IcCleFic1 / IcDernCleFic1 * 100)
        If iProgression <> iProgressionPrec Then
            iProgressionPrec = iProgression
            Formulaire.ActualiserTauxProgres (iProgression)
        End If
        
        IcLig1 = dClePrimaire1(vClePrimaire)
        If dClePrimaire2.Exists(vClePrimaire) Then
            IcLig2 = dClePrimaire2(vClePrimaire)
            ' Comparer toutes les autres colonnes de la table
            Set xlRow1 = ptsTable1.LigneParPosition(IcLig1)
            Set xlRow2 = ptsTable2.LigneParPosition(IcLig2)
            For IcCol = 1 To IcDernAutresCol
                ' Nom de la colonne
                sNomCol = ListeAutresColonnes.Item(IcCol)
                ' Les données sont comparées après conversion en chaine de caractères (afin d'éliminer les problèmes de typages lors des comparaisons)
                sData1 = CStr(xlRow1.ColumnByName(sNomCol).Value)
                sData2 = CStr(xlRow2.ColumnByName(sNomCol).Value)
                If SupprimerEspacesInutilesGauche Then
                    sData1 = LTrim$(sData1)
                    sData2 = LTrim$(sData2)
                End If
                If SupprimerEspacesInutilesDroite Then
                    sData1 = RTrim$(sData1)
                    sData2 = RTrim$(sData2)
                End If
                ' Gérer séparément la comparaison des valeurs Null qui doivent être insensibles à la casse
                If (StrComp(sData1, "null") <> 0 Or StrComp(sData2, "null") <> 0) And _
                   StrComp(sData1, sData2, vbBinaryCompare) <> 0 Then
                    ' Valeur en écart entre les 2 fichiers
                    sAdrCol1 = xlRow1.ColumnByName(sNomCol).Address
                    sAdrCol2 = xlRow2.ColumnByName(sNomCol).Address
                    bErreurTrouvee = True
                    pCompteRendu.AjouterLigne
                    pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_NOM_TABLE, Valeur:=pNomTable
                    pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_NOM_COL, Valeur:=sNomCol
                    pCompteRendu.CreerLienHyperTexteComparaison NumeroColonne:=CR_COMPAR_NUM_COL_FIC1_ADRESSE, _
                        Adresse:=pWbClasseur1.FullName, _
                        SousAdresse:="'" & pNomFeuille1 & "'!" & sAdrCol1, _
                        TexteAffiche:=sAdrCol1
                    pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_FIC1_VALEUR, Valeur:=sData1
                    pCompteRendu.CreerLienHyperTexteComparaison NumeroColonne:=CR_COMPAR_NUM_COL_FIC2_ADRESSE, _
                        Adresse:=pWbClasseur2.FullName, _
                        SousAdresse:="'" & pNomFeuille2 & "'!" & sAdrCol2, _
                        TexteAffiche:=sAdrCol2
                    pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_FIC2_VALEUR, Valeur:=sData2
                    pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_COMMENTAIRE, Valeur:="Valeur différente entre les 2 fichiers."
                    ' Si report des modifications dans le classeur 1
                    If ModifierValeur Then
                        With xlRow1.ColumnByName(sNomCol)
                            .Value = xlRow2.ColumnByName(sNomCol).Value
                            If ColorierDifferences Then
                                .Interior.Color = CouleurSurlignage
                            End If
                        End With
                    End If
                End If
            Next IcCol
        Else
            bErreurTrouvee = True
            ' Clé primaire présente dans le fichier 1 et absente du fichier 2
            pCompteRendu.AjouterLigne
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_NOM_TABLE, Valeur:=pNomTable
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_NOM_COL, Valeur:=""
            pCompteRendu.CreerLienHyperTexteComparaison NumeroColonne:=CR_COMPAR_NUM_COL_FIC1_ADRESSE, _
                Adresse:=pWbClasseur1.FullName, _
                SousAdresse:="'" & pNomFeuille1 & "'!$A$" & (IcLig1 + CI_NUMERO_LIGNE_NOM_COLONNE), _
                TexteAffiche:="$A$" & (IcLig1 + CI_NUMERO_LIGNE_NOM_COLONNE)
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_FIC1_VALEUR, Valeur:=vClePrimaire
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_COMMENTAIRE, Valeur:="Clé primaire présente dans le fichier 1 et absente du fichier 2."
            ' Constitue la liste des clés primaires à supprimer pour le réaliser après cette boucle. Si on supprime les lignes ici, le tableau structuré sera décalé et les numéros de lignes
            ' des autres clés primaires dans le dictionnaire ne seront plus corrects.
            If SupprimerLignesSupplementaires Then
                dListeClePrimSuppr(IcLig1) = IcLig1
            End If
        End If
    
    Next vClePrimaire
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Etape 4/4 : Rechercher les clés primaires présentes dans le fichier 2 et absentes du fichier 1.")
    
    ' Pour chaque clé primaire du fichier 2, vérifier si la clé primaire n'existe pas dans le fichier 1 et restituer les écarts
    IcCleFic2 = 0
    IcDernCleFic2 = dClePrimaire2.Count
    For Each vClePrimaire In dClePrimaire2.Keys
        
        ' Réactualiser le formulaire de progression du traitement
        IcCleFic2 = IcCleFic2 + 1
        iProgression = CInt(IcCleFic2 / IcDernCleFic2 * 100)
        If iProgression <> iProgressionPrec Then
            iProgressionPrec = iProgression
            Formulaire.ActualiserTauxProgres (iProgression)
        End If
        
        IcLig2 = dClePrimaire2(vClePrimaire)
        If Not dClePrimaire1.Exists(vClePrimaire) Then
            bErreurTrouvee = True
            ' Clé primaire présente dans le fichier 2 et absente du fichier 1
            pCompteRendu.AjouterLigne
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_NOM_TABLE, Valeur:=pNomTable
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_NOM_COL, Valeur:=""
            pCompteRendu.CreerLienHyperTexteComparaison NumeroColonne:=CR_COMPAR_NUM_COL_FIC2_ADRESSE, _
                Adresse:=pWbClasseur2.FullName, _
                SousAdresse:="'" & pNomFeuille2 & "'!$A$" & (IcLig2 + CI_NUMERO_LIGNE_NOM_COLONNE), _
                TexteAffiche:="$A$" & (IcLig2 + CI_NUMERO_LIGNE_NOM_COLONNE)
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_FIC2_VALEUR, Valeur:=vClePrimaire
            pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_COMMENTAIRE, Valeur:="Clé primaire présente dans le fichier 2 et absente du fichier 1."
            ' Report des nouvelles lignes dans le classeur 1
            If InsererLignesManquantes Then
                ' Ajout d'une nouvelle ligne dans le classeur 1
                Set xlRow1 = ptsTable1.AjouterLigne
                ' Pointer su la ligne en surplus
                Set xlRow2 = ptsTable2.LigneParPosition(IcLig2)
                ' Recopier toutes les colonnes
                For IcCol = 1 To IcDernAutresCol
                    ' Nom de la colonne
                    sNomCol = ListeAutresColonnes.Item(IcCol)
                    With xlRow1.ColumnByName(sNomCol)
                        .Value = xlRow2.ColumnByName(sNomCol).Value
                        If ColorierDifferences Then
                            .Interior.Color = CouleurSurlignage
                        End If
                    End With
                Next IcCol
                For IcCol = 1 To IcDernClePrim
                    ' Nom de la colonne
                    sNomCol = ListeClesPrimaires.Item(IcCol)
                    With xlRow1.ColumnByName(sNomCol)
                        .Value = xlRow2.ColumnByName(sNomCol).Value
                        If ColorierDifferences Then
                            .Interior.Color = CouleurSurlignage
                        End If
                    End With
                Next IcCol
            End If
        End If

    Next vClePrimaire

    ' Suppression des clés primaires présentes dans le fichier 1 et absentes du fichier 2
    If dListeClePrimSuppr.Count > 0 Then
        aListeClePrimSuppr = dListeClePrimSuppr.Keys
        ' Tri par ordre décroissant des numéros de ligne afin de commencer la suppression par le bas de la feuille
        ' Si on supprime depuis le haut de la feuille, les numéros de lignes suivants ne sont plus valides, il faudrait tous les décrémenter du nombre de lignes supprimées au-dessus
        Call TriBulles(aListeClePrimSuppr, Descending)
        For IcListeCleSupp = LBound(aListeClePrimSuppr) To UBound(aListeClePrimSuppr)
            ptsTable1.LigneParPosition(aListeClePrimSuppr(IcListeCleSupp)).Delete
        Next IcListeCleSupp
    End If

    ' Si aucune erreur n'a été trouvée pendant les contrôles
    If Not bErreurTrouvee Then
        pCompteRendu.AjouterLigne
        pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_NOM_TABLE, Valeur:=pNomTable
        pCompteRendu.ModifierColonneComparaison NumeroColonne:=CR_COMPAR_NUM_COL_COMMENTAIRE, Valeur:="Aucune erreur n'a été détectée."
    End If

    ' Ajuster le contenu du tableau structuré
    pCompteRendu.AutoFit

    ' Terminer les classes ouvertes
    Set dClePrimaire1 = Nothing
    Set dClePrimaire2 = Nothing
    Set ListeAutresColonnes = Nothing
    Set ListeClesPrimaires = Nothing
    Set dListeClePrimSuppr = Nothing
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : Class_Terminate
' Rôle      : Libère proprement les objets internes.
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Class_Terminate()
    
    Set pContratInterfaceCSV = Nothing
    Set ptsTable1 = Nothing
    Set ptsTable2 = Nothing
    Set pCompteRendu = Nothing
    
End Sub
