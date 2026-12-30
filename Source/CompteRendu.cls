VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CompteRendu"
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
' |  1.04   | 22/12/2026 | Ajout d'une limite en nombre d'erreurs à cause de la limite de liens par feuille              |
' +---------+------------+-----------------------------------------------------------------------------------------------+
'
' +----------------------------------------------------------------------------------------------------------------------+
' | Module de classe : CompteRendu                                                                                       |
' | Descritpion      : Crée un nouveau classeur qui contiendra le compte-rendu d'exécution d'une fonctionnalité :        |
' |                    exporter, importer, comparer, vérifier.                                                           |
' |                    Le compte-rendu est écrit dans un tableau structuré, avec des colonnes adaptées à chaque type de  |
' |                    CR. Des lignes peuvent être ajoutées au CR, puis les colonnes modifiées avec création de liens    |
' |                    vers des fichiers externes.                                                                       |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Nom                            | Type               | Description                                                    |
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | NomClasseur1                   | string             | Nom du premier classeur de travail                             |
' | NomClasseur2                   | string             | Nom du deuxième classeur de travail (si comparaison)           |
' | CompteRenduType                | string             | Type du compte-rendu à écrire                                  |
' +--------------------------------+--------------------+----------------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | AutoFit                        | Ajuste la largeur des colonnes du compte-rendu                                      |
' | AjouterLigne                   | Ajoute une nouvelle ligne dans le compte-rendu                                      |
' | CreerCompteRenduComparaison    | Créer le tableau structuré avec le compte-rendu de comparaison                      |
' | ModifierColonneComparaison     | Mettre-à-jour une colonne de la ligne active du compte-rendu de comparaison         |
' | CreerLienHyperTexteComparaison | Créer un lien hypertexte dans une colonne de la ligne active du compte-rendu        |
' | CreerCompteRenduVerification   | Créer le tableau structuré qui contient le compte-rendu de vérification             |
' | ModifierColonneVerification    | Mettre-à-jour une colonne de la ligne active du compte-rendu de vérification        |
' | CreerLienHyperTexteVerification| Créer un lien hypertexte dans une colonne de la ligne active du compte-rendu        |
' | CreerCompteRenduExportation    | Créer le tableau structuré qui contient le compte-rendu d'exportation               |
' | ModifierColonneExportation     | Mettre-à-jour une colonne de la ligne active du compte-rendu d'exportation          |
' | CreerLienHyperTexteExportation | Créer un lien hypertexte dans une colonne de la ligne active du compte-rendu        |
' +--------------------------------+-------------------------------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -200   | Le nom du classeur n'est pas renseigné.                                                                     |
' | -201   | Le nom du classeur n'est pas renseigné.                                                                     |
' | -202   | Le type de compte-rendu est invalide.                                                                       |
' | -203   | Le type de compte-rendu est invalide pour cette méthode.                                                    |
' | -204   | Le type de compte-rendu est invalide pour cette méthode.                                                    |
' | -205   | Le type de compte-rendu est invalide pour cette méthode.                                                    |
' | -206   | Le type de compte-rendu est invalide pour cette méthode.                                                    |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text
Option Base 1

'-------------------------------------------------------------------------------------------------------------------------
' Enum du type de compte-rendu à générer
'-------------------------------------------------------------------------------------------------------------------------
Public Enum CompteRenduType
    CR_TYPE_COMPARAISON = 1
    CR_TYPE_VERIFICATION = 2
    CR_TYPE_IMPORTATION = 3
    CR_TYPE_EXPORTATION = 4
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Colonnes utilsées pour le compte-rendu de comparaison
'-------------------------------------------------------------------------------------------------------------------------
Public Enum NumColCRComparaison
    CR_COMPAR_NUM_COL_NOM_TABLE = 1
    CR_COMPAR_NUM_COL_NOM_COL = 2
    CR_COMPAR_NUM_COL_FIC1_ADRESSE = 3
    CR_COMPAR_NUM_COL_FIC1_VALEUR = 4
    CR_COMPAR_NUM_COL_FIC2_ADRESSE = 5
    CR_COMPAR_NUM_COL_FIC2_VALEUR = 6
    CR_COMPAR_NUM_COL_COMMENTAIRE = 7
End Enum
Const CR_COMPAR_NBRE_COL = 7

'-------------------------------------------------------------------------------------------------------------------------
' Colonnes pour le nom des fichiers dans le compte-rendu de comparaison
Const CR_COMPAR_NUM_COL_FIC_LIB_NOM_CLASSEUR = 1
Const CR_COMPAR_NUM_COL_FIC_NOM_CLASSEUR = 2

'-------------------------------------------------------------------------------------------------------------------------
' Colonnes utilsées pour le compte-rendu de vérification
'-------------------------------------------------------------------------------------------------------------------------
Public Enum NumColCRVerification
    CR_VERIF_NUM_COL_NOM_TABLE = 1
    CR_VERIF_NUM_COL_NOM_COL = 2
    CR_VERIF_NUM_COL_ADRESSE = 3
    CR_VERIF_NUM_COL_ADRESSE2 = 4
    CR_VERIF_NUM_COL_VALEUR = 5
    CR_VERIF_NUM_COL_DESCRIPTION = 6
End Enum
Const CR_VERIF_NBRE_COL = 6

'-------------------------------------------------------------------------------------------------------------------------
' Colonnes utilsées pour le compte-rendu d'exportation
'-------------------------------------------------------------------------------------------------------------------------
Public Enum NumColCRExportation
    CR_EXPORT_NUM_COL_NOM_TABLE = 1
    CR_EXPORT_NUM_COL_NOM_COL = 2
    CR_EXPORT_NUM_COL_ADRESSE = 3
    CR_EXPORT_NUM_COL_ADRESSE2 = 4
    CR_EXPORT_NUM_COL_VALEUR = 5
    CR_EXPORT_NUM_COL_DESCRIPTION = 6
End Enum
Const CR_EXPORT_NBRE_COL = 6

'-------------------------------------------------------------------------------------------------------------------------
' Colonnes utilsées pour le compte-rendu d'importation
'-------------------------------------------------------------------------------------------------------------------------
Public Enum NumColCRImportation
    CR_IMPORT_NUM_COL_NOM_TABLE = 1
    CR_IMPORT_NUM_COL_NOM_COL = 2
    CR_IMPORT_NUM_COL_NUM_LIG = 3
    CR_IMPORT_NUM_COL_DESCRIPTION = 4
End Enum
Const CR_IMPORT_NBRE_COL = 4

'-------------------------------------------------------------------------------------------------------------------------
' Nom du tableau structuré qui contient le compte-rendu du traitement
Const NOM_TAB_STRUCT_COMPTE_RENDU = "CompteRendu"
' Nom de l'onglet qui contient le compte-rendu
Const NOM_ONGLET_COMPTE_RENDU = "Compte-rendu"
' 1ère ligne du compte-rendu
Const CR_NUM_LIG_COMPTE_RENDU = 2
' Ligne du traitement
Const CR_NUM_LIG_LIB_TRAITEMENT = 1

'-------------------------------------------------------------------------------------------------------------------------
' Classeur qui contient le rapport de comparaison
Private pwbClasseurRapport As Workbook
Private pwsFeuilleRapport As Worksheet
' Type de compte-rendu (comparaison, vérification, etc)
Private pCompteRenduType As CompteRenduType
' Ligne du tableau structuré
Private pLigneCompteRendu As TS_Ligne
Private pNbreColCR As Long
' Tableau structuré du compte-rendu
Private ptsCompteRendu As TS_Tableau
' Nom des classeurs qui contiennent la table à comparer
Private pNomClasseur1 As String
Private pNomClasseur2 As String
' Nombre d'erreurs
Private pNbreErreurs As Long

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomClasseur1
' Rôle      : Nom du classeur source (pour le CR)
' Paramètre : NomClasseur (string)
' Erreurs   : -200 nom du classeur non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomClasseur1(NomClasseur As String)
    
    If Trim$(NomClasseur) = "" Then
        Err.Raise -200, "CompteRendu.NomClasseur1", "Le nom du classeur n'est pas renseigné."
    Else
        pNomClasseur1 = NomClasseur
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomClasseur2
' Rôle      : Nom du 2ème classeur source si le CR concerne une comparaison
' Paramètre : NomClasseur (string)
' Erreurs   : -201 nom du classeur non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomClasseur2(NomClasseur As String)
    
    If Trim$(NomClasseur) = "" Then
        Err.Raise -201, "CompteRendu.NomClasseur2", "Le nom du classeur n'est pas renseigné."
    Else
        pNomClasseur2 = NomClasseur
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : CompteRenduType
' Rôle      : type de compte-rendu (vérification, exportation, comparaison)
' Paramètre : TypeCR (CompteRenduType)
' Erreurs   : -202 Type de compte-rendu invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let CompteRenduType(TypeCR As CompteRenduType)
    
    If TypeCR = CR_TYPE_COMPARAISON Or TypeCR = CR_TYPE_EXPORTATION Or TypeCR = CR_TYPE_IMPORTATION Or TypeCR = CR_TYPE_VERIFICATION Then
        pCompteRenduType = TypeCR
    Else
        Err.Raise -202, "CompteRendu.CompteRenduType", "Le type de compte-rendu est invalide."
    End If
    
End Property

Property Get CompteRenduType() As CompteRenduType
    
    CompteRenduType = pCompteRenduType
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : AutoFit
' Rôle      : Ajuste les colonnes du compte-rendu au contenu
' Résultat  : Ajustement en largeur des colonnes du tableau structuré avec le CR
'-------------------------------------------------------------------------------------------------------------------------
Public Sub AutoFit()
    
    ptsCompteRendu.AutoFit
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : AjouterLigne
' Rôle      : Ajoute une nouvelle ligne dans le tableau structuré du compte-rendu
' Résultat  : Nouvelle ligne en fin de compte-rendu
'-------------------------------------------------------------------------------------------------------------------------
Public Sub AjouterLigne()

    ' Excel est limité à 65530 lines hypertexte par classeur
    If pNbreErreurs > 65000 Then
        Err.Raise -207, "CompteRendu.AjouterLigne", "Trop d'erreurs ont été détectées, le traitement est arrêté."
    End If
    Set pLigneCompteRendu = ptsCompteRendu.AjouterLigne
    pNbreErreurs = pNbreErreurs + 1
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : CreerCompteRenduComparaison
' Rôle      : Crée le tableau structuré qui va contenir le compte-rendu
' Propriétés obligatoires :
'   - TypeCR
' Paramètre : NomClasseur1 (string)
'             NomClasseur2 (string)
' Résultat  : Tableau structuré créé avec les noms des colonnes du CR
' Erreurs   : -203 type de CR non défini
'-------------------------------------------------------------------------------------------------------------------------
Public Sub CreerCompteRenduComparaison(NomClasseur1 As String, NomClasseur2 As String)
    
    ' Ligne du rapport à écrire
    Dim IcLigRapport As Long
    
    Select Case True
        ' Vérifier que les paramètres obligatoires sont renseignés
        Case pCompteRenduType <> CR_TYPE_COMPARAISON
            Err.Raise -203, "CompteRendu.CreerCompteRendu", "Le type de compte-rendu est invalide pour cette méthode."
        ' Créer le classeur de rapport s'il n'existe pas déjà
        Case pwbClasseurRapport Is Nothing
            Set pwbClasseurRapport = Workbooks.Add
            ' Renommer la première feuille du classeur
            Set pwsFeuilleRapport = pwbClasseurRapport.Worksheets(1)
            pwsFeuilleRapport.Name = NOM_ONGLET_COMPTE_RENDU
            pwsFeuilleRapport.Cells(CR_NUM_LIG_LIB_TRAITEMENT, 1).Value = "Compte-rendu de comapraison de 2 fichiers"
            ' Nombre de colonnes dans le tableau structuré
            pNbreColCR = CR_COMPAR_NBRE_COL
            ' Ajout des noms des classeurs comparés dans les 2 premières lignes
            IcLigRapport = CR_NUM_LIG_COMPTE_RENDU
            pwsFeuilleRapport.Cells(IcLigRapport, CR_COMPAR_NUM_COL_FIC_LIB_NOM_CLASSEUR).Value = "Nom du classeur 1"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_COMPAR_NUM_COL_FIC_NOM_CLASSEUR).Value = NomClasseur1
            IcLigRapport = 1 + IcLigRapport
            pwsFeuilleRapport.Cells(IcLigRapport, CR_COMPAR_NUM_COL_FIC_LIB_NOM_CLASSEUR).Value = "Nom du classeur 2"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_COMPAR_NUM_COL_FIC_NOM_CLASSEUR).Value = NomClasseur2
            ' Création de l'en-tête du compte-rendu de la comparaison
            IcLigRapport = 1 + IcLigRapport
            pwsFeuilleRapport.Cells(IcLigRapport, CR_COMPAR_NUM_COL_NOM_TABLE).Value = "Nom de la table"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_COMPAR_NUM_COL_NOM_COL).Value = "Nom de la colonne"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_COMPAR_NUM_COL_FIC1_ADRESSE).Value = "Classeur 1 : Adresse"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_COMPAR_NUM_COL_FIC1_VALEUR).Value = "Classeur 1 : Valeur"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_COMPAR_NUM_COL_FIC2_ADRESSE).Value = "Classeur 2 : Adresse"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_COMPAR_NUM_COL_FIC2_VALEUR).Value = "Classeur 2 : Valeur"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_COMPAR_NUM_COL_COMMENTAIRE).Value = "Commentaire"
            ' Création d'un tableau structuré afin de contenir le compte-rendu
            Call CreerTS(pwsFeuilleRapport, IcLigRapport, pNbreColCR, NOM_TAB_STRUCT_COMPTE_RENDU)
    End Select
    
    ' Instancier le tableau structuré qui contient le compte-rendu
    If ptsCompteRendu Is Nothing Then
        Set ptsCompteRendu = New TS_Tableau
        ptsCompteRendu.Init NOM_TAB_STRUCT_COMPTE_RENDU, "", pwbClasseurRapport
    Else
        ptsCompteRendu.Init NOM_TAB_STRUCT_COMPTE_RENDU, "", pwbClasseurRapport
    End If
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ModifierColonneComparaison
' Rôle      : Modifie le contenu d'une colonne du CR
' Paramètre : NumeroColonne (NumColCRComparaison)
'             Valeur (variant)
' Résultat  : La colonne est mise à jour avec la valeur en paramètre
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ModifierColonneComparaison(NumeroColonne As NumColCRComparaison, Valeur As Variant)

    pLigneCompteRendu.ColumnByPosition(NumeroColonne).Value = Valeur
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : CreerLienHyperTexteComparaison
' Rôle      : Crée un lien hypertexte dans une colonne du tableau structuré de comparaison
' Paramètre : NumeroColonne (NumColCRComparaison)
'             Adresse (string)
'             SousAdresse (string)
'             TexteAffiche (string)
' Résultat  : Lien hypertexte créé dans la colonne et pointant sur l'adresse indiquée
'-------------------------------------------------------------------------------------------------------------------------
Public Sub CreerLienHyperTexteComparaison(NumeroColonne As NumColCRComparaison, Adresse As String, SousAdresse As String, TexteAffiche As String)

    pLigneCompteRendu.ColumnByPosition(NumeroColonne).Hyperlinks.Add Anchor:=pLigneCompteRendu.ColumnByPosition(NumeroColonne), Address:=Adresse, SubAddress:=SousAdresse, TextToDisplay:=TexteAffiche
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : CreerCompteRenduVerification
' Rôle      : Crée le tableau structuré qui va contenir le compte-rendu
' Propriétés obligatoires :
'   - TypeCR
' Paramètre : NomClasseur1 (string)
'             NomClasseur2 (string)
' Résultat  : Tableau structuré créé avec les noms des colonnes du CR
' Erreurs   : -204 type de CR non défini
'-------------------------------------------------------------------------------------------------------------------------
Public Sub CreerCompteRenduVerification()
    
    ' Ligne du rapport à écrire
    Dim IcLigRapport As Long
    
    Select Case True
        ' Vérifier que les paramètres obligatoires sont renseignés
        Case pCompteRenduType <> CR_TYPE_VERIFICATION
            Err.Raise -204, "CompteRendu.CreerCompteRendu", "Le type de compte-rendu est invalide pour cette méthode."
        ' Créer le classeur de rapport s'il n'existe pas déjà
        Case pwbClasseurRapport Is Nothing
            Set pwbClasseurRapport = Workbooks.Add
            ' Renommer la première feuille du classeur
            Set pwsFeuilleRapport = pwbClasseurRapport.Worksheets(1)
            pwsFeuilleRapport.Name = NOM_ONGLET_COMPTE_RENDU
            pwsFeuilleRapport.Cells(CR_NUM_LIG_LIB_TRAITEMENT, 1).Value = "Compte-rendu de vérification d'une table"
            ' Nombre de colonnes dans le tableau structuré
            pNbreColCR = CR_VERIF_NBRE_COL
            ' Ajout des intitulés des colonnnes
            IcLigRapport = CR_NUM_LIG_COMPTE_RENDU
            pwsFeuilleRapport.Cells(IcLigRapport, CR_VERIF_NUM_COL_NOM_TABLE).Value = "Nom de la table"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_VERIF_NUM_COL_ADRESSE).Value = "Adresse"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_VERIF_NUM_COL_ADRESSE2).Value = "Adresse 2"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_VERIF_NUM_COL_NOM_COL).Value = "Nom de la colonne"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_VERIF_NUM_COL_VALEUR).Value = "Valeur"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_VERIF_NUM_COL_DESCRIPTION).Value = "Description"
            ' Création d'un tableau structuré afin de contenir le compte-rendu
            Call CreerTS(pwsFeuilleRapport, IcLigRapport, pNbreColCR, NOM_TAB_STRUCT_COMPTE_RENDU)
    End Select
    
    ' Instancier le tableau structuré qui contient le compte-rendu
    If ptsCompteRendu Is Nothing Then
        Set ptsCompteRendu = New TS_Tableau
        ptsCompteRendu.Init NOM_TAB_STRUCT_COMPTE_RENDU, "", pwbClasseurRapport
    Else
        ptsCompteRendu.Init NOM_TAB_STRUCT_COMPTE_RENDU, "", pwbClasseurRapport
    End If
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ModifierColonneVerification
' Rôle      : Modifie le contenu d'une colonne du CR
' Paramètre : NumeroColonne (NumColCRVerification)
'             Valeur (variant)
' Résultat  : La colonne est mise à jour avec la valeur en paramètre
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ModifierColonneVerification(NumeroColonne As NumColCRVerification, Valeur As Variant)

    pLigneCompteRendu.ColumnByPosition(NumeroColonne).Value = Valeur
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : CreerLienHyperTexteVerification
' Rôle      : Crée un lien hypertexte dans une colonne du tableau structuré de Verification
' Paramètre : NumeroColonne (NumColCRVerification)
'             Adresse (string)
'             SousAdresse (string)
'             TexteAffiche (string)
' Résultat  : Lien hypertexte créé dans la colonne et pointant sur l'adresse indiquée
'-------------------------------------------------------------------------------------------------------------------------
Public Sub CreerLienHyperTexteVerification(NumeroColonne As NumColCRVerification, Adresse As String, SousAdresse As String, TexteAffiche As String)

    pLigneCompteRendu.ColumnByPosition(NumeroColonne).Hyperlinks.Add Anchor:=pLigneCompteRendu.ColumnByPosition(NumeroColonne), Address:=Adresse, SubAddress:=SousAdresse, TextToDisplay:=TexteAffiche
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : CreerCompteRenduExportation
' Rôle      : Crée le tableau structuré qui va contenir le compte-rendu
' Propriétés obligatoires :
'   - TypeCR
' Paramètre : NomClasseur1 (string)
'             NomClasseur2 (string)
' Résultat  : Tableau structuré créé avec les noms des colonnes du CR
' Erreurs   : -205 type de CR non défini
'-------------------------------------------------------------------------------------------------------------------------
Public Sub CreerCompteRenduExportation()
    
    ' Ligne du rapport à écrire
    Dim IcLigRapport As Long
    
    Select Case True
        ' Vérifier que les paramètres obligatoires sont renseignés
        Case pCompteRenduType <> CR_TYPE_EXPORTATION
            Err.Raise -205, "CompteRendu.CreerCompteRendu", "Le type de compte-rendu est invalide pour cette méthode."
        ' Créer le classeur de rapport s'il n'existe pas déjà
        Case pwbClasseurRapport Is Nothing
            Set pwbClasseurRapport = Workbooks.Add
            ' Renommer la première feuille du classeur
            Set pwsFeuilleRapport = pwbClasseurRapport.Worksheets(1)
            pwsFeuilleRapport.Name = NOM_ONGLET_COMPTE_RENDU
            pwsFeuilleRapport.Cells(CR_NUM_LIG_LIB_TRAITEMENT, 1).Value = "Compte-rendu d'exportation d'une table"
            ' Nombre de colonnes dans le tableau structuré
            pNbreColCR = CR_EXPORT_NBRE_COL
            ' Ajout des intitulés des colonnnes
            IcLigRapport = CR_NUM_LIG_COMPTE_RENDU
            pwsFeuilleRapport.Cells(IcLigRapport, CR_EXPORT_NUM_COL_NOM_TABLE).Value = "Nom de la table"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_EXPORT_NUM_COL_ADRESSE).Value = "Numéro de ligne"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_EXPORT_NUM_COL_NOM_COL).Value = "Nom de la colonne"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_EXPORT_NUM_COL_VALEUR).Value = "Valeur"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_EXPORT_NUM_COL_DESCRIPTION).Value = "Description"
            ' Création d'un tableau structuré afin de contenir le compte-rendu
            Call CreerTS(pwsFeuilleRapport, IcLigRapport, pNbreColCR, NOM_TAB_STRUCT_COMPTE_RENDU)
    End Select
    
    ' Instancier le tableau structuré qui contient le compte-rendu
    If ptsCompteRendu Is Nothing Then
        Set ptsCompteRendu = New TS_Tableau
        ptsCompteRendu.Init NOM_TAB_STRUCT_COMPTE_RENDU, "", pwbClasseurRapport
    Else
        ptsCompteRendu.Init NOM_TAB_STRUCT_COMPTE_RENDU, "", pwbClasseurRapport
    End If
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ModifierColonneExportation
' Rôle      : Modifie le contenu d'une colonne du CR
' Paramètre : NumeroColonne (NumColCRExportation)
'             Valeur (variant)
' Résultat  : La colonne est mise à jour avec la valeur en paramètre
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ModifierColonneExportation(NumeroColonne As NumColCRExportation, Valeur As Variant)

    pLigneCompteRendu.ColumnByPosition(NumeroColonne).Value = Valeur
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : CreerLienHyperTexteExportation
' Rôle      : Crée un lien hypertexte dans une colonne du tableau structuré d'exportation
' Paramètre : NumeroColonne (NumColCRExportation)
'             Adresse (string)
'             SousAdresse (string)
'             TexteAffiche (string)
' Résultat  : Lien hypertexte créé dans la colonne et pointant sur l'adresse indiquée
'-------------------------------------------------------------------------------------------------------------------------
Public Sub CreerLienHyperTexteExportation(NumeroColonne As NumColCRExportation, Adresse As String, SousAdresse As String, TexteAffiche As String)

    pLigneCompteRendu.ColumnByPosition(NumeroColonne).Hyperlinks.Add Anchor:=pLigneCompteRendu.ColumnByPosition(NumeroColonne), Address:=Adresse, SubAddress:=SousAdresse, TextToDisplay:=TexteAffiche
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : CreerCompteRenduImportation
' Rôle      : Crée le tableau structuré qui va contenir le compte-rendu
' Propriétés obligatoires :
'   - TypeCR
' Paramètre : NomClasseur1 (string)
'             NomClasseur2 (string)
' Résultat  : Tableau structuré créé avec les noms des colonnes du CR
' Erreurs   : -206 type de CR non défini
'-------------------------------------------------------------------------------------------------------------------------
Public Sub CreerCompteRenduImportation()
    
    ' Ligne du rapport à écrire
    Dim IcLigRapport As Long
    
    Select Case True
        ' Vérifier que les paramètres obligatoires sont renseignés
        Case pCompteRenduType <> CR_TYPE_IMPORTATION
            Err.Raise -206, "CompteRendu.CreerCompteRendu", "Le type de compte-rendu est invalide pour cette méthode."
        ' Créer le classeur de rapport s'il n'existe pas déjà
        Case pwbClasseurRapport Is Nothing
            Set pwbClasseurRapport = Workbooks.Add
            ' Renommer la première feuille du classeur
            Set pwsFeuilleRapport = pwbClasseurRapport.Worksheets(1)
            pwsFeuilleRapport.Name = NOM_ONGLET_COMPTE_RENDU
            pwsFeuilleRapport.Cells(CR_NUM_LIG_LIB_TRAITEMENT, 1).Value = "Compte-rendu d'importation d'une table"
            ' Nombre de colonnes dans le tableau structuré
            pNbreColCR = CR_IMPORT_NBRE_COL
            ' Ajout des intitulés des colonnnes
            IcLigRapport = CR_NUM_LIG_COMPTE_RENDU
            pwsFeuilleRapport.Cells(IcLigRapport, CR_IMPORT_NUM_COL_NOM_TABLE).Value = "Nom de la table"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_IMPORT_NUM_COL_NUM_LIG).Value = "Numéro de ligne"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_IMPORT_NUM_COL_NOM_COL).Value = "Nom de la colonne"
            pwsFeuilleRapport.Cells(IcLigRapport, CR_IMPORT_NUM_COL_DESCRIPTION).Value = "Description"
            ' Création d'un tableau structuré afin de contenir le compte-rendu
            Call CreerTS(pwsFeuilleRapport, IcLigRapport, pNbreColCR, NOM_TAB_STRUCT_COMPTE_RENDU)
    End Select
    
    ' Instancier le tableau structuré qui contient le compte-rendu
    If ptsCompteRendu Is Nothing Then
        Set ptsCompteRendu = New TS_Tableau
        ptsCompteRendu.Init NOM_TAB_STRUCT_COMPTE_RENDU, "", pwbClasseurRapport
    Else
        ptsCompteRendu.Init NOM_TAB_STRUCT_COMPTE_RENDU, "", pwbClasseurRapport
    End If
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ModifierColonneIMportation
' Rôle      : Modifie le contenu d'une colonne du CR
' Paramètre : NumeroColonne (NumColCRImportation)
'             Valeur (variant)
' Résultat  : La colonne est mise à jour avec la valeur en paramètre
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ModifierColonneImportation(NumeroColonne As NumColCRImportation, Valeur As Variant)

    pLigneCompteRendu.ColumnByPosition(NumeroColonne).Value = Valeur
    
End Sub

Private Sub Class_Initialize()
    
    pNbreErreurs = 0

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : Class_Terminate
' Rôle      : Libère proprement les objets internes.
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Class_Terminate()
    
    Set pLigneCompteRendu = Nothing
    Set ptsCompteRendu = Nothing
    
End Sub
