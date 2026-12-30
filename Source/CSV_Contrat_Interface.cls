VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CSV_Contrat_Interface"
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
' |  1.02   | 19/12/2026 | Correctif : gestion des indicateurs de texte à doubler lors de l'exportation                  |
' |  1.04   | 22/12/2026 | Correctif : gestion normalisée deu séparateur de décimales                                    |
' |         | 25/12/2026 | Gestion des BigInt : 2 choix possibles, numérique ou texte (à utiliser si plus de 19 chiffres)|
' |         |            | Une clé primaire ne peut pas être Null.                                                       |
' +---------+------------+-----------------------------------------------------------------------------------------------+
'
' +----------------------------------------------------------------------------------------------------------------------+
' | Module de classe : CSV_Contrat_Interface                                                                             |
' | Descritpion      : Gestion du contrat d'interface pour les fichiers CSV                                              |
' |                    Le contrat d'interface contient la liste des tables et des caractéristiques des colonnes.         |
' |                    Il permet de vérifier le format des données d'une colonne, et de convertir cette donnée entre     |
' |                    différents formats (Excel, CSV).                                                                  |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+-------------------------+-----------------------------------------------------------+
' | Nom                            | Type                    | Description                                               |
' +--------------------------------+-------------------------+-----------------------------------------------------------+
' | NombreColonnes                 | Long                    | Nombres de colonnes                                       |
' | Classeur                       | Workbook                | Classeur avec le contrat d'interface                      |
' | IndicateurTexte                | IndicateurTexteEnum     | Indicateur de texte CSV                                   |
' | NomTable                       | String                  | Nom de la table                                           |
' | NomTableauStructureCI          | String                  | Nom du tableau structuré avec le CI                       |
' | SeparateurCsv                  | SeparateurCsvEnum       | Séparateur du fichier CSV                                 |
' | SeparateurCsvAutre             | String                  | Autre séparateur du fichier CSV                           |
' | SeparateurDecimales            | SeparateurDecimalesEnum | Séparateur des décimales (nombres)                        |
' | SeparDecimalesHorodatage       | SeparateurDecimalesEnum | Séparateur des décimales (horodatage)                     |
' | SupprimerEspacesInutilesDroite | Boolean                 | Supprimer les espaces inutiles à droite                   |
' | SupprimerEspacesInutilesGauche | Boolean                 | Supprimer les espaces inutiles à gauche                   |
' +--------------------------------+-------------------------+-----------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | NomColonneExiste               | Vérifie si une colonne existe dans le CI                                            |
' | ListeColonnes                  | Retourne la liste des colonnes d'une table                                          |
' | ListeClesPrimaires             | Retourne la liste des colonnes qui constituent la clé primaire                      |
' | ListeAutresColonnes            | Retourne la liste des colonnes qui ne constituent pas la clé primaire               |
' | ConvertirDonneeVersExcel       | Convertit une donnée issu d'un fichier CSV vers le format Excel                     |
' | ConvertirDonneeVersCsv         | Convertit une donnée d'Excel vers le format CSV équivalent                          |
' +--------------------------------+-------------------------------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -500   | Le classeur de travail est obligatoire.                                                                     |
' | -501   | Le nom de la table est obligatoire.                                                                         |
' | -502   | Le classeur de travail est obligatoire.                                                                     |
' | -503   | Le nom du contrat d'interface est obligatoire.                                                              |
' | -504   | Structure de la table & NomTable & non trouvée dans l'onglet                                                |
' | -505   | Contrat d'interface incorrect, table ou clé étrangère non renseignée pour la colonne & Colonne.Nom          |
' | -506   | Valeur entière attendue                                                                                     |
' | -507   | Une clé primaire & Colonne.Nom & ne peut pas être Null.                                                     |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

' Gestion des types de données Bigint : Excel ne gère pas correctement les nombres avec plus de 19 chiffres en raison d'une perte de précision.
' Si le projet nécessite des nombres très grands alors le format Texte "@" doit être utilisé au lieu du format numérique "0".
' Choisir le format adéquat entre les 2 valeurs ci-dessous.
' Const IMPORT_BIGINT_FORMAT_AFFICHAGE = "@"
Const IMPORT_BIGINT_FORMAT_AFFICHAGE = "0"

Private Enum PrecisionTSEnum
    SECONDE = 0
    MILLI_SECONDE = 3
    MICRO_SECONDE = 6
End Enum

' Classeur de travail
Private pWbClasseur As Workbook
' Nom du tableau structuré qui contient le contrat d'interface
Private pNomTableauStructCI As String
' Structure de la table
Private pStructTable As Dictionary
' Liste des colonnes de la table
Private pListeColonnes As Collection
' Liste des colonnes qui constituent la clé primaire
Private pListeClesPrimaires As Collection
' Liste des colonnes qui ne constituent pas la clé primaire
Private pListeAutresColonnes As Collection

' Caractéristiques d'un fichier CSV
Private CSV_Caracteristiques As CSV_Caracteristiques

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurCsv
' Rôle      : Séparateur du fichier CSV
' Paramètre : SeparateurCsv (SeparateurCsvEnum)
' Erreurs   : -255 Separateur invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparateurCSV(SeparateurCSV As SeparateurCsvEnum)

    CSV_Caracteristiques.SeparateurCSV = SeparateurCSV

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurCsvAutre
' Rôle      : Séparateur du fichier CSV
' Paramètre : SeparateurCsvAutre (string)
' Erreurs   : -256 autre séparateur CSV non renseigné
'             -257 le type de séparateur CSV n'est pas "Autre"
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparateurCsvAutre(SeparateurCsvAutre As String)

    CSV_Caracteristiques.SeparateurCsvAutre = SeparateurCsvAutre
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurDecimales
' Rôle      : Séparateur des décimales des nombres
' Paramètre : SeparateurDecimales (SeparateurDecimalesEnum)
' Erreurs   : -259 séparateur de décimales invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparateurDecimales(SeparateurDecimales As SeparateurDecimalesEnum)

    CSV_Caracteristiques.SeparateurDecimales = SeparateurDecimales
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparDecimalesHorodatage
' Rôle      : Séparateur des décimales des nombres
' Paramètre : SeparDecimalesHorodatage (SeparateurDecimalesEnum)
' Erreurs   : -260 séparateur de décimales invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparDecimalesHorodatage(SeparDecimalesHorodatage As SeparateurDecimalesEnum)

    CSV_Caracteristiques.SeparDecimalesHorodatage = SeparDecimalesHorodatage
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : IndicateurTexte
' Rôle      : Indicateur de texte CSV
' Paramètre : IndicateurTexte (IndicateurTexteEnum)
' Erreurs   : -261 indicateur de texte invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let IndicateurTexte(IndicateurTexte As IndicateurTexteEnum)

    CSV_Caracteristiques.IndicateurTexte = IndicateurTexte
        
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SupprimerEspacesInutilesGauche
' Rôle      : Suppression des espaces inutiles à gauche
' Paramètre : SupprimerEspacesInutilesGauche  (boolean)
'-------------------------------------------------------------------------------------------------------------------------
Property Let SupprimerEspacesInutilesGauche(SupprimerEspacesInutilesGauche As Boolean)

    CSV_Caracteristiques.SupprimerEspacesInutilesGauche = SupprimerEspacesInutilesGauche

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SupprimerEspacesInutilesDroite
' Rôle      : Suppression des espaces inutiles à droite
' Paramètre : SupprimerEspacesInutilesDroite (Boolean)
'-------------------------------------------------------------------------------------------------------------------------
Property Let SupprimerEspacesInutilesDroite(SupprimerEspacesInutilesDroite As Boolean)
    
    CSV_Caracteristiques.SupprimerEspacesInutilesDroite = SupprimerEspacesInutilesDroite

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Classeur
' Rôle      : Nom du classeur avec le contrat d'interface
' Paramètre : Classeur (workbook)
'-------------------------------------------------------------------------------------------------------------------------
Property Let Classeur(Classeur As Workbook)

    Set pWbClasseur = Classeur
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomTableauStructureCI
' Rôle      : Nom du tableau structuré qui contient le contrat d'interface
' Paramètre : NomTableauCI (String)
' Erreurs   : -500 Classeur non défini
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomTableauStructureCI(NomTableauCI As String)
    
    If pWbClasseur Is Nothing Then
        Err.Raise -500, "CSV_Contrat_Interface.NomTableauStructureCI", "Le classeur de travail est obligatoire."
    Else
        ' La vérification du nom du contrat d'interface est réalisée lors de la définition du nom de la table
        pNomTableauStructCI = NomTableauCI
    End If

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomTable
' Rôle      : Nom de la table
' Paramètre : NomTable (string)
' Erreurs   : -501 Nom de la table non renseigné
'             -502 Classeur non défini
'             -504 table absente du contrat d'interface
'             -503 Nom du contrat d'interface non renseigné
'             -504 Structure de la table & NomTable & non trouvée dans l'onglet & Worksheet.Name
'             -507 Une clé primaire & Colonne.Nom & ne peut pas être Null.
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomTable(NomTable As String)
    
    Dim xlRowCItable As TS_Ligne, Colonne As CSV_Colonne
    Dim tsContratInterface As TS_Tableau
    
    ' Contrôle des informations obligatoires
    If Trim$(NomTable) = "" Then
        Err.Raise -501, "CSV_Contrat_Interface.NomTable", "Le nom de la table est obligatoire."
    End If
    If pWbClasseur Is Nothing Then
        Err.Raise -502, "CSV_Contrat_Interface.NomTable", "Le classeur de travail est obligatoire."
    End If
    If pNomTableauStructCI = "" Then
        Err.Raise -503, "CSV_Contrat_Interface.NomTable", "Le nom du contrat d'interface est obligatoire."
    End If
    
    ' Nouveau tableau structuré qui contient le contrat d'interface
    Set tsContratInterface = New TS_Tableau
    tsContratInterface.Init pNomTableauStructCI, TS_CTR_INTERFACE_NOM_TABLE, pWbClasseur, TS_CTR_INTERFACE_NOM_FEUILLE
    
    ' Pointer sur la première ligne de la table
    Set xlRowCItable = tsContratInterface.PremiereLigneParIndex(NomTable)
    If tsContratInterface.FinRechercheParIndex Then
        Err.Raise -504, "CSV_Contrat_Interface.NomTable", "Structure de la table " & NomTable & " non trouvée dans l'onglet """ & Range(pNomTableauStructCI).Worksheet.Name & """"
    End If
    
    ' Supprimer les objets précédents
    Set pStructTable = Nothing
    Set pListeColonnes = Nothing
    Set pListeClesPrimaires = Nothing
    Set pListeAutresColonnes = Nothing
    ' Créer le dictionnaire avec la structure de la table
    Set pStructTable = New Dictionary
    Set pListeColonnes = New Collection
    Set pListeClesPrimaires = New Collection
    Set pListeAutresColonnes = New Collection
    
    ' Parcourir tous les attributs de la table
    While Not tsContratInterface.FinRechercheParIndex
    
        ' Créer une nouvelle colonne
        Set Colonne = New CSV_Colonne
        ' Nom de la colonne
        Colonne.Nom = Trim$(xlRowCItable.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT).Value)
        ' Type de données (int, char,etc)
        Colonne.DataTypeStr = Trim$(xlRowCItable.ColumnByName(TS_CTR_INTERFACE_TYPE_DONNEES).Value)
        ' Longueur de l'attribut (si le type de données le permet, e.g. char, decimal)
        Colonne.LongueurAttribut = Trim$(xlRowCItable.ColumnByName(TS_CTR_INTERFACE_LONGUEUR).Value)
        ' La colonne fait partie de la clé primaire ?
        Colonne.ClePrimaire = IIf(StrComp(Trim$(xlRowCItable.ColumnByName(TS_CTR_INTERFACE_CLE_PRIMAIRE).Value), FORM_CHOIX_OUI) = 0, True, False)
        ' La colonne peut être Null ?
        Colonne.EstNull = IIf(StrComp(Trim$(xlRowCItable.ColumnByName(TS_CTR_INTERFACE_NULL).Value), FORM_CHOIX_OUI) = 0, True, False)
        ' Fromat de restitution de la colonne (concerne les dates et horodatages)
        Colonne.Format = Trim$(xlRowCItable.ColumnByName(TS_CTR_INTERFACE_FORMAT).Value)
        ' Table de référence pour la clé étrangère
        Colonne.NomTableReferencee = xlRowCItable.ColumnByName(TS_CTR_INTERFACE_TABLE_REFERENCEE).Value
        ' Nom de la clé étrangère dans la table de référence
        Colonne.NomCleEtrangere = xlRowCItable.ColumnByName(TS_CTR_INTERFACE_CLE_ETRANGERE).Value
        ' Ajout de la colonen au dictionnaire
        pStructTable.Add Colonne.Nom, Colonne
        pListeColonnes.Add Colonne.Nom
        ' Ajout de la colonne dans la liste des clés primaires ou des données
        If Colonne.ClePrimaire Then
            If Colonne.EstNull Then
                Err.Raise -507, "CSV_Contrat_Interface.NomTable", "Une clé primaire " & Colonne.Nom & " ne peut pas être Null."
            End If
            pListeClesPrimaires.Add Colonne.Nom
        Else
            pListeAutresColonnes.Add Colonne.Nom
        End If
        Set xlRowCItable = tsContratInterface.LigneSuivanteParIndex
        Set Colonne = Nothing
    Wend
    
    Set tsContratInterface = Nothing

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : NomColonneExiste
' Rôle      : Vérifie si une colonne existe dans le CI
' Paramètre : NomColonne (string)
' Résultat  : Vrai si la colonne existe dans le contrat d'interface et la table sinon Faux
'-------------------------------------------------------------------------------------------------------------------------
Public Function NomColonneExiste(NomColonne As String) As Boolean

    NomColonneExiste = pStructTable.Exists(LCase$(NomColonne))

End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : TypeDonneesColonne
' Rôle      : Retourne le type de données d'une colonne (au format XlColumnDataType)
' Paramètre : NomColonne (string)
' Résultat  : Type de donnée de la colonne selon la nomenclature XlColumnDataType
'-------------------------------------------------------------------------------------------------------------------------
Public Function TypeDonneesColonne(NomColonne As String) As XlColumnDataType

    Dim Colonne As New CSV_Colonne
    
    Set Colonne = pStructTable(NomColonne)
    Select Case Colonne.DataType
        Case CSV_DATA_TYPE_BIGINT
            ' préserver les chiffres du bigint sous forme de texte si le format d'affichage est configuré avec "@".
            If IMPORT_BIGINT_FORMAT_AFFICHAGE = "0" Then
                TypeDonneesColonne = xlGeneralFormat
            Else
                TypeDonneesColonne = xlTextFormat
            End If
        Case CSV_DATA_TYPE_BOOLEAN, CSV_DATA_TYPE_DECIMAL, CSV_DATA_TYPE_DOUBLE_PRECISION, CSV_DATA_TYPE_INTEGER, CSV_DATA_TYPE_NUMERIC, CSV_DATA_TYPE_REAL, CSV_DATA_TYPE_SMALLINT
            TypeDonneesColonne = xlGeneralFormat
        Case CSV_DATA_TYPE_CHARACTER_VARYING, CSV_DATA_TYPE_TEXT
            TypeDonneesColonne = xlTextFormat
        Case CSV_DATA_TYPE_DATE, CSV_DATA_TYPE_TIME, CSV_DATA_TYPE_TIMESTAMP
            Select Case Colonne.FormatLocal
                Case "JJ.MM.AAAA", "JJ/MM/AAAA", "AAAA-MM-JJ HH:MM:SS.000000", "AAAA-MM-JJ HH:MM:SS.000", "AAAA-MM-JJ HH:MM:SS"
                    TypeDonneesColonne = xlDMYFormat
                Case "AAAA-MM-JJ", "AAAAMMJJ"
                    TypeDonneesColonne = xlYMDFormat
            End Select
    End Select

End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ListeColonnes
' Rôle      : Retourne la liste des colonnes d'une table
' Résultat  : liste de colonnes dans une collection
'-------------------------------------------------------------------------------------------------------------------------
Public Function ListeColonnes() As Object
    
    Set ListeColonnes = pListeColonnes
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NombreColonnes
' Rôle      : Nombre de colonnes dans une table
'-------------------------------------------------------------------------------------------------------------------------
Property Get NombreColonnes() As Long
    
    If pListeColonnes Is Nothing Then
        NombreColonnes = 0
    Else
        NombreColonnes = pListeColonnes.Count
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ListeClesPrimaires
' Rôle      : retourne la liste des colonnes qui constituent la clé primaire de la table
' Résultat  : liste de colonnes dans une collection
'-------------------------------------------------------------------------------------------------------------------------
Public Function ListeClesPrimaires() As Object
    
    Set ListeClesPrimaires = pListeClesPrimaires
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ListeAutresColonnes
' Rôle      : retourne la liste des colonnes qui ne constituent pas la clé primaire de la table
' Résultat  : liste de colonnes dans une collection
'-------------------------------------------------------------------------------------------------------------------------
Public Function ListeAutresColonnes() As Object

    Set ListeAutresColonnes = pListeAutresColonnes
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ConvertirDonneeVersExcel
' Rôle      : Convertit une donnée issu d'un fichier CSV vers le format équivalent dans Excel
' Propriétés obligatoires :
'   - NomTable
'   - Classeur
'   - NomTableauStructureCI
'   - IndicateurTexte
'   - SupprimerEspacesInutilesDroite
'   - SupprimerEspacesInutilesGauche
' Paramètre : DataCsv (String)
'             NomColonne (String)
'             DataExcel (Variant)
'             NumberFormatLocal (String)
'             AlignementHoriz (Long)
'             DescriptionErreur (String)
' Résultat  : donnée au format Excel
'-------------------------------------------------------------------------------------------------------------------------
Public Function ConvertirDonneeVersExcel(DataCsv As String, NomColonne As String, _
                                         DataExcel As Variant, NumberFormatLocal As String, AlignementHoriz As Long, DescriptionErreur As String) As Boolean

    Dim sType As String, Colonne As New CSV_Colonne
    Dim DataLocal As Variant, sDate As String, sHeure As String, smuSec As String, lmuSec As Long, PrecisionTS As PrecisionTSEnum
    ' Gestion des bigint
    Dim nBigInt As LongLong
    
    DescriptionErreur = ""
    AlignementHoriz = xlCenter
    NumberFormatLocal = "Standard"
    DataExcel = ""
    
    ' Si une erreur se produit lors de la ocnversion d'une chaine de caractères vers un format numérique / date
    On Error GoTo FormatInvalide

    Set Colonne = pStructTable(NomColonne)
    
    Select Case Colonne.DataType
        ' Nombre entier court : -32768 to +32767
        Case CSV_DATA_TYPE_SMALLINT
            NumberFormatLocal = "0"
            AlignementHoriz = xlRight
            DataLocal = Trim$(DataCsv)
            Select Case True
                Case DataLocal = "" Or StrComp(DataLocal, "null") = 0
                    DataExcel = DataLocal
                    ConvertirDonneeVersExcel = True
                Case IsNumeric(DataLocal)
                    If CDec(DataLocal) <> Fix(CDec(DataLocal)) Then
                        Err.Raise -506, "CSV_Contrat_Interface.ConvertirDonneeVersExcel", "Valeur entière attendue : " & DataLocal
                    End If
                    ' Le dépassement de capacité est géré par la fonction CInt qui génère une erreur
                    DataExcel = CInt(DataLocal)
                    ConvertirDonneeVersExcel = True
                Case Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersExcel = False
            End Select
        ' Nombre entier : -2147483648 to +2147483647
        Case CSV_DATA_TYPE_INTEGER
            NumberFormatLocal = "0"
            AlignementHoriz = xlRight
            DataLocal = Trim$(DataCsv)
            Select Case True
                Case DataLocal = "" Or StrComp(DataLocal, "null") = 0
                    DataExcel = DataLocal
                    ConvertirDonneeVersExcel = True
                Case IsNumeric(DataLocal)
                    If CDec(DataLocal) <> Fix(CDec(DataLocal)) Then
                        Err.Raise -506, "CSV_Contrat_Interface.ConvertirDonneeVersExcel", "Valeur entière attendue : " & DataLocal
                    End If
                    ' Le dépassement de capacité est géré par la fonction CLng qui génère une erreur
                    DataExcel = CLng(DataLocal)
                    ConvertirDonneeVersExcel = True
                Case Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersExcel = False
            End Select
        ' Nombre entier long : -9223372036854775808 to +9223372036854775807
        Case CSV_DATA_TYPE_BIGINT
            ' Excel ne conserve que 15 chiffres significatifs pour ses valeurs numériques. Au-delà, les chiffres peuvent être altérés.
            ' Même si CLngLng conserve correctement cette valeur en mémoire VBA, son écriture dans une cellule numérique Excel ne garantit plus son exactitude.
            NumberFormatLocal = IMPORT_BIGINT_FORMAT_AFFICHAGE
            AlignementHoriz = xlRight
            DataLocal = Trim$(DataCsv)
            Select Case True
                Case DataLocal = "" Or StrComp(DataLocal, "null") = 0
                    DataExcel = DataLocal
                    ConvertirDonneeVersExcel = True
                Case IsNumeric(DataLocal)
                    ' Gérer les nombres décimaux comme des erreurs
                    If CDec(DataLocal) <> Fix(CDec(DataLocal)) Then
                        Err.Raise -506, "CSV_Contrat_Interface.ConvertirDonneeVersExcel", "Valeur entière attendue : " & DataLocal
                    End If
                    ' Le dépassement de capacité est géré par la fonction CLngLng qui génère une erreur
                    nBigInt = CLngLng(DataLocal)
                    ' Conserver la représentation textuelle
                    DataExcel = CStr(nBigInt)
                    ConvertirDonneeVersExcel = True
                Case Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersExcel = False
            End Select
        ' Chaîne de caractères
        Case CSV_DATA_TYPE_CHARACTER_VARYING, CSV_DATA_TYPE_TEXT
            NumberFormatLocal = "@"
            AlignementHoriz = xlLeft
            If CSV_Caracteristiques.IndicateurTexteStr <> "" Then
                ' Dédoublonner les indicateurs de texte
                DataLocal = Replace(DataLocal, CSV_Caracteristiques.IndicateurTexteStr & CSV_Caracteristiques.IndicateurTexteStr, CSV_Caracteristiques.IndicateurTexteStr)
            Else
                DataLocal = DataCsv
            End If
            If CSV_Caracteristiques.SupprimerEspacesInutilesDroite Then
                DataLocal = RTrim$(DataLocal)
            End If
            If CSV_Caracteristiques.SupprimerEspacesInutilesGauche Then
                DataLocal = LTrim$(DataLocal)
            End If
            Select Case True
                Case DataLocal = "" Or StrComp(Trim$(DataLocal), "null") = 0
                    DataExcel = Trim$(DataLocal)
                    ConvertirDonneeVersExcel = True
                ' Pas de limite de longueur pour le format CSV_DATA_TYPE_TEXT
                Case Len(DataLocal) <= Colonne.Longueur Or Colonne.DataType = CSV_DATA_TYPE_TEXT
                    DataExcel = DataLocal
                    ConvertirDonneeVersExcel = True
                Case Else
                    DescriptionErreur = "Chaîne de caractères trop longue, longueur : " & Len(DataLocal) & ", longueur max. : " & Colonne.Longueur
                    ConvertirDonneeVersExcel = False
            End Select
        ' Booléen
        Case CSV_DATA_TYPE_BOOLEAN
            NumberFormatLocal = "@"
            AlignementHoriz = xlLeft
            DataLocal = Trim$(DataCsv)
            If StrComp(DataLocal, "true") = 0 Or StrComp(DataLocal, "false") = 0 Or StrComp(DataLocal, "null") = 0 Or DataLocal = "" Then
                DataExcel = DataLocal
                ConvertirDonneeVersExcel = True
            Else
                DescriptionErreur = "Valeur attendue (true, false, null)"
                ConvertirDonneeVersExcel = False
            End If
        ' Date
        Case CSV_DATA_TYPE_DATE
            NumberFormatLocal = "jj/mm/aaaa"
            AlignementHoriz = xlRight
            DataLocal = Trim$(DataCsv)
            If DataLocal = "" Or StrComp(DataLocal, "null") = 0 Then
                DataExcel = DataLocal
                ConvertirDonneeVersExcel = True
            Else
                DataExcel = ConvertirChaineVersDate(DataCsv, Colonne.FormatLocal)
                ConvertirDonneeVersExcel = True
            End If
        ' Heure
        Case CSV_DATA_TYPE_TIME
            NumberFormatLocal = "hh:mm:ss"
            AlignementHoriz = xlRight
            DataLocal = Trim$(DataCsv)
            If DataLocal = "" Or StrComp(DataLocal, "null") = 0 Then
                DataExcel = DataLocal
            Else
                DataExcel = TimeValue(Trim$(DataCsv))
            End If
            ConvertirDonneeVersExcel = True
        ' Horodatage
        Case CSV_DATA_TYPE_TIMESTAMP
            Select Case Len(DataCsv)
                Case 19, 0
                    NumberFormatLocal = "jj/mm/aaaa hh:mm:ss"
                    PrecisionTS = SECONDE
                Case 23
                    NumberFormatLocal = "jj/mm/aaaa hh:mm:ss"
                    PrecisionTS = MILLI_SECONDE
                Case 26
                    NumberFormatLocal = "jj/mm/aaaa hh:mm:ss"
                    PrecisionTS = MICRO_SECONDE
            End Select
            AlignementHoriz = xlRight
            DataLocal = NormaliserDecimal(Trim$(DataCsv), CSV_Caracteristiques.SeparateurDecimalesStr)
            If DataLocal = "" Or StrComp(DataLocal, "null") = 0 Then
                DataExcel = DataLocal
            Else
                sDate = Left$(DataLocal, 10)
                sHeure = Mid$(DataLocal, 12, 8)
                Select Case PrecisionTS
                    Case SECONDE
                        lmuSec = 0
                    Case MILLI_SECONDE
                        smuSec = Mid$(DataLocal, 21, 3)
                        lmuSec = CLng(smuSec)
                    Case MICRO_SECONDE
                        smuSec = Mid$(DataLocal, 21, 6)
                        lmuSec = CLng(smuSec)
                End Select
                DataExcel = CDbl(DateValue(sDate) + TimeValue(sHeure)) + lmuSec / 86400 / (10 ^ PrecisionTS)
            End If
            ConvertirDonneeVersExcel = True
        ' Nombre décimal
        Case CSV_DATA_TYPE_DECIMAL, CSV_DATA_TYPE_NUMERIC
            NumberFormatLocal = "Standard"
            AlignementHoriz = xlRight
            DataLocal = NormaliserDecimal(Trim$(DataCsv), CSV_Caracteristiques.SeparateurDecimalesStr)
            If DataLocal = "" Or StrComp(DataLocal, "null") = 0 Then
                DataExcel = DataLocal
                ConvertirDonneeVersExcel = True
            Else
                If IsNumeric(DataLocal) Then
                    DataExcel = CDec(DataLocal)
                    ConvertirDonneeVersExcel = True
                Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersExcel = False
                End If
            End If
        ' Nombre réel
        Case CSV_DATA_TYPE_REAL, CSV_DATA_TYPE_DOUBLE_PRECISION
            NumberFormatLocal = "Standard"
            AlignementHoriz = xlRight
            DataLocal = NormaliserDecimal(Trim$(DataCsv), CSV_Caracteristiques.SeparateurDecimalesStr)
            If DataLocal = "" Or StrComp(DataLocal, "null") = 0 Then
                DataExcel = DataLocal
                ConvertirDonneeVersExcel = True
            Else
                If IsNumeric(DataLocal) Then
                    DataExcel = CDbl(DataLocal)
                    ConvertirDonneeVersExcel = True
                Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersExcel = False
                End If
            End If
    End Select
    
    Set Colonne = Nothing
    
    Exit Function
    
FormatInvalide:

    If DescriptionErreur = "" Then
        ConvertirDonneeVersExcel = False
        DescriptionErreur = Err.Description
    End If
    
    Set Colonne = Nothing
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ConvertirDonneeVersCsv
' Rôle      : Convertit une donnée d'Excel vers le format CSV équivalent
' Propriétés obligatoires :
'   - NomTable
'   - Classeur
'   - NomTableauStructureCI
'   - IndicateurTexte
'   - SeparateurCsv
'   - SeparateurCsvAutre
'   - SeparateurDecimales
'   - SeparDecimalesHorodatage
'   - SupprimerEspacesInutilesDroite
'   - SupprimerEspacesInutilesGauche
' Paramètre : DataExcel (Variant)
'             DataExcel2 (Variant)
'             NomColonne (String)
'             DataCsv (String)
'             ClePrimaire (Boolean)
'             DescriptionErreur (String)
' Résultat  : donnée au format CSV
' Erreurs   : -505 contrat d'interface invalide, table ou clé étrangère incorrecte
'-------------------------------------------------------------------------------------------------------------------------
Public Function ConvertirDonneeVersCsv(DataExcel As Variant, DataExcel2 As Variant, NomColonne As String, _
                                       DataCsv As String, ClePrimaire As Boolean, DescriptionErreur As String) As Boolean

    Dim sType As String, Colonne As New CSV_Colonne, DataLocal As Variant, sFormat As String
    Dim tsReference As New TS_Tableau, xlRowCleEtr As TS_Ligne
    
    ClePrimaire = False
    DescriptionErreur = ""
    DataCsv = ""
    
    ' Si une erreur se produit lors de la ocnversion d'une chaine de caractères vers un format numérique / date
    On Error GoTo FormatInvalide

    Set Colonne = pStructTable(NomColonne)
    ClePrimaire = Colonne.ClePrimaire
    If ClePrimaire Then
        If ClePrimaireEstNulle(DataExcel2) Then
            ConvertirDonneeVersCsv = False
            DescriptionErreur = "Une clé primaire ne peut pas être Null."
            Set Colonne = Nothing
            Set tsReference = Nothing
            Exit Function
        End If
    End If

    Select Case Colonne.DataType
        ' Nombre entier court : -32768 to +32767
        Case CSV_DATA_TYPE_SMALLINT
            DataLocal = Trim$(DataExcel)
            Select Case True
                Case DataLocal = ""
                    DataCsv = ""
                    ConvertirDonneeVersCsv = True
                Case StrComp(DataLocal, "null") = 0
                    If Colonne.EstNull Then
                        DataCsv = "Null"
                        ConvertirDonneeVersCsv = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersCsv = False
                    End If
                Case IsNumeric(DataExcel)
                    ' Le dépassement de capacité est géré par la fonction CInt qui génère une erreur
                    DataCsv = Format$(CInt(DataExcel), "0")
                    ConvertirDonneeVersCsv = True
                Case Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersCsv = False
            End Select
        ' Nombre entier : -2147483648 to +2147483647
        Case CSV_DATA_TYPE_INTEGER
            DataLocal = Trim$(DataExcel)
            Select Case True
                Case DataLocal = ""
                    DataCsv = ""
                    ConvertirDonneeVersCsv = True
                Case StrComp(DataLocal, "null") = 0
                    If Colonne.EstNull Then
                        DataCsv = "Null"
                        ConvertirDonneeVersCsv = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersCsv = False
                    End If
                Case IsNumeric(DataExcel)
                    ' Le dépassement de capacité est géré par la fonction CLng qui génère une erreur
                    DataCsv = Format$(CLng(DataExcel), "0")
                    ConvertirDonneeVersCsv = True
                Case Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersCsv = False
            End Select
        ' Nombre entier long : -9223372036854775808 to +9223372036854775807
        Case CSV_DATA_TYPE_BIGINT
            DataLocal = Trim$(DataExcel)
            Select Case True
                Case DataLocal = ""
                    DataCsv = ""
                    ConvertirDonneeVersCsv = True
                Case StrComp(DataLocal, "null") = 0
                    If Colonne.EstNull Then
                        DataCsv = "Null"
                        ConvertirDonneeVersCsv = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersCsv = False
                    End If
                Case IsNumeric(DataExcel)
                    ' Le dépassement de capacité est géré par la fonction CLngLng qui génère une erreur
                    DataCsv = Format$(CLngLng(DataExcel), "0")
                    ConvertirDonneeVersCsv = True
                Case Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersCsv = False
            End Select
        ' Chaîne de caractères
        Case CSV_DATA_TYPE_CHARACTER_VARYING, CSV_DATA_TYPE_TEXT
            DataLocal = DataExcel
            If CSV_Caracteristiques.SupprimerEspacesInutilesGauche Then
                DataLocal = LTrim$(DataLocal)
            End If
            If CSV_Caracteristiques.SupprimerEspacesInutilesDroite Then
                DataLocal = RTrim$(DataLocal)
            End If
            Select Case True
                Case InStr(1, DataLocal, CSV_Caracteristiques.SeparateurCsvStr) > 0
                    If CSV_Caracteristiques.IndicateurTexteStr = "" Then
                        DescriptionErreur = "Le séparateur CSV <" & CSV_Caracteristiques.SeparateurCsvStr & "> ne doit pas être présent."
                        ConvertirDonneeVersCsv = False
                    Else
                        ' Si présence de l'indicateur de texte dans la chaîne alors on le double
                        If InStr(1, DataLocal, CSV_Caracteristiques.IndicateurTexteStr) > 0 Then
                            DataCsv = CSV_Caracteristiques.IndicateurTexteStr & Replace(DataLocal, CSV_Caracteristiques.IndicateurTexteStr, CSV_Caracteristiques.IndicateurTexteStr & CSV_Caracteristiques.IndicateurTexteStr) & CSV_Caracteristiques.IndicateurTexteStr
                        Else
                            DataCsv = CSV_Caracteristiques.IndicateurTexteStr & DataLocal & CSV_Caracteristiques.IndicateurTexteStr
                        End If
                        ConvertirDonneeVersCsv = True
                    End If
                Case StrComp(Trim$(DataLocal), "null") = 0
                    If Colonne.EstNull Then
                        DataCsv = "Null"
                        ConvertirDonneeVersCsv = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersCsv = False
                    End If
                ' Pas de limite de longueur pour le format CSV_DATA_TYPE_TEXT
                Case Len(DataLocal) <= Colonne.Longueur Or Colonne.DataType = CSV_DATA_TYPE_TEXT
                    If CSV_Caracteristiques.IndicateurTexteStr = "" Then
                        DataCsv = DataLocal
                    Else
                        ' Si présence de l'indicateur de texte dans la chaîne alors on le double
                        If InStr(1, DataLocal, CSV_Caracteristiques.IndicateurTexteStr) > 0 Then
                            DataCsv = CSV_Caracteristiques.IndicateurTexteStr & Replace(DataLocal, CSV_Caracteristiques.IndicateurTexteStr, CSV_Caracteristiques.IndicateurTexteStr & CSV_Caracteristiques.IndicateurTexteStr) & CSV_Caracteristiques.IndicateurTexteStr
                        Else
                            DataCsv = CSV_Caracteristiques.IndicateurTexteStr & DataLocal & CSV_Caracteristiques.IndicateurTexteStr
                        End If
                    End If
                    ConvertirDonneeVersCsv = True
                Case Else
                    DescriptionErreur = "Chaîne de caractères trop longue, longueur : " & Len(DataLocal) & ", longueur max. : " & Colonne.Longueur
                    ConvertirDonneeVersCsv = False
            End Select
        ' Booléen
        Case CSV_DATA_TYPE_BOOLEAN
            DataLocal = Trim$(DataExcel)
            Select Case DataLocal
                Case "true", "false"
                    DataCsv = DataLocal
                    ConvertirDonneeVersCsv = True
                Case DataLocal = ""
                    DataCsv = ""
                    ConvertirDonneeVersCsv = True
                Case StrComp(DataLocal, "null") = 0
                    If Colonne.EstNull Then
                        DataCsv = "Null"
                        ConvertirDonneeVersCsv = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersCsv = False
                    End If
                Case Else
                    DescriptionErreur = "Valeur attendue (false, true" & IIf(Colonne.EstNull, ", Null)", ")")
                    ConvertirDonneeVersCsv = False
            End Select
        ' Date
        Case CSV_DATA_TYPE_DATE
            If VarType(DataExcel) = vbDate Then
                DataCsv = ConvertirDateVersChaine(DataExcel, Colonne.FormatLocal)
                ConvertirDonneeVersCsv = True
            Else
                DataLocal = Trim$(CStr(DataExcel))
                Select Case DataLocal
                    Case ""
                        DataCsv = ""
                        ConvertirDonneeVersCsv = True
                    Case "null"
                        If Colonne.EstNull Then
                            DataCsv = "Null"
                            ConvertirDonneeVersCsv = True
                        Else
                            DescriptionErreur = "Ne peut pas être Null"
                            ConvertirDonneeVersCsv = False
                        End If
                    Case "00/00/0000", "01/01/0001"
                        DataCsv = DataLocal
                        ConvertirDonneeVersCsv = True
                Case Else
                    DescriptionErreur = "N'est pas une date"
                    ConvertirDonneeVersCsv = False
                End Select
            End If
        ' Heure
        Case CSV_DATA_TYPE_TIME
            DataLocal = Trim$(DataExcel)
            Select Case True
                Case DataLocal = ""
                    DataCsv = ""
                    ConvertirDonneeVersCsv = True
                Case StrComp(DataLocal, "null") = 0
                    If Colonne.EstNull Then
                        DataCsv = "Null"
                        ConvertirDonneeVersCsv = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersCsv = False
                    End If
                Case IsNumeric(DataLocal)
                    If Colonne.FormatLocal = "" Then
                        DataCsv = Format$(DataExcel, "hh:mm:ss")
                    Else
                        DataCsv = Format$(DataExcel, Colonne.Format)
                    End If
                    If CSV_Caracteristiques.SeparDecimalesHorodatageStr = "." Then
                        DataCsv = Replace$(DataCsv, ",", ".")
                    Else
                        DataCsv = Replace$(DataCsv, ".", ",")
                    End If
                    ConvertirDonneeVersCsv = True
                Case Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersCsv = False
            End Select
        ' Horodatage
        Case CSV_DATA_TYPE_TIMESTAMP
            If VarType(DataExcel) = vbDate Then
                ' Le séparateur de décimales d'un timestamp est le point
                DataCsv = ConvertirHorodatageVersChaine(DataExcel2, Colonne.FormatLocal, ".")
                If CSV_Caracteristiques.SeparDecimalesHorodatageStr = "." Then
                    DataCsv = Replace$(DataCsv, ",", ".")
                Else
                    DataCsv = Replace$(DataCsv, ".", ",")
                End If
                ConvertirDonneeVersCsv = True
            Else
                DataLocal = Trim$(CStr(DataExcel))
                Select Case DataLocal
                    Case ""
                        DataCsv = ""
                        ConvertirDonneeVersCsv = True
                    Case "null"
                        If Colonne.EstNull Then
                            DataCsv = "Null"
                            ConvertirDonneeVersCsv = True
                        Else
                            DescriptionErreur = "Ne peut pas être Null"
                            ConvertirDonneeVersCsv = False
                        End If
                    Case Else
                        DescriptionErreur = "N'est pas un horodatage"
                        ConvertirDonneeVersCsv = False
                End Select
            End If
        ' Nombre décimal
        Case CSV_DATA_TYPE_DECIMAL, CSV_DATA_TYPE_NUMERIC
            DataLocal = Trim$(DataExcel)
            Select Case True
                Case DataLocal = ""
                    DataCsv = ""
                    ConvertirDonneeVersCsv = True
                Case StrComp(DataLocal, "null") = 0
                    If Colonne.EstNull Then
                        DataCsv = "Null"
                        ConvertirDonneeVersCsv = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersCsv = False
                    End If
                Case IsNumeric(DataLocal)
                    DataCsv = CStr(DataExcel)
                    ConvertirDonneeVersCsv = True
                    Dim aDecoupeNb() As String
                    aDecoupeNb = Split(DataCsv, ",")
                    ' Ne pas compter le signe - dans la longueur
                    If Len(Replace$(aDecoupeNb(0), "-", "")) > Colonne.LngPartieEntiere Then
                        ConvertirDonneeVersCsv = False
                        DescriptionErreur = "Partie entière trop grande"
                    End If
                    If UBound(aDecoupeNb) = 1 Then
                        If Len(aDecoupeNb(1)) > Colonne.LngPartieDecimale Then
                            ConvertirDonneeVersCsv = False
                            DescriptionErreur = "Partie décimale trop grande"
                        End If
                    End If
                    If CSV_Caracteristiques.SeparateurDecimalesStr = "." Then
                        DataCsv = Replace$(DataCsv, ",", ".")
                    Else
                        DataCsv = Replace$(DataCsv, ".", ",")
                    End If
                Case Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersCsv = False
            End Select
        ' Nombre réel
        Case CSV_DATA_TYPE_REAL, CSV_DATA_TYPE_DOUBLE_PRECISION
            DataLocal = Trim$(DataExcel)
            Select Case True
                Case DataLocal = ""
                    DataCsv = ""
                    ConvertirDonneeVersCsv = True
                Case StrComp(DataLocal, "null") = 0
                    If Colonne.EstNull Then
                        DataCsv = "Null"
                        ConvertirDonneeVersCsv = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersCsv = False
                    End If
                Case IsNumeric(DataLocal)
                    If Colonne.FormatLocal = "" Then
                        DataCsv = CStr(DataExcel)
                    Else
                        DataCsv = Format$(DataExcel, Colonne.FormatLocal)
                    End If
                    If CSV_Caracteristiques.SeparateurDecimalesStr = "." Then
                        DataCsv = Replace$(DataCsv, ",", ".")
                    Else
                        DataCsv = Replace$(DataCsv, ".", ",")
                    End If
                    ConvertirDonneeVersCsv = True
                Case Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersCsv = False
            End Select
    End Select
    ' Vérifie si les informations de la clé étrangère sont complètes
    If Colonne.NomTableReferencee <> "" And Colonne.NomCleEtrangere = "" Or Colonne.NomTableReferencee = "" And Colonne.NomCleEtrangere <> "" Then
        Err.Raise -505, "CSV_Contrat_Interface.ConvertirDonneeVersCsv", "Contrat d'interface incorrect, table ou clé étrangère non renseignée pour la colonne """ & Colonne.Nom & """."
    End If
    
    ' Vérfier si la clé étrangère est valide
    If ConvertirDonneeVersCsv And Colonne.NomCleEtrangere <> "" And StrComp(DataCsv, "null") <> 0 Then
        tsReference.Init Colonne.NomTableReferencee, Colonne.NomCleEtrangere, pWbClasseur
        Set xlRowCleEtr = tsReference.LigneParIndex(DataExcel)
        If tsReference.LigneNonTrouvee Then
            ConvertirDonneeVersCsv = False
            DescriptionErreur = "La valeur """ & CStr(DataExcel) & """ de la colonne """ & Colonne.Nom & """ n'existe pas dans la table " & Colonne.NomTableReferencee
        End If
    End If
    
    Set Colonne = Nothing
    Set tsReference = Nothing
    
    Exit Function
    
FormatInvalide:

    If DescriptionErreur = "" Then
        ConvertirDonneeVersCsv = False
        DescriptionErreur = Err.Description
    End If
    
    Set Colonne = Nothing
    Set tsReference = Nothing
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : FormatColonne
' Rôle      : Retourne le format d'une colonne
' Paramètre : NomColonne (String)
'             NumberFormatLocal (String)
'             AlignementHoriz (Long)
' Résultat  : Format de la colonne
'-------------------------------------------------------------------------------------------------------------------------
Public Sub FormatColonne(NomColonne As String, NumberFormatLocal As String, AlignementHoriz As Long)

    Dim Colonne As New CSV_Colonne
    Set Colonne = pStructTable(NomColonne)
    
    Select Case Colonne.DataType
        ' Nombre entier court : -32768 to +32767
        Case CSV_DATA_TYPE_SMALLINT
            NumberFormatLocal = "0"
            AlignementHoriz = xlRight
        ' Nombre entier : -2147483648 to +2147483647
        Case CSV_DATA_TYPE_INTEGER
            NumberFormatLocal = "0"
            AlignementHoriz = xlRight
        ' Nombre entier long : -9223372036854775808 to +9223372036854775807
        Case CSV_DATA_TYPE_BIGINT
            NumberFormatLocal = IMPORT_BIGINT_FORMAT_AFFICHAGE
            AlignementHoriz = xlRight
        ' Chaîne de caractères
        Case CSV_DATA_TYPE_CHARACTER_VARYING, CSV_DATA_TYPE_TEXT
            NumberFormatLocal = "@"
            AlignementHoriz = xlLeft
        ' Booléen
        Case CSV_DATA_TYPE_BOOLEAN
            NumberFormatLocal = "@"
            AlignementHoriz = xlLeft
        ' Date
        Case CSV_DATA_TYPE_DATE
            NumberFormatLocal = "jj/mm/aaaa"
            AlignementHoriz = xlRight
        ' Heure
        Case CSV_DATA_TYPE_TIME
            NumberFormatLocal = "hh:mm:ss"
            AlignementHoriz = xlRight
        ' Horodatage
        Case CSV_DATA_TYPE_TIMESTAMP
            NumberFormatLocal = "jj/mm/aaaa hh:mm:ss"
            AlignementHoriz = xlRight
        ' Nombre décimal
        Case CSV_DATA_TYPE_DECIMAL, CSV_DATA_TYPE_NUMERIC
            NumberFormatLocal = "Standard"
            AlignementHoriz = xlRight
        ' Nombre réel
        Case CSV_DATA_TYPE_REAL, CSV_DATA_TYPE_DOUBLE_PRECISION
            NumberFormatLocal = "Standard"
            AlignementHoriz = xlRight
    End Select
    
    Set Colonne = Nothing
       
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : NormaliserDecimal
' Rôle      : Normaliser le séparateur de décimales
' Paramètre : Valeur (String)
'             SeparateurSource (String)
' Résultat  : Format de la colonne
'-------------------------------------------------------------------------------------------------------------------------
Private Function NormaliserDecimal(ByVal Valeur As String, ByVal SeparateurSource As String) As String

    Dim sSeparateurVBA As String

    ' Récupérer le séparateur du système à partir d'une conversion
    sSeparateurVBA = Mid$(CStr(1.5), 2, 1)

    NormaliserDecimal = Replace$(Trim$(Valeur), SeparateurSource, sSeparateurVBA)

End Function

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

    Set pStructTable = Nothing
    Set pListeColonnes = Nothing
    Set CSV_Caracteristiques = Nothing

End Sub
