VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SQL_Contrat_Interface"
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
' |  1.04   | 28/12/2026 | Une clé primaire ne peut pas être Null.                                                       |
' +---------+------------+-----------------------------------------------------------------------------------------------+
'
' +----------------------------------------------------------------------------------------------------------------------+
' | Module de classe : SQL_Contrat_Interface                                                                             |
' | Descritpion      : Gestion du contrat d'interface pour les requêtes SQL.                                             |
' |                    Le contrat d'interface contient la liste des tables et des caractéristiques des colonnes.         |
' |                    Il permet de vérifier le format des données d'une colonne, et de convertir cette donnée entre     |
' |                    différents formats (Excel, SQL).                                                                  |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Nom                            | Type               | Description                                                    |
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | SupprimerEspacesInutilesGauche | Boolean            | Suppression des espaces inutiles à gauche                      |
' | SupprimerEspacesInutilesDroite | Boolean            | Suppression des espaces inutiles à droite                      |
' | Classeur                       | Workbook           | nom du classeur de travail                                     |
' | NomTableauStructureCI          | String             | Tableau structuré qui contient le contrat d'interface          |
' | NomTable                       | String             | nom de la table                                                |
' +--------------------------------+--------------------+----------------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | ListeColonnes                  | Retourne la liste des colonnes d'une table                                          |
' | ListeClesPrimaires             | Retourne la liste des colonnes qui constituent la clé primaire                      |
' | ListeAutresColonnes            | Retourne la liste des colonnes qui ne constituent pas la clé primaire               |
' | ConvertirDonneeVersSql         | Convertit une donnée d'Excel vers le format SQL équivalent                          |
' | CaracteristiqueDonnee          | Retourne les caractéristiques d'une colonne                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -600   | Le classeur de travail est obligatoire.                                                                     |
' | -601   | Le nom de la table est obligatoire.                                                                         |
' | -605   | Le classeur de travail est obligatoire.                                                                     |
' | -602   | Nom du tableau structuré qui contient le contrat d'interface non renseigné.                                 |
' | -603   | Structure de la table & NomTable & non trouvée dans l'onglet & Range(pNomTableauStructCI).Worksheet.Name    |
' | -604   | Contrat d'interface incorrect, table ou clé étrangère non renseignée pour la colonne & Colonne.Nom          |
' | -605   | Une clé primaire & Colonne.Nom & ne peut pas être Null.                                                     |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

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
' Suppression des espaces inutiles à droite
Public SupprimerEspacesInutilesDroite As Boolean
' Suppression des espaces inutiles à gauche
Public SupprimerEspacesInutilesGauche As Boolean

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
' Erreurs   : -600 Classeur non défini
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomTableauStructureCI(NomTableauCI As String)
    
    If pWbClasseur Is Nothing Then
        Err.Raise -600, "SQL_Contrat_Interface.NomTableauStructureCI", "Le classeur de travail est obligatoire."
    End If
    ' La vérification du nom du contrat d'interface est réalisée lors de la définition du nom de la table
    pNomTableauStructCI = NomTableauCI
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomTable
' Rôle      : Nom de la table
' Paramètre : NomTable (string)
' Erreurs   : -601 Nom de la table non renseigné
'             -605 Classeur non défini
'             -602 nom du tableau structuré de la table non renseigné
'             -603 table absente du CI
'             -605 Une clé primaire & Colonne.Nom & ne peut pas être Null.
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomTable(NomTable As String)
    
    Dim xlRowCItable As New TS_Ligne, Colonne As SQL_Colonne
    Dim tsContratInterface As TS_Tableau
    
    ' Contrôle des informations obligatoires
    Select Case True
        Case Trim$(NomTable) = ""
            Err.Raise -601, "SQL_Contrat_Interface.NomTable", "Le nom de la table est obligatoire."
        Case pWbClasseur Is Nothing
            Err.Raise -605, "SQL_Contrat_Interface.NomTable", "Le classeur de travail est obligatoire."
        Case pNomTableauStructCI = ""
            Err.Raise -602, "SQL_Contrat_Interface.NomTable", "Nom du tableau structuré qui contient le contrat d'interface non renseigné."
    End Select
    
    ' Nouveau tableau structuré qui contient le contrat d'interface
    Set tsContratInterface = New TS_Tableau
    tsContratInterface.Init pNomTableauStructCI, TS_CTR_INTERFACE_NOM_TABLE, pWbClasseur, TS_CTR_INTERFACE_NOM_FEUILLE
    
    ' Pointer sur la première ligne de la table
    Set xlRowCItable = tsContratInterface.PremiereLigneParIndex(NomTable)
    If tsContratInterface.FinRechercheParIndex Then
        Err.Raise -603, "SQL_Contrat_Interface.NomTable", "Structure de la table """ & NomTable & """ non trouvée dans l'onglet """ & Range(pNomTableauStructCI).Worksheet.Name & """"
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
        Set Colonne = New SQL_Colonne
        ' Nom de la colonne
        Colonne.Nom = Trim$(xlRowCItable.ColumnByName(TS_CTR_INTERFACE_ATTRIBUT).Value)
        ' Type de données (int, char,etc)
        Colonne.DataTypeStr = Trim$(xlRowCItable.ColumnByName(TS_CTR_INTERFACE_TYPE_DONNEES).Value)
        ' Longueur de la colonne (si le type de données le permet, e.g. char, decimal)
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
                Err.Raise -605, "SQL_Contrat_Interface.NomTable", "Une clé primaire " & Colonne.Nom & " ne peut pas être Null."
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
' Méthode   : ListeColonnes
' Rôle      : Retourne la liste des colonnes d'une table
' Résultat  : liste de colonnes dans une collection
'-------------------------------------------------------------------------------------------------------------------------
Public Function ListeColonnes() As Object
    
    Set ListeColonnes = pListeColonnes
    
End Function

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
' Méthode   : CaracteristiqueDonnee
' Rôle      : Contrôle si le contenu d'une donnée correspond à son type
' Résultat  : Objet colonne SQL
'-------------------------------------------------------------------------------------------------------------------------
Public Function CaracteristiqueDonnee(NomColonne As String) As SQL_Colonne

    Set CaracteristiqueDonnee = pStructTable(NomColonne)
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : convertir une donnée au format Excel vers le format SQL
' Rôle      : Contrôle si le contenu d'une donnée correspond à son type
'             Convertit la donnée du format Excel vers le format CSV
' Propriétés obligatoires :
'   - NomTable
'   - Classeur
'   - NomTableauStructureCI
'   - SupprimerEspacesInutilesDroite
'   - SupprimerEspacesInutilesGauche
' Paramètre : DataExcel (Variant)
'             DataExcel2 (variant)
'             NomColonne (String)
'             DataSql (String)
'             ClePrimaire (Boolean)
'             DescriptionErreur (String)
' Résultat  : donnée au format SQL
' Erreur    : -604 table ou clé étrangère non renseignée pour la colonne
'-------------------------------------------------------------------------------------------------------------------------
Public Function ConvertirDonneeVersSQL(DataExcel As Variant, DataExcel2 As Variant, NomColonne As String, _
                                       DataSql As String, ClePrimaire As Boolean, DescriptionErreur As String) As Boolean

    Dim sType As String, Colonne As New SQL_Colonne, DataLocal As Variant, sFormat As String
    Dim tsReference As New TS_Tableau, xlRow As TS_Ligne
    
    ' Si une erreur se produit lors de la ocnversion d'une chaine de caractères vers un format numérique / date
    On Error GoTo FormatInvalide
    DescriptionErreur = ""
    ClePrimaire = False
    DataSql = ""
    
    ' Récupérer l'objet colonne qui contient de le nom de la colonne
    Set Colonne = pStructTable(NomColonne)
    ' Renseigne les valeurs demandées par l'appelant
    ClePrimaire = Colonne.ClePrimaire
    If ClePrimaire Then
        If ClePrimaireEstNulle(DataExcel2) Then
            ConvertirDonneeVersSQL = False
            DescriptionErreur = "Une clé primaire ne peut pas être Null."
            Set Colonne = Nothing
            Set tsReference = Nothing
            Exit Function
        End If
    End If
    
    Select Case Colonne.DataType
        ' Nombre entier court : -32768 to +32767
        Case SQL_DATA_TYPE_SMALLINT
            DataLocal = Trim$(DataExcel)
            Select Case True
                Case DataLocal = "" Or StrComp(DataLocal, "null") = 0
                    If Colonne.EstNull Then
                        DataSql = "Null"
                        ConvertirDonneeVersSQL = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersSQL = False
                    End If
                Case IsNumeric(DataLocal)
                    ' Le dépassement de capacité est géré par la fonction CInt qui génère une erreur
                    DataSql = Format$(CInt(DataExcel), "0")
                    ConvertirDonneeVersSQL = True
                Case Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersSQL = False
            End Select
        ' Nombre entier : -2147483648 to +2147483647
        Case SQL_DATA_TYPE_INTEGER
            DataLocal = Trim$(DataExcel)
            Select Case True
                Case DataLocal = "" Or StrComp(DataLocal, "null") = 0
                    If Colonne.EstNull Then
                        DataSql = "Null"
                        ConvertirDonneeVersSQL = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersSQL = False
                    End If
                Case IsNumeric(DataLocal)
                    ' Le dépassement de capacité est géré par la fonction CLng qui génère une erreur
                    DataSql = Format$(CLng(DataExcel), "0")
                    ConvertirDonneeVersSQL = True
                Case Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersSQL = False
            End Select
        ' Nombre entier long : -9223372036854775808 to +9223372036854775807
        Case SQL_DATA_TYPE_BIGINT
            DataLocal = Trim$(DataExcel)
            Select Case True
                Case DataLocal = "" Or StrComp(DataLocal, "null") = 0
                    If Colonne.EstNull Then
                        DataSql = "Null"
                        ConvertirDonneeVersSQL = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersSQL = False
                    End If
                Case IsNumeric(DataLocal)
                    ' Le dépassement de capacité est géré par la fonction CLngLng qui génère une erreur
                    DataSql = Format$(CLngLng(DataExcel), "0")
                    ConvertirDonneeVersSQL = True
                Case Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersSQL = False
            End Select
        ' Chaîne de caractères
        Case SQL_DATA_TYPE_CHARACTER, SQL_DATA_TYPE_CHARACTER_VARYING, SQL_DATA_TYPE_TEXT
            DataLocal = DataExcel
            If SupprimerEspacesInutilesGauche Then
                DataLocal = LTrim$(DataLocal)
            End If
            If SupprimerEspacesInutilesDroite Then
                DataLocal = RTrim$(DataLocal)
            End If
            Select Case True
                Case StrComp(Trim$(DataLocal), "null") = 0
                    If Colonne.EstNull Then
                        DataSql = "Null"
                        ConvertirDonneeVersSQL = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersSQL = False
                    End If
                ' Pas de limite de longueur pour le format SQL_DATA_TYPE_TEXT
                Case Len(DataLocal) <= Colonne.Longueur Or Colonne.DataType = SQL_DATA_TYPE_TEXT
                    ' Remplacer les apostrophes par des doubles apostrophes afin d'éviter les erreurs sQL
                    DataSql = "'" & Replace$(DataLocal, "'", "''") & "'"
                    ConvertirDonneeVersSQL = True
                Case Else
                    DescriptionErreur = "Chaîne de caractères trop longue, longueur : " & Len(DataLocal) & ", longueur max. : " & Colonne.Longueur
                    ConvertirDonneeVersSQL = False
            End Select
        ' Booléen
        Case SQL_DATA_TYPE_BOOLEAN
            DataLocal = Trim$(DataExcel)
            Select Case DataLocal
                Case "true", "false"
                    DataSql = DataLocal
                    ConvertirDonneeVersSQL = True
                Case "null", ""
                    If Colonne.EstNull Then
                        DataSql = "Null"
                        ConvertirDonneeVersSQL = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersSQL = False
                    End If
                Case Else
                    DescriptionErreur = "Valeur attendue (false, true" & IIf(Colonne.EstNull, ", Null)", ")")
                    ConvertirDonneeVersSQL = False
            End Select
        ' Date
        Case SQL_DATA_TYPE_DATE
            If VarType(DataExcel) = vbDate Then
                DataSql = "'" & ConvertirDateVersChaine(DataLocal, Colonne.FormatLocal) & "'"
                ConvertirDonneeVersSQL = True
            Else
                DataLocal = Trim$(DataExcel)
                Select Case True
                    Case DataLocal = "" Or StrComp(DataLocal, "null") = 0
                        If Colonne.EstNull Then
                            DataSql = "Null"
                            ConvertirDonneeVersSQL = True
                        Else
                            DescriptionErreur = "Ne peut pas être Null"
                            ConvertirDonneeVersSQL = False
                        End If
                    Case Else
                        DescriptionErreur = "N'est pas une date"
                        ConvertirDonneeVersSQL = False
                End Select
            End If
        ' Heure
        Case SQL_DATA_TYPE_TIME_WITHOUT_TIME_ZONE
            DataLocal = Trim$(DataExcel)
            Select Case True
                Case DataLocal = "" Or StrComp(DataLocal, "null") = 0
                    If Colonne.EstNull Then
                        DataSql = "Null"
                        ConvertirDonneeVersSQL = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersSQL = False
                    End If
                Case IsNumeric(DataLocal)
                    If Colonne.FormatLocal = "" Then
                        DataSql = "'" & Format$(DataExcel, "hh:mm:ss") & "'"
                    Else
                        DataSql = "'" & Format$(DataExcel, Colonne.Format) & "'"
                    End If
                    DataSql = Replace$(DataSql, ",", ".")
                    ConvertirDonneeVersSQL = True
                Case Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersSQL = False
            End Select
        ' Horodatage
        Case SQL_DATA_TYPE_TIMESTAMP_WITHOUT_TIME_ZONE
            If VarType(DataExcel) = vbDate Then
                DataSql = "'" & ConvertirHorodatageVersChaine(DataExcel2, Colonne.FormatLocal, ".") & "'"
                ConvertirDonneeVersSQL = True
            Else
                DataLocal = Trim$(DataExcel)
                Select Case True
                    Case DataLocal = "" Or StrComp(DataLocal, "null") = 0
                        If Colonne.EstNull Then
                            DataSql = "Null"
                            ConvertirDonneeVersSQL = True
                        Else
                            DescriptionErreur = "Ne peut pas être Null"
                            ConvertirDonneeVersSQL = False
                        End If
                    Case Else
                        DescriptionErreur = "N'est pas un horodatage"
                        ConvertirDonneeVersSQL = False
                End Select
            End If
        ' Nombre décimal
        Case SQL_DATA_TYPE_DECIMAL, SQL_DATA_TYPE_NUMERIC
            DataLocal = Trim$(DataExcel)
            Select Case True
                Case DataLocal = "" Or StrComp(DataLocal, "null") = 0
                    If Colonne.EstNull Then
                        DataSql = "Null"
                        ConvertirDonneeVersSQL = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersSQL = False
                    End If
                Case IsNumeric(DataLocal)
                    DataSql = CStr(DataExcel)
                    ConvertirDonneeVersSQL = True
                    Dim aDecoupeNb() As String
                    aDecoupeNb = Split(DataSql, ",")
                    If Len(Replace$(aDecoupeNb(0), "-", "")) > Colonne.LngPartieEntiere Then
                        DescriptionErreur = "Partie entière trop grande"
                        ConvertirDonneeVersSQL = False
                    End If
                    If UBound(aDecoupeNb) = 1 Then
                        If Len(aDecoupeNb(1)) > Colonne.LngPartieDecimale Then
                            DescriptionErreur = "Partie décimale trop grande"
                            ConvertirDonneeVersSQL = False
                        End If
                    End If
                    DataSql = Replace$(DataSql, ",", ".")
                Case Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersSQL = False
            End Select
        ' Nombre réel
        Case SQL_DATA_TYPE_REAL, SQL_DATA_TYPE_DOUBLE_PRECISION
            DataLocal = Trim$(DataExcel)
            Select Case True
                Case DataLocal = "" Or StrComp(DataLocal, "null") = 0
                    If Colonne.EstNull Then
                        DataSql = "Null"
                        ConvertirDonneeVersSQL = True
                    Else
                        DescriptionErreur = "Ne peut pas être Null"
                        ConvertirDonneeVersSQL = False
                    End If
                Case IsNumeric(DataLocal)
                    DataSql = CStr(DataExcel)
                    DataSql = Replace$(DataSql, ",", ".")
                    ConvertirDonneeVersSQL = True
                Case Else
                    DescriptionErreur = "Valeur non numérique"
                    ConvertirDonneeVersSQL = False
            End Select
    End Select
    
    ' Vérifie si les informations de la clé étrangère sont complètes
    If Colonne.NomTableReferencee <> "" And Colonne.NomCleEtrangere = "" Or Colonne.NomTableReferencee = "" And Colonne.NomCleEtrangere <> "" Then
        Err.Raise -604, "SQL_Contrat_Interface.ConvertirDonneeVersSql", "Contrat d'interface incorrect, table ou clé étrangère non renseignée pour la colonne """ & Colonne.Nom & """."
    End If
    
    ' Vérfier si la clé étrangère est valide
    If ConvertirDonneeVersSQL And Colonne.NomCleEtrangere <> "" And StrComp(DataSql, "null") <> 0 Then
        tsReference.Init Colonne.NomTableReferencee, Colonne.NomCleEtrangere, pWbClasseur
        Set xlRow = tsReference.LigneParIndex(DataExcel)
        If tsReference.LigneNonTrouvee Then
            ConvertirDonneeVersSQL = False
            DescriptionErreur = "La valeur """ & CStr(DataExcel) & """ de la colonne """ & Colonne.Nom & """ n'existe pas dans la table " & Colonne.NomTableReferencee
        End If
    End If
    
    Set Colonne = Nothing

    Exit Function
    
FormatInvalide:

    If DescriptionErreur = "" Then
        ConvertirDonneeVersSQL = False
        DescriptionErreur = Err.Description
    End If
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : Class_Terminate
' Rôle      : Libère proprement les objets internes.
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Class_Terminate()
    
    Set pStructTable = Nothing
    Set pListeColonnes = Nothing


End Sub
