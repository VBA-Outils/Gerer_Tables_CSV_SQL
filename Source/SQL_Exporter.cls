VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SQL_Exporter"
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
' |  1.02   | 17/12/2026 | Correctif : la dernière ligne est ecrite en double.                                           |
' +---------+------------+-----------------------------------------------------------------------------------------------+
'
' +----------------------------------------------------------------------------------------------------------------------+
' | Module de classe : SQL_Exporter                                                                                      |
' | Descritpion      : Exporter le contenu d'une table sous la forme d'une requête SQL "INSERT INTO"                     |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+----------------------+--------------------------------------------------------------+
' | Nom                            | Type                 | Description                                                  |
' +--------------------------------+----------------------+--------------------------------------------------------------+
' | NomClasseur                    | String               | Nom du classeur Excel                                        |
' | NomTable                       | String               | Nom de la table à exporter                                   |
' | SeparateurLigne                | LineSeparatorsEnum   | Séparateur de lignes dans le fichier                         |
' | Encodage                       | CharsetEnum          |                                                              |
' | NomFichierSql                  | String               | Nom du fichier à exporter                                    |
' | SupprimerEspacesInutilesGauche | Boolean              | Suppression des espaces inutiles à gauche                    |
' | SupprimerEspacesInutilesDroite | Boolean              | Suppression des espaces inutiles à droite                    |
' | EcrireRequeteSQL               | EcritureFluxEnum     | Définir où la requête doit être écrite                       |
' | Alias                          | String               | Alias écrit à la place du nom de la table                    |
' | Schema                         | String               | Schéma de la base de données                                 |
' +--------------------------------+----------------------+--------------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | ExporterFichierSQL             | Exporter le contenu d'une table dans une requête SQL                                |
' +--------------------------------+-------------------------------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -620   | Le classeur dont le nom est & NomClasseur & n'est pas ouvert.                                               |
' | -621   | Le classeur doit être défini avant le nom de la table.                                                      |
' | -622   | Le nom de la table n'est pas renseigné.                                                                     |
' | -631   | L'encodage n'existe pas dans l'enum CharsetEnum.                                                            |
' | -623   | Le séparateur n'existe pas dans l'enum SeparateurLigne.                                                     |
' | -624   | Le nom du fichier n'est pas renseigné.                                                                      |
' | -625   | Valeur invalide.                                                                                            |
' | -626   | Le nom du fichier exporté n'est pas renseigné.                                                              |
' | -627   | Le nom du classeur source n'est pas renseigné.                                                              |
' | -628   | Le nom de la table à exporter n'est pas renseigné.                                                          |
' | -629   | L'encodage du fichier n'est pas renseigné.                                                                  |
' | -630   | Le séparateur de lignes du fichier n'est pas renseigné.                                                     |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text
Option Base 1

' Classeur qui contient la table à mettre à jour
Private pNomClasseur As String
Private pWbClasseur As Workbook
' Nom de la table
Private pNomTable As String
' Tableau structuré qui contient les données de la table
Private ptsTable As New TS_Tableau
' Nom de la feuille qui contient le tableau structuré
Private pNomFeuille As String
' Encodage du fichier
Private pEncodageAdodb As CharsetEnum
' Fin de lignes
Private pSeparateurLigneStr As String
' Nom du fichier qui contient la requête SQL
Private pNomFichierSql As String
' Contrat d'interface de la structure de la table
Private pContratInterfaceSQL As New SQL_Contrat_Interface
' Ecriture de la requête dans le presse-papiers ou un fichier
Private pEcrireRequeteSQL As EcritureFluxEnum
' Générer un compte-rendu d'exécution
Private pGenererCompteRendu As Boolean
' Alias du nom de la table
Private pAlias As String
' Schema de la table
Private pSchema As String
' Compte-rendu de l'exportation
Private pCompteRendu As CompteRendu

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomClasseur
' Rôle      : Nom du classeur Excel depuis lequel sera exporté le fichier CSV
' Paramètre : NomClasseur (string)
' Erreurs   : -620 Classeur non ouvert
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomClasseur(NomClasseur As String)
    
    Dim bClasseurExiste As Boolean, wbClasseur As Workbook
        
    For Each wbClasseur In Workbooks
        If StrComp(wbClasseur.Name, NomClasseur) = 0 Then
            pNomClasseur = NomClasseur
            Set pWbClasseur = wbClasseur
            bClasseurExiste = True
            Exit For
        End If
    Next wbClasseur
    If Not bClasseurExiste Then
        Err.Raise -620, "SQL_Exporter.NomClasseur", "Le classeur dont le nom est """ & NomClasseur & """ n'est pas ouvert."
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomTable
' Rôle      : charge le contrat d'interface de la table à exporter dans un dictionnaire
' Paramètre : NomTable (string)
' Erreurs   : -621 Classeur non défini
'             -622 Nom de table non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomTable(NomTable As String)

    Dim wsFeuille As Worksheet, bTableExiste As Boolean
    
    Select Case True
        Case pNomClasseur = ""
            Err.Raise -621, "SQL_Exporter.NomTable", "Le classeur doit être défini avant le nom de la table."
        Case Trim$(NomTable) = ""
            Err.Raise -622, "SQL_Exporter.NomTable", "Le nom de la table n'est pas renseigné."
    End Select
    pNomTable = Trim$(NomTable)
    
    ' Rechercher le tableau structuré qui contient la table
    ptsTable.Init pNomTable, "", pWbClasseur
    pNomFeuille = ptsTable.ListObject.Range.Worksheet.Name
    
    ' Charger le contrat d'interface
    With pContratInterfaceSQL
        .Classeur = pWbClasseur
        .NomTableauStructureCI = TS_CTR_INTERFACE_NOM
        .NomTable = pNomTable
    End With
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Alias
' Rôle      : Définit un alias pour le nom de la table qui sera écrit dans le fichier CSV
' Paramètre : Alias (string)
'-------------------------------------------------------------------------------------------------------------------------
Property Let Alias(Alias As String)

    pAlias = Trim$(Alias)
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Schema
' Rôle      : Définit un schéma pour la table
' Paramètre : Schema (string)
'-------------------------------------------------------------------------------------------------------------------------
Property Let Schema(Schema As String)

    pSchema = Trim$(Schema)
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Encodage
' Rôle      : Encodage du fichier CSV
' Paramètre : Encodage (CharsetEnum)
' Erreurs   : -631 encodage invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let Encodage(Encodage As CharsetEnum)

    Select Case Encodage
        Case AD_CHARSET_LATIN_1, AD_CHARSET_LATIN_2, AD_CHARSET_LATIN_4, AD_CHARSET_CYRILLIQUE, AD_CHARSET_GREC, AD_CHARSET_LATIN_5, AD_CHARSET_COREEN, AD_CHARSET_UTF_7, AD_CHARSET_UTF_8, AD_CHARSET_UTF_8_BOM, AD_CHARSET_CP_1250, AD_CHARSET_CP_1251, AD_CHARSET_CP_1252, AD_CHARSET_ARABE
            pEncodageAdodb = Encodage
        Case Else
            ' Si l'encodage est absent de l'enum ListeEncodage alors une erreur est retournée.
            ' La liste des encodages n'est pas exhaustive et doit être complétée si nécessaire.
            Err.Raise -631, "SQL_Exporter.Encodage", "L'encodage n'existe pas dans l'enum CharsetEnum."
    End Select

End Property

Property Get Encodage() As CharsetEnum
    
    Encodage = pEncodageAdodb
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurLigne
' Rôle      : Séparateur de lignes dans le fichier SQL
' Paramètre : SeparateurLigne (LineSeparatorsEnum)
' Erreurs   : -623 séparateur de ligne invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparateurLigne(SeparateurLigne As LineSeparatorsEnum)

    Select Case SeparateurLigne
        Case AD_LINE_SEPARATOR_CR
            pSeparateurLigneStr = vbCr
        Case AD_LINE_SEPARATOR_LF
            pSeparateurLigneStr = vbLf
        Case AD_LINE_SEPARATOR_CR_LF
            pSeparateurLigneStr = vbCrLf
        Case Else
            Err.Raise -623, "SQL_Exporter.SeparateurLigne", "Le séparateur n'existe pas dans l'enum SeparateurLigne."
    End Select

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomFichierSql
' Rôle      : Nom du fichier à exporter
' Paramètre : NomFichierSql (string)
' Erreurs   : -624 nom du fichier non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomFichierSql(NomFichierSql As String)
    
    If Trim$(NomFichierSql) = "" Then
        Err.Raise -624, "SQL_Exporter.NomFichierSql", "Le nom du fichier n'est pas renseigné."
    Else
        pNomFichierSql = NomFichierSql
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SupprimerEspacesInutilesGauche
' Rôle      : Suppression des espaces inutiles à gauche
' Paramètre : SupprimerEspacesInutilesGauche (Boolean)
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Property Let SupprimerEspacesInutilesGauche(SupprimerEspacesInutilesGauche As Boolean)

    pContratInterfaceSQL.SupprimerEspacesInutilesGauche = SupprimerEspacesInutilesGauche

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SupprimerEspacesInutilesDroite
' Rôle      : Suppression des espaces inutiles à droite
' Paramètre : SupprimerEspacesInutilesDroite(Boolean)
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Property Let SupprimerEspacesInutilesDroite(SupprimerEspacesInutilesDroite As Boolean)
    
    pContratInterfaceSQL.SupprimerEspacesInutilesDroite = SupprimerEspacesInutilesDroite

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : EcrireRequeteSQL
' Rôle      : Sortie du texte SQL (fichier ou presse-papiers)
' Paramètre : EcrireRequeteSQL (EcritureFluxEnum)
' Erreurs   : -625 valeur invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let EcrireRequeteSQL(EcrireRequeteSQL As EcritureFluxEnum)
    
    Select Case EcrireRequeteSQL
        Case ECRIRE_FLUX_FICHIER, ECRIRE_FLUX_PRESSE_PAPIERS, ECRIRE_FLUX_FICHIER_NOM_A_SAISIR
            pEcrireRequeteSQL = EcrireRequeteSQL
        Case Else
            Err.Raise -625, "CSV_Contrat_Interface.EcrireRequeteSQL", "Valeur invalide."
        End Select
        
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : GenererCompteRendu
' Rôle      : Active la génération d'un compte-rendu de la comparaison
' Paramètre : GenererCompteRendu (Boolean)
'-------------------------------------------------------------------------------------------------------------------------
Property Let GenererCompteRendu(GenererCompteRendu As Boolean)

    pGenererCompteRendu = GenererCompteRendu
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ExporterFichierSql
' Rôle      : Exporte une table vers une requête SQL
' Propriétés obligatoires :
'   - NomClasseur
'   - NomTable
'   - SeparateurLigne
'   - Encodage
'   - NomFichierSql
'   - SupprimerEspacesInutilesGauche
'   - SupprimerEspacesInutilesDroite
'   - EcrireRequeteSQL
' Paramètre : N/A
' Résultat  : requête SQL créée avec le contenu de la table
' Erreurs   : -626 nom du fichier non renseigné
'             -627 nom du classeur non renseigné
'             -628 nom de la table non renseigné
'             -629 Encodage non renseigné
'             -630 Séparateur de lignes non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ExporterFichierSql()
    
    ' Déclaration d'un nouveau fichier et des enregistrements
    Dim FichierAdodb As ADODB, sEnregListeVal As String, sEnregistrement As String, lNbreEnreg As Long, sNomFichier As String, sPressePapiers As String
    ' Suivi de l'avancement du traitement
    Dim iProgression As Integer, iProgressionPrec As Integer
    ' Ligne d'un tableau structuré
    Dim xlRowTsSrc As TS_Ligne
    ' Indices sur les lignes et colonne du tableau structuré qui contient les données
    Dim IcLig As Long, IcDernLig As Long, IcCol As Long, IcDernCol As Long, sListeCol As String
    ' Donnée formattée (Excel ou CSV)
    Dim vDataExcel As Variant, vDataExcel2 As Variant, sDataSQL As String, bErreurTrouvee As Boolean, sDescriptionErreur As String
    ' Dictionnaire des clés primaires afin de détecter les doublons
    Dim dClePrimaire As Dictionary, bClePrimaire As Boolean, sClePrimaire As String
    ' Liste des colonnes dans le contrat d'interface
    Dim ListeColonnes As Collection, sListeColCP As String, bTableSansCP As Boolean
    ' Adresse d'une colonne pour le CR
    Dim sAdrCol As String
    
    ' Vérifier que les paramètres obligatoires sont renseignés
    Select Case True
        Case pNomFichierSql = "" And pEcrireRequeteSQL = ECRIRE_FLUX_FICHIER
            Err.Raise -626, "SQL_Exporter.ExporterFichierSql", "Le nom du fichier exporté n'est pas renseigné."
        Case pNomClasseur = ""
            Err.Raise -627, "SQL_Exporter.ExporterFichierSql", "Le nom du classeur source n'est pas renseigné."
        Case pNomTable = ""
            Err.Raise -628, "SQL_Exporter.ExporterFichierSql", "Le nom de la table à exporter n'est pas renseigné."
        Case pEncodageAdodb = 0 And pEcrireRequeteSQL <> ECRIRE_FLUX_PRESSE_PAPIERS
            Err.Raise -629, "SQL_Exporter.ExporterFichierSql", "L'encodage du fichier n'est pas renseigné."
        Case pSeparateurLigneStr = ""
            Err.Raise -630, "SQL_Exporter.ExporterFichierSql", "Le séparateur de lignes du fichier n'est pas renseigné."
    End Select
    
    ' Afficher le message de début du traitement dans la console de suivi
    Select Case pEcrireRequeteSQL
        Case ECRIRE_FLUX_FICHIER_NOM_A_SAISIR
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Exporter la table """ & pNomTable & """ du classeur """ & pNomClasseur & """.")
        Case ECRIRE_FLUX_FICHIER
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Exporter la table """ & pNomTable & """ du classeur """ & pNomClasseur & """ dans le fichier """ & pNomFichierSql & """.")
        Case ECRIRE_FLUX_PRESSE_PAPIERS
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Exporter la table """ & pNomTable & """ du classeur """ & pNomClasseur & """ dans le presse-papiers.")
    End Select
    
    ' Ouverture du flux AdoDB si le résultat doit être écrit dans un fichier
    If pEcrireRequeteSQL <> ECRIRE_FLUX_PRESSE_PAPIERS Then
        Set FichierAdodb = New ADODB
        With FichierAdodb
            .TypeFichier = AD_STREAM_TYPE_TEXT
            .Encodage = pEncodageAdodb
            .ModeAcces = AD_CONNECT_MODE_WRITE
            .Ouvrir
        End With
    End If
    
    ' Récupère le nombre de lignes dans la table.
    ' Remarque : ListRows.count retourne une ligne même si le tableau structuré est vide (pb inhérent au tableaux structurés d'Excel)
    If ptsTable.IsEmpty Then
        IcDernLig = 0
    Else
        IcDernLig = ptsTable.ListObject.ListRows.Count
    End If
    lNbreEnreg = 0
    
    ' Récupère la liste des colonnes
    Set ListeColonnes = pContratInterfaceSQL.ListeColonnes
    IcDernCol = ListeColonnes.Count
    ' Vérifie si la table contient au moins une colonne clé primaire
    If pContratInterfaceSQL.ListeClesPrimaires.Count = 0 Then
        bTableSansCP = True
    Else
        bTableSansCP = False
    End If
    
    ' Concatène le nom de toutes les colonnes
    sListeCol = ""
    For IcCol = 1 To IcDernCol
        sListeCol = sListeCol & IIf(sListeCol = "", "", ",") & ListeColonnes.Item(IcCol)
    Next IcCol
    
    ' Créer le classeur de rapport s'il n'existe pas déjà (lors du traitement de plusieurs tables començant par les mêmes caractères)
    If pCompteRendu Is Nothing Then
        If pGenererCompteRendu Then
            Set pCompteRendu = New CompteRendu
            pCompteRendu.CompteRenduType = CR_TYPE_EXPORTATION
            pCompteRendu.CreerCompteRenduExportation
        End If
    End If
    
    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Contrôler les données et préparer la requête d'insertion.")
    ' Ordre INSERT + liste des colonnes
    sEnregistrement = "INSERT INTO " & IIf(pSchema = "", "", pSchema & ".") & IIf(pAlias = "", pNomTable, pAlias) & pSeparateurLigneStr & "(" & sListeCol & ")" & pSeparateurLigneStr & "VALUES"
    If pEcrireRequeteSQL = ECRIRE_FLUX_PRESSE_PAPIERS Then
        sPressePapiers = sPressePapiers & sEnregistrement
    Else
        FichierAdodb.EcrireEnregistrement (sEnregistrement)
    End If
    
    ' Pour chaque ligne de la table
    For IcLig = 1 To IcDernLig
    
        ' Réactualiser le formulaire de progression du traitement
        iProgression = CInt(IcLig / IcDernLig * 100)
        If iProgression <> iProgressionPrec Then
            iProgressionPrec = iProgression
            Formulaire.ActualiserTauxProgres (iProgression)
        End If
        ' Faire pointer un objet xlRow sur la ligne à traiter
        Set xlRowTsSrc = ptsTable.LigneParPosition(IcLig)
        ' Réinitialise les informations de la nouvelle ligne
        sEnregListeVal = ""
        sClePrimaire = ""
        sListeColCP = ""
        sEnregistrement = ""
        
        ' Parcourir toutes les colonnes
        For IcCol = 1 To IcDernCol
            ' Lecture de la valeur de la colonne (format Excel et brute)
            With xlRowTsSrc.ColumnByName(ListeColonnes.Item(IcCol))
                vDataExcel = .Value
                vDataExcel2 = .Value2
            End With
            ' Vérifier la valeur par rapport au type de donnée, et récupérer l'information si la colonne est une clé primaire
            If Not pContratInterfaceSQL.ConvertirDonneeVersSQL(vDataExcel, vDataExcel2, ListeColonnes.Item(IcCol), sDataSQL, bClePrimaire, sDescriptionErreur) Then
                bErreurTrouvee = True
                ' Si une erreur a été détectée lors des contrôles précédents
                If pGenererCompteRendu Then
                    ' Ecriture de l'erreur dans le classeur de compte-rendu
                    pCompteRendu.AjouterLigne
                    sAdrCol = xlRowTsSrc.ColumnByName(ListeColonnes.Item(IcCol)).Address
                    pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_NOM_TABLE, Valeur:=pNomTable
                    pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_NOM_COL, Valeur:=ListeColonnes.Item(IcCol)
                    pCompteRendu.CreerLienHyperTexteExportation NumeroColonne:=CR_EXPORT_NUM_COL_ADRESSE, _
                        Adresse:=pWbClasseur.FullName, _
                        SousAdresse:="'" & pNomFeuille & "'!" & sAdrCol, _
                        TexteAffiche:=sAdrCol
                    pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_VALEUR, Valeur:=vDataExcel
                    pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_DESCRIPTION, Valeur:=sDescriptionErreur
                End If
            End If
            ' Si la colonne fait partie de la clé primaire alors on concatène sa valeur à la clé primaire afin de vérifier l'unicité
            If bClePrimaire Then
                sClePrimaire = sClePrimaire & IIf(sClePrimaire = "", "", ";") & "[" & Len(vDataExcel2) & "]" & ":" & vDataExcel2
                sListeColCP = sListeColCP & IIf(sListeColCP = "", "", " / ") & ListeColonnes.Item(IcCol)
            End If
            ' Concaténer la valeur convertie au format SQL dans la listes des colonnes de la ligne
            sEnregListeVal = sEnregListeVal & IIf(sEnregListeVal = "", "", ",") & sDataSQL
        Next IcCol
        
        ' Si la table a des clés primaires alors on vérifie l'unicité des clés primaires
        If Not bTableSansCP Then
            If dClePrimaire Is Nothing Then
                Set dClePrimaire = New Dictionary
            End If
            If dClePrimaire.Exists(sClePrimaire) Then
                bErreurTrouvee = True
                ' Clé primaire en double
                If pGenererCompteRendu Then
                    pCompteRendu.AjouterLigne
                    pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_EXPORT_NUM_COL_NOM_TABLE, Valeur:=pNomTable
                    pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_EXPORT_NUM_COL_NOM_COL, Valeur:=sListeColCP
                    pCompteRendu.CreerLienHyperTexteVerification NumeroColonne:=CR_EXPORT_NUM_COL_ADRESSE, _
                        Adresse:=pWbClasseur.FullName, _
                        SousAdresse:="'" & pNomFeuille & "'!$A$" & (IcLig + CI_NUMERO_LIGNE_NOM_COLONNE), _
                        TexteAffiche:="$A$" & (IcLig + CI_NUMERO_LIGNE_NOM_COLONNE)
                    pCompteRendu.CreerLienHyperTexteVerification NumeroColonne:=CR_EXPORT_NUM_COL_ADRESSE2, _
                        Adresse:=pWbClasseur.FullName, _
                        SousAdresse:="'" & pNomFeuille & "'!$A$" & (dClePrimaire(sClePrimaire) + CI_NUMERO_LIGNE_NOM_COLONNE), _
                        TexteAffiche:="$A$" & (dClePrimaire(sClePrimaire) + CI_NUMERO_LIGNE_NOM_COLONNE)
                    pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_EXPORT_NUM_COL_VALEUR, Valeur:=sClePrimaire
                    pCompteRendu.ModifierColonneVerification NumeroColonne:=CR_EXPORT_NUM_COL_DESCRIPTION, Valeur:="La clé primaire est en doublon aux lignes " & dClePrimaire(sClePrimaire) + CI_NUMERO_LIGNE_NOM_COLONNE & " et " & IcLig + CI_NUMERO_LIGNE_NOM_COLONNE & "."
                End If
            Else
                dClePrimaire.Add sClePrimaire, IcLig
            End If
        End If
        
        ' Ecriture de la ligne dans le fichier
        sEnregistrement = IIf(IcLig = 1, "", ",") & pSeparateurLigneStr & "(" & sEnregListeVal & ")"
        lNbreEnreg = lNbreEnreg + 1
        If pEcrireRequeteSQL = ECRIRE_FLUX_PRESSE_PAPIERS Then
            sPressePapiers = sPressePapiers & sEnregistrement
        Else
            FichierAdodb.EcrireEnregistrement (sEnregistrement)
        End If
        
    Next IcLig
    
    ' Fin de requête
    sEnregistrement = pSeparateurLigneStr & ";" & pSeparateurLigneStr
    If pEcrireRequeteSQL = ECRIRE_FLUX_PRESSE_PAPIERS Then
        sPressePapiers = sPressePapiers & sEnregistrement
    Else
        FichierAdodb.EcrireEnregistrement (sEnregistrement)
    End If
    ' Si une erreur a été trouvée alors on affiche un message d'échéc de l'exportation dans la console ou le compte-rendu
    If bErreurTrouvee Then
        Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Echec de l'exportation vers une requête Sql.")
        If pGenererCompteRendu Then
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Consulter le compte-rendu afin de corriger les erreurs.")
        Else
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Faire une vérification des tables afin d'obtenir la liste des erreurs.")
        End If
    Else
        Select Case pEcrireRequeteSQL
            ' Exportation d'une table depuis la feuille Excel vers un fichier dont le nom n'est pas encore connu
            Case ECRIRE_FLUX_FICHIER_NOM_A_SAISIR
                ' Si le nom du fichier n'est pas renseigné alors une boite de dialogue est affichée afin de le saisir
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Sélectionner le nom du fichier SQL.")
                sNomFichier = OuvrirBoiteDialogueFichier(TypeBoiteDialogue:=BOITE_DIALOGUE_APPLICATION_ENREGISTRER_SOUS, _
                    Chemin:=pNomFichierSql & pNomTable & ".sql", _
                    FileFilter:="SQL file (*.sql),*.sql")
                ' Si aucun nom de fichier n'a été sélectionné alors l'exportation est annulée.
                If sNomFichier = "" Then
                    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Aucun fichier n'a été sélectionné. Traitement annulé.")
                    If pGenererCompteRendu Then
                        pCompteRendu.AjouterLigne
                        pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_NOM_TABLE, Valeur:=pNomTable
                        pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_DESCRIPTION, Valeur:="Exportation du fichier SQL annulée."
                    End If
                    bErreurTrouvee = True
                    FichierAdodb.Fermer
                Else
                    pNomFichierSql = sNomFichier
                    With Formulaire
                        .AfficherTexte (Format$(Now, "hh:mm:ss") & " Ecriture de la requête dans le fichier """ & pNomFichierSql & """.")
                        .TextBoxNomFichier.Value = sNomFichier
                    End With
                    ' Ecriture des enregistrements dans un fichier
                    With FichierAdodb
                        .NomFichier = pNomFichierSql
                        .EnregistrerSous
                        .Fermer
                    End With
                    Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Compte-rendu du traitement : " & lNbreEnreg & IIf(lNbreEnreg = 1, " enregistrement écrit", " enregistrements écrits") & " dans le fichier """ & pNomFichierSql & """.")
                End If
            ' Exportation d'une table depuis le formulaire vers un fichier dont le nom a été saisi dans le formulaire
            Case ECRIRE_FLUX_FICHIER
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Ecriture de la requête dans le fichier """ & pNomFichierSql & """.")
                ' Ecriture des enregistrements dans un fichier
                With FichierAdodb
                    .NomFichier = pNomFichierSql
                    .EnregistrerSous
                    .Fermer
                End With
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Compte-rendu du traitement : " & lNbreEnreg & IIf(lNbreEnreg = 1, " enregistrement écrit", " enregistrements écrits") & " dans le fichier """ & pNomFichierSql & """.")
            Case ECRIRE_FLUX_PRESSE_PAPIERS
                ' Copie des enregistrements dans le presse-papiers
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Copier la requête dans le presse-papiers.")
                Call EcrirePressePapiers(sPressePapiers)
                Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Compte-rendu du traitement : " & lNbreEnreg & IIf(lNbreEnreg = 1, " enregistrement écrit", " enregistrements écrits") & " dans le presse-papiers.")
        End Select
    End If
    
    ' Si aucune erreur n'a été trouvée pendant les contrôles
    If Not bErreurTrouvee Then
        If pGenererCompteRendu Then
            pCompteRendu.AjouterLigne
            pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_NOM_TABLE, Valeur:=pNomTable
            pCompteRendu.ModifierColonneExportation NumeroColonne:=CR_EXPORT_NUM_COL_DESCRIPTION, Valeur:=lNbreEnreg & IIf(lNbreEnreg = 1, " enregistrement écrit", " enregistrements écrits") & " dans le fichier """ & pNomFichierSql & """."
        End If
    End If
    
    ' Ajuster le contenu du tableau structuré
    If pGenererCompteRendu Then
        pCompteRendu.AutoFit
    End If
    
    Set dClePrimaire = Nothing
    Set ListeColonnes = Nothing
    Set FichierAdodb = Nothing
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : Class_Terminate
' Rôle      : Libère proprement les objets internes.
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Class_Terminate()
    
    Set pContratInterfaceSQL = Nothing
    Set ptsTable = Nothing

End Sub
