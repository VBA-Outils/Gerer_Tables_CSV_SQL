VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SQL_Generer_Insert"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'
' https://github.com/VBA-Outils/Gerer-Tables-Parametrage
'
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
' | Module de classe : SQL_Generer_Insert                                                                                |
' | Descritpion      : Générateur de requêtes d'insertion à partir d'un SELECT                                           |
' |                    Le but est de pouvoir extraire des données issues d'un SELECT puis de les insérer dans une requête|
' |                    INSERT. L'usage de cette requête est de recopier les données d'une base vers une autre (mais sans |
' |                    modifier les clés)                                                                                |
' | Exemple          : SELECT 'INSERT INTO td_produit (it_produit,id_produit) VALUES (' || cast(it_produit as varchar)   |
' |                    || ', ' ||  '''' || Replace$(id_produit,'''','''''') || ')' FROM td_produit;                      |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Nom                            | Type               | Description                                                    |
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | NomClasseur                    | String             | Nom du classeur Excel dans lequel sera importé le fichier Sql  |
' | NomTable                       | String             | Nom de la table à exporter                                     |
' | Encodage                       | CharsetEnum        |                                                                |
' | NomFichierSql                  | String             | Nom du fichier à exporter                                      |
' | EcrireContenu                  | EcritureFluxEnum   | Définir où la requête doit être écrite (fichier ou             |
' |                                |                    | presse-papiers)                                                |
' +--------------------------------+--------------------+----------------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | GenererRequeteExtraction       | Génère la requête d'extraction                                                      |
' +--------------------------------+-------------------------------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -640   | Le classeur dont le nom est & NomClasseur & n'est pas ouvert.                                               |
' | -641   | Le classeur doit être défini avant le nom de la table.                                                      |
' | -642   | Le nom de la table n'est pas renseigné.                                                                     |
' | -643   | Le nom du fichier n'est pas renseigné.                                                                      |
' | -648   | L'encodage n'existe pas dans l'enum CharsetEnum.                                                            |
' | -644   | EcrireContenu Valeur invalide.                                                                              |
' | -645   | Le nom du fichier exporté n'est pas renseigné.                                                              |
' | -646   | Le nom du classeur source n'est pas renseigné.                                                              |
' | -647   | Le nom de la table à exporter n'est pas renseigné.                                                          |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text
Option Base 1

' Classeur qui contient la table à mettre à jour
Private pNomClasseur As String
Private pWbClasseur As Workbook

' Nom de la table
Private pNomTable As String

' Nom du fichier qui contient la requête SQL
Private pNomFichierSql As String
' Encodage du fichier
Private pEncodageAdodb As CharsetEnum

' Contrat d'interface de la structure de la table
Private pContratInterfaceSQL As New SQL_Contrat_Interface

' Ecriture de la requête dans le presse-papiers ou un fichier
Private pEcrireContenu As EcritureFluxEnum

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomClasseur
' Rôle      : Nom du classeur Excel depuis lequel sera exporté le fichier CSV
' Paramètre : NomClasseur (string)
' Erreurs   : -640 Classeur non ouvert
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomClasseur(NomClasseur As String)
    
    Dim bClasseurExiste As Boolean, wbClasseur As Workbook
    
    ' Vérifie que le nom du classeur corrrespond à un classeur ouvert
    For Each wbClasseur In Workbooks
        If StrComp(wbClasseur.Name, NomClasseur) = 0 Then
            pNomClasseur = NomClasseur
            Set pWbClasseur = wbClasseur
            bClasseurExiste = True
            Exit For
        End If
    Next wbClasseur
    If Not bClasseurExiste Then
        Err.Raise -640, "SQL_Exporter.NomClasseur", "Le classeur dont le nom est """ & NomClasseur & """ n'est pas ouvert."
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomTable
' Rôle      : charge le contrat d'interface de la table dans un dictionnaire
' Paramètre : NomTable (string)
' Erreurs   : -641 Classeur non défini
'             -642 Nom de table non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomTable(NomTable As String)

    Dim wsFeuille As Worksheet, bTableExiste As Boolean
    
    ' Le classeur qui contient le contrat d'interface doit être défini avant le nom de la table
    Select Case True
        Case pNomClasseur = ""
            Err.Raise -641, "SQL_Exporter.NomTable", "Le classeur doit être défini avant le nom de la table."
        Case Trim$(NomTable) = ""
            Err.Raise -642, "SQL_Exporter.NomTable", "Le nom de la table n'est pas renseigné."
    End Select
    
    pNomTable = NomTable
    ' Charger le contrat d'interface
    With pContratInterfaceSQL
        .Classeur = pWbClasseur
        .NomTableauStructureCI = TS_CTR_INTERFACE_NOM
        .NomTable = pNomTable
    End With
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomFichierSql
' Rôle      : Nom du fichier à exporter
' Paramètre : NomFichierSql (string)
' Erreurs   : -643 nom du fichier non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomFichierSql(NomFichierSql As String)
    
    If Trim$(NomFichierSql) = "" Then
        Err.Raise -643, "SQL_Exporter.NomFichierSql", "Le nom du fichier n'est pas renseigné."
    Else
        pNomFichierSql = NomFichierSql
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Encodage
' Rôle      : Encodage du fichier CSV
' Paramètre : Encodage (CharsetEnum)
' Erreurs   : -648 encodage invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let Encodage(Encodage As CharsetEnum)

    Select Case Encodage
        Case AD_CHARSET_LATIN_1, AD_CHARSET_LATIN_2, AD_CHARSET_LATIN_4, AD_CHARSET_CYRILLIQUE, AD_CHARSET_GREC, AD_CHARSET_LATIN_5, AD_CHARSET_COREEN, AD_CHARSET_UTF_7, AD_CHARSET_UTF_8, AD_CHARSET_UTF_8_BOM, AD_CHARSET_CP_1250, AD_CHARSET_CP_1251, AD_CHARSET_CP_1252, AD_CHARSET_ARABE
            pEncodageAdodb = Encodage
        Case Else
            ' Si l'encodage est absent de l'enum ListeEncodage alors une erreur est retournée.
            ' La liste des encodages n'est pas exhaustive et doit être complétée si nécessaire.
            Err.Raise -648, "SQL_Exporter.Encodage", "L'encodage n'existe pas dans l'enum CharsetEnum."
    End Select

End Property

Property Get Encodage() As CharsetEnum
    
    Encodage = pEncodageAdodb
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : EcrireContenu
' Rôle      : Sortie du texte SQL (fichier ou presse-papiers)
' Paramètre : EcrireContenu (EcritureFluxEnum)
' Erreurs   : -644 valeur invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let EcrireContenu(EcrireContenu As EcritureFluxEnum)
    
    Select Case EcrireContenu
        Case ECRIRE_FLUX_FICHIER, ECRIRE_FLUX_PRESSE_PAPIERS, ECRIRE_FLUX_FICHIER_NOM_A_SAISIR
            pEcrireContenu = EcrireContenu
        Case Else
            Err.Raise -644, "CSV_Contrat_Interface.EcrireContenu", "EcrireContenu Valeur invalide."
        End Select
        
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : GenererRequeteExtraction
' Rôle      : Exporter la structure d'une table dans une requête SQL
' Propriétés obligatoires :
'   - NomClasseur
'   - NomTable
'   - SeparateurLigne
'   - Encodage
'   - NomFichierSql
'   - EcrireContenu
' Paramètre : N/A
' Résultat  : requête SQL créée avec la conversion des types de données
' Erreurs   : -645 nom du fichier non renseigné
'             -646 nom du classeur non renseigné
'             -647 nom de la table non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Public Sub GenererRequeteExtraction()
    
    ' Déclaration d'un nouveau fichier
    Dim FichierAdodb As ADODB
    ' Ligne d'un tableau structuré
    Dim xlRow As TS_Ligne
    ' Indice pour la liste des colonnes
    Dim IcCol As Long, IcDernCol As Long
    Dim ListeColonnes As Collection
    ' Caractéristique d'une colonne
    Dim Colonne As SQL_Colonne, sNomCol As String, sListeCol As String, sListeVal As String
    ' Requête à générer
    Dim sRequete As String
    
    ' Vérifier que les paramètres obligatoires sont renseignés
    Select Case True
        Case pNomFichierSql = "" And pEcrireContenu = ECRIRE_FLUX_FICHIER
            Err.Raise -645, "SQL_Exporter.ExporterFichierSql", "Le nom du fichier exporté n'est pas renseigné."
        Case pNomClasseur = ""
            Err.Raise -646, "SQL_Exporter.ExporterFichierSql", "Le nom du classeur source n'est pas renseigné."
        Case pNomTable = ""
            Err.Raise -647, "SQL_Exporter.ExporterFichierSql", "Le nom de la table à exporter n'est pas renseigné."
    End Select
    
    Select Case pEcrireContenu
        Case ECRIRE_FLUX_FICHIER_NOM_A_SAISIR
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Générer la requête de la table """ & pNomTable & """ du classeur """ & pNomClasseur & """.")
        Case ECRIRE_FLUX_FICHIER
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Générer la requête de la table """ & pNomTable & """ du classeur """ & pNomClasseur & """ dans le fichier """ & pNomFichierSql & """.")
        Case ECRIRE_FLUX_PRESSE_PAPIERS
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Générer la requête de la table """ & pNomTable & """ du classeur """ & pNomClasseur & """ dans le presse-papiers.")
    End Select
    
    ' Nouvelle requête
    sRequete = sRequete & "SELECT "
    sListeCol = "'INSERT INTO " & pNomTable & " ("
    sListeVal = ""
    
    ' Récupère la liste des colonnes dans le tableau structuré
    Set ListeColonnes = pContratInterfaceSQL.ListeColonnes
    IcDernCol = ListeColonnes.Count
    
    For IcCol = 1 To IcDernCol
        
        sNomCol = ListeColonnes.Item(IcCol)
        Set Colonne = pContratInterfaceSQL.CaracteristiqueDonnee(sNomCol)
        
        ' Si Valeur déjà présente, on ajoute le séparateur
        If sListeVal <> "" Then
            sListeCol = sListeCol & ","
            sListeVal = sListeVal & " || ', ' || "
        End If
        
        ' Concatène le nom de la colonne dans la liste des colonnes
        sListeCol = sListeCol & sNomCol
       
        ' Si la colonne peut être null
        If Colonne.EstNull Then
            Select Case Colonne.DataType
                Case SQL_DATA_TYPE_BIGINT, SQL_DATA_TYPE_INTEGER, SQL_DATA_TYPE_SMALLINT, SQL_DATA_TYPE_BOOLEAN, SQL_DATA_TYPE_DECIMAL, SQL_DATA_TYPE_NUMERIC, SQL_DATA_TYPE_DOUBLE_PRECISION, SQL_DATA_TYPE_REAL
                    sListeVal = sListeVal & "coalesce(cast(" & sNomCol & " as varchar), 'Null')"
                Case SQL_DATA_TYPE_DATE, SQL_DATA_TYPE_TIME_WITHOUT_TIME_ZONE, SQL_DATA_TYPE_TIMESTAMP_WITHOUT_TIME_ZONE
                    sListeVal = sListeVal & "coalesce('''' || " & sNomCol & " || '''', 'Null')"
                Case SQL_DATA_TYPE_CHARACTER, SQL_DATA_TYPE_CHARACTER_VARYING, SQL_DATA_TYPE_TEXT
                    sListeVal = sListeVal & " '''' || " & "Replace$(" & sNomCol & ",'''','''''')" & " || '''' "
            End Select
        Else
            Select Case Colonne.DataType
                Case SQL_DATA_TYPE_BIGINT, SQL_DATA_TYPE_INTEGER, SQL_DATA_TYPE_SMALLINT, SQL_DATA_TYPE_BOOLEAN, SQL_DATA_TYPE_DECIMAL, SQL_DATA_TYPE_NUMERIC, SQL_DATA_TYPE_DOUBLE_PRECISION, SQL_DATA_TYPE_REAL
                    sListeVal = sListeVal & "cast(" & sNomCol & " as varchar)"
                Case SQL_DATA_TYPE_DATE, SQL_DATA_TYPE_TIME_WITHOUT_TIME_ZONE, SQL_DATA_TYPE_TIMESTAMP_WITHOUT_TIME_ZONE
                    sListeVal = sListeVal & "'''' || " & sNomCol & " || '''' "
                Case SQL_DATA_TYPE_CHARACTER, SQL_DATA_TYPE_CHARACTER_VARYING, SQL_DATA_TYPE_TEXT
                    sListeVal = sListeVal & " '''' || " & "Replace$(" & sNomCol & ",'''','''''')" & " || '''' "
            End Select
        End If
   
    Next IcCol
   
    If sRequete <> "" Then
        sRequete = sRequete & sListeCol & ") VALUES (' || " & sListeVal & " || ')' FROM " & pNomTable & ";" & vbCrLf
    End If
    
    Select Case pEcrireContenu
        Case ECRIRE_FLUX_FICHIER_NOM_A_SAISIR, ECRIRE_FLUX_FICHIER
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Ecriture de la requête dans le fichier """ & pNomFichierSql & """")
            Set FichierAdodb = New ADODB
            ' Ouverture du flux AdoDB
            With FichierAdodb
                .TypeFichier = AD_STREAM_TYPE_TEXT
                .Encodage = pEncodageAdodb
                .ModeAcces = AD_CONNECT_MODE_WRITE
                .Ouvrir
                .EcrireEnregistrement (sRequete)
                .NomFichier = pNomFichierSql
                .EnregistrerSous
                .Fermer
            End With
            Set FichierAdodb = Nothing
        Case ECRIRE_FLUX_PRESSE_PAPIERS
            Formulaire.AfficherTexte (Format$(Now, "hh:mm:ss") & " Copier la requête dans le presse-papiers.")
            Call EcrirePressePapiers(sRequete)
    End Select
    
    Set ListeColonnes = Nothing
   
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : Class_Terminate
' Rôle      : Libère proprement les objets internes.
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Class_Terminate()
    
    Set pContratInterfaceSQL = Nothing

End Sub
