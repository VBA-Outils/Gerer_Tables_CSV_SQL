Attribute VB_Name = "Version"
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
' |  1.01   | 04/12/2026 | Ne pas afficher les suppressions d'espaces inutiles avec l'importation OpenText               |
' |         |            | Masquer la saisie du séparateur CSV si "Autre" n'est pas sélectionné dans la liste déroulante |
' |         |            | Déplacer la case à cocher "Générer un compte-rendu" au-dessus de "colorier les données        |
' |         |            | modifiées"                                                                                    |
' |         |            | Ajout de la fonctionnalité OpnText pour le chargement d'un fichier CSV.                       |
' |         |            | Le séparateur de ligne n'est pas utilisé par OpenText lors de l'importation, il peut être     |
' |         |            | masqué dans le formulaire pour openText.                                                      |
' |  1.02   | 16/12/2026 | Supprimer les indicateurs de texte présents dans les en-têtes lors de l'importation d'un      |
' |         |            | fichier CSV.                                                                                  |
' |         |            | Remplacer toutes les fonctions par leur équivalente suffixée par $.                           |
' |         |            | Désactivtion de l'interception des erreurs dans la gestion des erreurs.                       |
' |  1.03   | 20/12/2026 | Ajout du modute d'exportation / importation de composants VBA                                 |
' |         |            | Optimisation du fichier binaire                                                               |
' |  1.04   | 22/12/2026 | Ajout du nom de la feuille dans la méthode d'initialisation des TS afin d'optimiser les accès |
' |         |            | Ajout d'une limite en nombre d'erreurs à cause de la limite de liens par feuille.             |
' |         |            | Vérifier que le contrat d'interface existe dans le classeur de travail.                       |
' |         |            | Correctifs : robustesse du code, recherche des défauts avérés avec une IA.                    |
' +---------+------------+-----------------------------------------------------------------------------------------------+

Global Const VERSION_GERER_TABLES_MODELE = "1.04"
