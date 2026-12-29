# Limitations connues, risques acceptés et bilan d'audit

Ce document présente les décisions de conception, les limites fonctionnelles et les points de vigilance identifiés lors de l'audit du projet VBA de gestion de tableaux structurés Excel et d'import/export CSV et SQL.

> **Périmètre** : ce bilan reprend les conclusions des échanges d'audit. Les corrections indiquées comme réalisées ont été signalées par le développeur ; leur présence dans la dernière version du classeur n'a pas toutes été revérifiée. Les tests fonctionnels mentionnés ont été effectués par le développeur.

## 1. Risques explicitement acceptés

| Domaine | Risque ou limitation | Décision et justification |
|---|---|---|
| Sauvegarde des données | Certaines opérations destructives ne créent pas de sauvegarde automatique. | Risque accepté : réaliser une copie du classeur avant traitement lorsque nécessaire. |
| Transactions | En cas d'erreur, les modifications déjà effectuées ne sont pas systématiquement annulées. | Pas de mécanisme transactionnel général, pour éviter une complexité disproportionnée. |
| Entiers `bigint` | Excel peut perdre de la précision sur les grands entiers, notamment au-delà de 15 chiffres significatifs. | Conservation du traitement numérique ; cas jugé peu probable. Aucun test spécifique `bigint` n'a été effectué. |
| Convention `Null` | La chaîne `"Null"` sert d'indicateur de valeur nulle et ne peut pas être distinguée d'une donnée textuelle identique. | Convention volontaire, jugée adaptée aux données attendues. |
| Clés étrangères | L'unicité des valeurs de la colonne référencée n'est pas vérifiée automatiquement. | Vérification préalable de la table référencée confiée à l'utilisateur. |
| Chaînes vides dans les clés étrangères | Pas de traitement particulier ajouté pour les chaînes vides. | Conservation du comportement existant et des contrôles de recherche. |
| Horodatages | La précision temporelle est limitée par les traitements retenus. | Précision supérieure non prioritaire pour l'usage prévu. |
| Noms de tables | Une normalisation/troncature à 31 caractères peut créer des collisions de noms. | Pas de génération automatique de noms uniques, cas jugé rare. |

## 2. Limitations fonctionnelles conservées

| Domaine | Fonctionnement conservé | Conséquence possible |
|---|---|---|
| Renommage des tables | Les références ne sont pas automatiquement propagées vers le nouveau nom. | Une référence à l'ancien nom peut être effacée lors de la réactualisation. |
| Renommage des colonnes | Les références vers un ancien nom d'attribut ne sont pas automatiquement renommées. | Une clé étrangère devenue invalide peut être effacée. |
| Ordre des lignes | Les lignes manquantes insérées par la comparaison sont ajoutées à la fin du tableau. | L'ordre des lignes peut différer entre les deux tables. |
| Tables sans clé primaire | Toutes les colonnes servent de clé de comparaison. | Des lignes identiques peuvent être considérées comme des doublons. |
| Rapports partiellement créés | Pas de fermeture/suppression automatique systématique d'un classeur de rapport après échec de création. | Un classeur incomplet peut rester ouvert. |
| Capacité des comptes rendus | Limite applicative de 65 000 anomalies. | Le traitement s'arrête lorsque la limite est dépassée. |

## 3. Points de vigilance non explicitement acceptés

Ces éléments ont été relevés sans décision explicite de les accepter définitivement. Ils ne constituent pas tous des défauts démontrés.

| Domaine | Point à surveiller | Priorité indicative |
|---|---|---|
| `CSV_Importer` | Dépendance à `ActiveWorkbook` immédiatement après `Workbooks.OpenText`. | Faible |
| `CompteRendu` | Le compteur d'anomalies n'est initialisé qu'à la création de l'instance ; attention à sa réutilisation pour plusieurs rapports. | Faible |
| `Preferences` | En cas d'échec lors du changement de classeur, les références de l'instance peuvent conserver l'ancienne configuration. | Faible |
| Nettoyage après erreur | Une opération de restauration peut elle-même échouer ; vérifier le signalement et la poursuite des autres nettoyages. | Faible à moyenne |
| Vérification des clés étrangères | Initialisation répétée des tables référencées, pouvant affecter les performances sur de grands volumes. | Faible, à mesurer avant optimisation |

## 4. Corrections réalisées au cours de l'audit

Les corrections suivantes ont été déclarées réalisées au fil des échanges :

- **Clés primaires composites** : construction sécurisée pour éviter les collisions entre composants.
- **Clés primaires nulles** : rejet des valeurs nulles par les contrats d'interface et contrôle de cohérence du contrat.
- **Doublons de clés** : arrêt de la comparaison lorsqu'un doublon est détecté dans l'un des deux fichiers.
- **Fichiers CSV vides** : contrôle explicite et correction de l'importation, y compris selon les options d'en-têtes.
- **Réactualisation des clés étrangères** : harmonisation des séparateurs utilisés pour créer et vérifier les listes de clés.
- **Protection des feuilles** : meilleure conservation de l'état initial et restauration après erreur.
- **Environnement Excel** : déplacement de l'activation du gestionnaire d'erreurs avant `EnableCancelKey` et renforcement du nettoyage.
- **Collages multicellules** : remplacement de certains `Application.Undo` par `ClearContents` ; tests satisfaisants, notamment avec `bigint` et les longueurs incompatibles.
- **Flux ADODB** : nettoyage des flux temporaires et vérification de l'export UTF-8 sans perte de données constatée.

## Bonnes pratiques d'utilisation

1. Effectuer une **copie du classeur** avant une opération susceptible de supprimer ou remplacer des données importantes.
2. **Vérifier les tables référencées** avant l'exportation, notamment l'unicité des valeurs attendues.
3. Respecter la convention **`Null`** pour les valeurs nulles.
4. Éviter les grands entiers dont la précision doit être garantie intégralement par Excel.
5. Contrôler les références après un renommage de table ou de colonne.
6. Consulter les comptes rendus d'anomalies et tenir compte de leur limite de capacité.

---

**Statut** : synthèse de l'audit et des décisions de conception. Ce document ne constitue pas une garantie d'absence de défauts dans toutes les conditions d'utilisation.
