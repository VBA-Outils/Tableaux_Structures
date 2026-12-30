# Documentation technique de la bibliothèque `TS_`

Cette référence décrit l'API extraite des classes VBA `TS_` du classeur de travail. Les signatures sont issues du code analysé. Les comportements et limites signalés ci-dessous doivent être pris en compte lors de l'intégration dans un autre classeur.

## 1. Architecture

| Classe | Objet ou fonction principale | Dépendances internes |
|---|---|---|
| `TS_Tableau` | Tableau structuré `ListObject` | `TS_Ligne`, `TS_Colonne`, `TS_Filtre_Liste` |
| `TS_Ligne` | Ligne `ListRow` | `TS_Tableau`, `TS_Colonne` |
| `TS_Colonne` | Colonne `ListColumn` | `TS_Tableau` |
| `TS_Filtre_Liste` | Sauvegarde des filtres | `TS_Filtre_Caracteristiques` |
| `TS_Filtre_Caracteristiques` | Description d'un filtre Excel | `Filter`, `ListObject` |

Les objets Excel sont fournis par la bibliothèque d'objets Excel dans un projet VBA hébergé par Excel.

## 2. `TS_Tableau`

### Initialisation

```vb
Public Sub Init(ByVal NomTableau As String, _
                Optional ByVal NomIndex As String, _
                Optional ByVal Classeur As Workbook, _
                Optional ByVal NomFeuille As String)
```

`NomTableau` désigne le **nom du tableau structuré Excel**, pas nécessairement le nom de sa feuille. `NomIndex` désigne la colonne utilisée pour les recherches `LigneParIndex` et `PremiereLigneParIndex`. Il est recommandé de fournir explicitement `Classeur` et `NomFeuille` pour éviter toute ambiguïté de contexte.

### Propriétés publiques

| Propriété | Type | Usage |
|---|---|---|
| `ListObject` | `ListObject` | Accès à l'objet Excel sous-jacent. |
| `HeaderRowRange` | `Long` | Numéro de ligne de l'en-tête. |
| `IsEmpty` | `Boolean` | Détection d'un tableau sans données selon l'implémentation. |
| `LigneNonTrouvee` | `Boolean` | Indique l'échec de la dernière recherche par index. |
| `FinRechercheParIndex` | `Boolean` | Indique la fin du parcours des correspondances. |

### Méthodes publiques

| Méthode | Signature simplifiée | Rôle |
|---|---|---|
| `HasColumn` | `(NomColonne As String) As Boolean` | Tester l'existence d'une colonne. |
| `AjouterLigne` | `(Optional Position As Long = 0) As TS_Ligne` | Ajouter une ligne et retourner son objet. |
| `AjouterColonne` | `(NomColonne As String, Optional Position As Long = 0)` | Ajouter une colonne. |
| `LigneParPosition` | `(Position As Long) As TS_Ligne` | Accéder à une ligne par position dans le tableau. |
| `LigneParIndex` | `(IndexValue As Variant, Optional MatchCase As Boolean = False) As TS_Ligne` | Rechercher une valeur entière dans la colonne d'index. |
| `PremiereLigneParIndex` | `(Optional IndexValue As String, Optional MatchCase As Boolean = False) As TS_Ligne` | Démarrer une recherche parcourable. |
| `LigneSuivanteParIndex` | `() As TS_Ligne` | Obtenir la correspondance suivante. |
| `Colonne` | `(Index As Variant) As TS_Colonne` | Accéder à une colonne. |
| `NumeroColonne` | `(Name As String) As Long` | Obtenir la position d'une colonne. |
| `Delete` | `()` | Supprimer les lignes/données selon l'implémentation de la classe. |
| `AutoFit` | `()` | Ajuster les largeurs. |
| `EffacerFiltres` | `()` | Effacer les filtres actifs. |
| `SauvegarderFiltres` | `()` | Mémoriser les filtres. |
| `RestaurerFiltres` | `()` | Réappliquer les filtres mémorisés. |
| `CopierVers` | `(Target As TS_Tableau)` | Copier les données et formats vers une destination. |
| `CopierColonnesVers` | `(Target As TS_Tableau)` | Copier les colonnes communes par leur nom, avec leurs formats. |

### Recherche par index

`LigneParIndex` utilise `Range.Find` avec `LookIn:=xlValues`, `LookAt:=xlWhole` et un paramètre `MatchCase` facultatif. La recherche nécessite un nom d'index renseigné. En cas d'absence de correspondance, elle retourne `Nothing` et renseigne `LigneNonTrouvee`.

**Attention** : la recherche appelle `EffacerFiltres` avant d'effectuer `Find`. Sauvegardez les filtres en amont lorsque leur état doit être conservé.

```vb
Dim t As New TS_Tableau
Dim ligne As TS_Ligne

t.Init "TableClients", "ID", ThisWorkbook, "Clients"
Set ligne = t.LigneParIndex("C001")
If Not t.LigneNonTrouvee Then
    Debug.Print ligne.ColumnByName("Nom").Value2
End If
```

### Copie

- `CopierVers` réalise une copie globale des données (`Value2`) et des formats, avec redimensionnement de la destination selon le nombre de lignes source.
- `CopierColonnesVers` parcourt les colonnes source et copie uniquement celles dont le nom existe aussi dans la destination. La méthode copie les valeurs et les formats, et redimensionne le nombre de lignes.
- Dans la version analysée, `CopierColonnesVers` quitte immédiatement si la source n'a pas de `DataBodyRange` : cela **ne vide pas automatiquement** une destination non vide. Prévoyez ce cas si une synchronisation vers une table vide est attendue.
- La copie peut écraser les valeurs existantes dans la destination ; sauvegardez les données importantes avant une opération destructive.

## 3. `TS_Ligne`

Objet représentant une ligne d'un tableau structuré.

| Membre | Usage |
|---|---|
| `ListRow`, `Parent`, `Position`, `Range`, `Address`, `IsEmpty` | Accès à la ligne et à son contexte. |
| `Value(Name)` (`Get` / `Let`) | Lire ou écrire une valeur par nom de colonne. |
| `ColumnByPosition(Position)` | Obtenir la cellule d'une colonne par position. |
| `ColumnByName(Name)` | Obtenir la cellule d'une colonne par nom. |
| `Colonne(ColumnId) As TS_Colonne` | Obtenir un objet colonne. |
| `SetValue(ColumnId, Value)` / `GetValue(ColumnId)` | Écriture et lecture par identifiant de colonne. |
| `ClearContents()` | Effacer le contenu de la ligne. |
| `Delete()` | Supprimer la ligne. |
| `Init(ListRow, Parent)` | Initialiser depuis un `ListRow` et son tableau parent. |

Exemple :

```vb
Dim ligne As TS_Ligne
Set ligne = t.LigneParPosition(1)
ligne.Value("Nom") = "Durand"
Debug.Print ligne.Value("Nom")
```

## 4. `TS_Colonne`

Objet représentant une colonne d'un tableau structuré.

| Membre | Usage |
|---|---|
| `Parent`, `listColumn`, `Name`, `Index` | Métadonnées et accès à l'objet Excel. |
| `IsEmpty` | Déterminer si la colonne est vide selon la logique de la classe. |
| `TotalValue` | Accéder à la valeur de total. |
| `Init(listColumn, Parent)` | Initialiser depuis un `ListColumn` et son tableau parent. |
| `ClearContents()` | Effacer les valeurs de la colonne. |
| `SetValue(RowIndex, Value)` | Affecter une valeur à une ligne. |
| `GetValue(RowIndex)` | Lire une valeur à une ligne. |

## 5. Filtres : `TS_Filtre_Liste` et `TS_Filtre_Caracteristiques`

### `TS_Filtre_Liste`

| Membre | Usage |
|---|---|
| `Count` | Nombre de filtres mémorisés. |
| `Item(Index)` | Accéder à une caractéristique de filtre. |
| `Sauvegarder(TableauStructure As ListObject)` | Enregistrer l'état des filtres. |
| `Restaurer(TableauStructure As ListObject)` | Réappliquer les filtres. |
| `ReinitialiserSauvegarde()` | Effacer l'état mémorisé. |

### `TS_Filtre_Caracteristiques`

| Membre | Usage |
|---|---|
| `NomColonne` | Nom de la colonne filtrée. |
| `Active` | Indicateur d'activation du filtre. |
| `Operator` | Opérateur du filtre. |
| `IsMultiSelection` | Indicateur de sélection multiple. |
| `LoadFromFilter(NomColonne, Filtre As Filter)` | Charger les caractéristiques d'un filtre Excel. |
| `Apply(TableauStructure As ListObject)` | Réappliquer le filtre. |

Ces classes sont utilisées en interne par `TS_Tableau.SauvegarderFiltres` et `TS_Tableau.RestaurerFiltres`.

## 7. Précautions et limites

1. **Tableau préexistant** : l'initialisation attend un `ListObject` existant et correctement nommé.
2. **Classeur explicite** : préférez `ThisWorkbook` ou une référence `Workbook` explicite.
3. **Filtres** : certaines recherches retirent les filtres actifs ; sauvegardez/restaurez-les si nécessaire.
4. **Tables vides** : les classes incluent des traitements spécifiques, mais vérifiez les opérations de copie et de recherche sur un tableau sans données.
5. **Données textuelles** : les copies par `Value2` visent à limiter les conversions implicites ; vérifiez le format des colonnes destination lorsque des zéros initiaux doivent être préservés.
6. **Modifications destructives** : suppression de lignes et copie peuvent altérer les données existantes ; travaillez sur une copie lors des premiers essais.

## 8. Conseils pour les contributeurs

- Conserver les noms publics des classes et méthodes pour préserver la compatibilité.
- Ajouter un test Excel pour chaque correction touchant aux tableaux vides, filtres, recherches ou copies.
- Documenter les changements de comportement et les éventuels effets sur les performances.
- Vérifier les dépendances avant d'ajouter un appel à un module non inclus dans le dépôt.

---

**État de la documentation** : préparée par lecture statique du code VBA. Les exemples doivent être vérifiés dans un classeur de démonstration avant une publication présentée comme entièrement testée.
