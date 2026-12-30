# TS_Tableau : bibliothèque VBA pour les tableaux structurés Excel

Une bibliothèque de classes VBA pour manipuler les **tableaux structurés Excel** (`ListObject`) avec une interface orientée objet : lignes, colonnes, recherches par index, filtres et copies entre tableaux.

Ce dépôt est consacré **uniquement aux composants `TS_`**. Il n'inclut pas les fonctionnalités d'import/export CSV ou SQL de l'application d'origine.

## Fonctionnalités

- Initialiser un tableau structuré par son nom, avec classeur et feuille optionnels.
- Ajouter, supprimer et parcourir des lignes ; ajouter des colonnes.
- Lire ou modifier les cellules par nom de colonne ou par position.
- Rechercher une ligne dans une colonne d'index et parcourir plusieurs correspondances.
- Sauvegarder, effacer et restaurer les filtres.
- Copier des données et formats vers un autre tableau structuré.
- Gérer certains cas de tableaux sans ligne de données.

## Composants

| Classe | Description |
|---|---|
| `TS_Tableau` | Façade principale autour d'un `ListObject`. |
| `TS_Ligne` | Manipulation d'une `ListRow` et de ses cellules. |
| `TS_Colonne` | Manipulation d'une `ListColumn` et de ses valeurs. |
| `TS_Filtre_Liste` | Collection de filtres sauvegardés. |
| `TS_Filtre_Caracteristiques` | Paramètres d'un filtre et réapplication. |

## Installation

1. Télécharger les fichiers `.cls` de la bibliothèque.
2. Ouvrir un classeur Excel prenant en charge les macros (`.xlsm` ou `.xlsb`).
3. Ouvrir l'éditeur VBA avec `Alt` + `F11`.
4. Choisir **Fichier > Importer un fichier**, puis importer les classes nécessaires. Pour la bibliothèque complète, importer les six classes `TS_`.
5. Vérifier que le classeur contient déjà un tableau structuré Excel (menu **Insertion > Tableau**), avec le nom attendu.

Les classes principales utilisent les objets Excel natifs `ListObject`, `ListRow`, `ListColumn` et `Range`. L'exécution est prévue dans **Excel VBA**, et non dans Excel pour le Web.

> **Important** : les exemples supposent que le tableau structuré `TableClients` existe, avec les colonnes `ID` et `Nom`. Adaptez les noms à votre classeur.

## Démarrage rapide

### Accéder à un tableau et ajouter une ligne

```vb
Public Sub ExempleAjouterClient()
    Dim t As TS_Tableau
    Dim ligne As TS_Ligne

    Set t = New TS_Tableau
    t.Init "TableClients", "ID", ThisWorkbook, "Clients"

    Set ligne = t.AjouterLigne
    ligne.ColumnByName("ID").Value2 = "C001"
    ligne.ColumnByName("Nom").Value2 = "Martin"
End Sub
```

### Rechercher une ligne par index

```vb
Public Sub ExempleRecherche()
    Dim t As TS_Tableau
    Dim ligne As TS_Ligne

    Set t = New TS_Tableau
    t.Init "TableClients", "ID", ThisWorkbook, "Clients"

    Set ligne = t.LigneParIndex("C001")
    If Not t.LigneNonTrouvee Then
        Debug.Print ligne.ColumnByName("Nom").Value2
    End If
End Sub
```

### Sauvegarder et restaurer les filtres

```vb
Public Sub ExempleFiltres()
    Dim t As TS_Tableau
    Set t = New TS_Tableau
    t.Init "TableClients", "ID", ThisWorkbook, "Clients"

    t.SauvegarderFiltres
    t.EffacerFiltres

    ' Traitement sur le tableau...

    t.RestaurerFiltres
End Sub
```

En cas d'erreur dans le traitement intermédiaire, prévoyez un gestionnaire qui restaure les filtres.

## Documentation

Consultez [DOCUMENTATION.md](DOCUMENTATION.md) pour les signatures publiques, les dépendances, les comportements de recherche, les précautions de copie et les limites connues.

## Périmètre et limites

- Les recherches par index reposent sur une colonne du tableau et sur la recherche Excel ; elles ne constituent pas un index de base de données.
- Certaines recherches effacent les filtres : sauvegardez-les si nécessaire.
- Les méthodes de copie modifient la destination : testez-les sur une copie de vos données.
- L'API est documentée à partir des sources présentes dans le classeur de référence ; les exemples sont proposés comme illustrations et n'ont pas été exécutés dans Excel dans cet environnement.

## Licence

Les en-têtes des classes d'origine mentionnent la licence MIT. Avant publication, ajoutez au dépôt le texte de licence approprié (`LICENSE`) et vérifiez la cohérence des mentions de copyright et des en-têtes de fichiers.

