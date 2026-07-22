# 📐 Jour 3 / 10 — Power BI : DAX

> **Série : 10 Days of Power BI** · Jour 3/10  
> Concepts : Mesures DAX · Colonnes calculées · CALCULATE · FILTER · Time Intelligence

---

## 📁 Fichiers du projet

```
day-03-dax/
│
├── ventes_dax_powerbi_j3.xlsx    ← 190 lignes · 5 vendeurs · 12 mois
└── README.md
```

---

## 🚀 Connexion des données

```
1. Ouvrir Power BI Desktop
2. Accueil → Obtenir des données → Excel → ventes_dax_powerbi_j3.xlsx
3. Cocher "Ventes" → Charger
4. Vue Données (icône tableau à gauche)
```

---

## 🧠 Mesure vs Colonne calculée — la différence fondamentale

| | Mesure | Colonne calculée |
|---|---|---|
| **Calcul** | À la volée selon le contexte du visuel | Ligne par ligne au chargement |
| **Stockage** | Aucun | Stockée dans la table |
| **Performance** | Mieux sur gros volumes | Consomme de la mémoire |
| **Contexte** | Respecte les filtres et segments | Ignoré (calculé une fois) |
| **Utilisation** | KPIs, agrégats, ratios | Catégories, labels, buckets |

**Règle simple :** si tu as besoin d'un total, d'une moyenne, d'un ratio → mesure.  
Si tu as besoin d'une catégorie ou d'un label par ligne → colonne calculée.

---

## 🔑 PARTIE 1 — Créer des Mesures DAX

```
Vue Rapport → Onglet "Outils de table" → Nouvelle mesure
OU
Clic droit sur la table dans le volet Champs → Nouvelle mesure
```

### Mesure 1 — CA Total
```dax
CA Total = SUM(Ventes[Montant])
```

### Mesure 2 — Marge Brute
```dax
Marge Brute = SUM(Ventes[Montant]) - SUM(Ventes[Coût Total])
```

### Mesure 3 — Taux de Marge
```dax
Taux de Marge =
DIVIDE(
    [Marge Brute],
    [CA Total],
    0
)
```
`DIVIDE(numérateur, dénominateur, valeur_si_erreur)` — évite la division par zéro.

### Mesure 4 — Nombre de transactions
```dax
Nb Transactions = COUNTROWS(Ventes)
```

### Mesure 5 — Panier Moyen
```dax
Panier Moyen =
DIVIDE(
    [CA Total],
    [Nb Transactions],
    0
)
```

### Mesure 6 — Atteinte Objectif
```dax
Atteinte Objectif =
DIVIDE(
    SUM(Ventes[Montant]),
    SUM(Ventes[Objectif]),
    0
)
```

---

## 🔑 PARTIE 2 — CALCULATE & FILTER

`CALCULATE` est la fonction DAX la plus importante — elle modifie le contexte de filtre d'un calcul.

### Mesure 7 — CA Informatique uniquement
```dax
CA Informatique =
CALCULATE(
    [CA Total],
    Ventes[Catégorie] = "Informatique"
)
```

### Mesure 8 — CA Top Vendeurs (Alice + Karim)
```dax
CA Top Vendeurs =
CALCULATE(
    [CA Total],
    Ventes[Vendeur] IN {"Alice", "Karim"}
)
```

### Mesure 9 — CA avec FILTER (condition complexe)
```dax
CA Grosses Ventes =
CALCULATE(
    [CA Total],
    FILTER(
        Ventes,
        Ventes[Montant] > 5000
    )
)
```

### Mesure 10 — % du CA Informatique sur Total
```dax
Part Informatique =
DIVIDE(
    CALCULATE([CA Total], Ventes[Catégorie] = "Informatique"),
    [CA Total],
    0
)
```

---

## 🔑 PARTIE 3 — Colonnes Calculées DAX

```
Vue Données → Onglet "Outils de table" → Nouvelle colonne
```

### Colonne 1 — Marge Brute par ligne
```dax
Marge Ligne = Ventes[Montant] - Ventes[Coût Total]
```

### Colonne 2 — Taux de Marge par ligne
```dax
Taux Marge Ligne =
DIVIDE(
    Ventes[Montant] - Ventes[Coût Total],
    Ventes[Montant],
    0
)
```

### Colonne 3 — Segment de performance par ligne
```dax
Segment Performance =
IF(
    Ventes[Montant] >= Ventes[Objectif],
    "✓ Atteint",
    "✗ Non atteint"
)
```

### Colonne 4 — Bucket montant
```dax
Tranche Montant =
SWITCH(
    TRUE(),
    Ventes[Montant] < 1000, "Petite (< 1K€)",
    Ventes[Montant] < 5000, "Moyenne (1-5K€)",
    "Grosse (> 5K€)"
)
```

---

## 🔑 PARTIE 4 — Time Intelligence (Analyse temporelle)

Ces fonctions nécessitent une table de dates marquée.

### Marquer la table comme table de dates
```
Vue Données → cliquer sur la colonne "Date"
→ Onglet "Outils de colonne" → Type de données : Date
→ Onglet "Outils de table" → Marquer comme table de dates → colonne Date
```

### Mesure 11 — CA Mois Précédent
```dax
CA Mois Précédent =
CALCULATE(
    [CA Total],
    PREVIOUSMONTH(Ventes[Date])
)
```

### Mesure 12 — Variation vs Mois Précédent
```dax
Variation Mensuelle =
[CA Total] - [CA Mois Précédent]
```

### Mesure 13 — Variation % vs Mois Précédent
```dax
Variation % Mensuelle =
DIVIDE(
    [CA Total] - [CA Mois Précédent],
    [CA Mois Précédent],
    0
)
```

### Mesure 14 — CA Year-To-Date (cumulé depuis début d'année)
```dax
CA YTD =
TOTALYTD(
    [CA Total],
    Ventes[Date]
)
```

### Mesure 15 — CA Même Période Année Précédente
```dax
CA SPLY =
CALCULATE(
    [CA Total],
    SAMEPERIODLASTYEAR(Ventes[Date])
)
```

---

## 🚀 Construire les visuels avec les mesures DAX

### Visuel 1 — Cartes KPI
```
Visualisations → Carte (×4)
→ CA Total        (format : #,##0 "€")
→ Marge Brute     (format : #,##0 "€")
→ Taux de Marge   (format : % 1 décimale)
→ Nb Transactions (format : entier)
```

### Visuel 2 — Histogramme CA par Catégorie avec part
```
Histogramme groupé :
→ Axe X : Catégorie
→ Axe Y : CA Total
→ Info-bulle : Part Informatique + Taux de Marge
```

### Visuel 3 — Courbe Variation mensuelle
```
Graphique en courbes :
→ Axe X : Mois
→ Axe Y : CA Total + Variation % Mensuelle (axe secondaire)
→ Ligne de référence : 0 (pour voir positif/négatif)
```

### Visuel 4 — Tableau détaillé
```
Visualisations → Tableau
→ Colonnes : Vendeur, CA Total, Marge Brute, Taux de Marge,
             Atteinte Objectif, Nb Transactions
→ Format conditionnel sur Atteinte Objectif :
   Mettre en forme → Mise en forme conditionnelle
   → Arrière-plan : rouge si < 1, vert si >= 1
```

---

## 💡 Bonnes pratiques DAX

| Pratique | Pourquoi |
|----------|----------|
| Toujours utiliser `DIVIDE()` | Évite les erreurs de division par zéro |
| Préfixer les mesures (ex: `[CA Total]`) | Distingue mesures et colonnes |
| Grouper les mesures dans un dossier | Clic droit → Dossier d'affichage |
| Éviter les colonnes calculées si possible | Les mesures sont plus performantes |

---

---

⭐ **Si ce projet t'aide, mets une étoile !**
