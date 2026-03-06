# 📊 Analyse des Compteurs de Points CSE/OD

Application web pour analyser les extractions de prestations CSE/OD.

## 🚀 Démo

Hébergez ce projet sur GitHub Pages pour l'utiliser directement dans votre navigateur.

## 📋 Fonctionnalités

- **Upload Excel** : Glissez-déposez ou sélectionnez votre fichier `.xlsx`
- **Analyse Financière** : Vue globale des parts CSE et OD avec graphiques
- **Analyse par Catégorie** : Répartition par type de prestation
- **Analyse par Prestation** : Détail par code prestation avec dossiers déroulants
- **Analyse par Imposition** : Répartition par catégorie d'imposition
- **Données détaillées** : Tableau filtrable et triable de tous les dossiers
- **Contrôle Points** : Détection des écarts entre points imputés et contrôle
- **Mode clair/sombre** : Toggle en haut à droite
- **Tri sur colonnes** : Cliquez sur les en-têtes pour trier

## 📁 Format du fichier Excel attendu

Le fichier doit contenir les colonnes suivantes (dans cet ordre) :

| Colonne | Nom |
|---------|-----|
| A | Numéro du dossier |
| B | Modèle |
| C | Catégorie |
| D | Code court de la prestation |
| E | Matricule |
| F | Nom bénéficiaire |
| G | Prénom bénéficiaire |
| H | Catégorie d'imposition OD 2026 |
| I | Identité du participant |
| J | Date de début |
| K | Date de fin |
| L | Part OD |
| M | Part CSE |
| N | Montant total |
| O | Contrôle Évaluation points |
| P | Points imputés au dossier |

## 🛠️ Installation sur GitHub Pages

1. Créez un nouveau repository sur GitHub
2. Uploadez les fichiers `index.html` et `app.js`
3. Allez dans **Settings** > **Pages**
4. Sélectionnez la branche `main` et le dossier `/ (root)`
5. Cliquez sur **Save**
6. Votre application sera disponible à l'adresse : `https://votre-username.github.io/nom-du-repo/`

## 🔒 Confidentialité

- **Aucune donnée n'est envoyée à un serveur** : tout le traitement se fait localement dans votre navigateur
- Les données restent sur votre ordinateur
- Rafraîchissez la page pour effacer toutes les données

## 📦 Dépendances (chargées via CDN)

- [Chart.js](https://www.chartjs.org/) - Graphiques
- [SheetJS (xlsx)](https://sheetjs.com/) - Lecture des fichiers Excel
- [Inter Font](https://fonts.google.com/specimen/Inter) - Police
- [JetBrains Mono](https://fonts.google.com/specimen/JetBrains+Mono) - Police monospace

## 📝 Licence

MIT License - Libre d'utilisation et de modification.
