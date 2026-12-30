# Spécification — Fonctionnement de Microsoft 365 et périmètre de « Atelier »

Document de référence pour construire et faire évoluer **Atelier**, une application unique
(PWA installable sur Mac, Windows, iPhone/iPad et Android) qui remplace Word, PowerPoint et Excel,
avec un projet = plusieurs fichiers ouverts en onglets.

Légende de la colonne **État** :

- ✅ présent dans la version 1
- 🔜 prévu, pas encore fait
- ❌ hors périmètre (pas utile pour le besoin, ou dépend d'un service Microsoft)

---

## 1. Vue d'ensemble de la suite Microsoft 365

| Application | Rôle | Dans Atelier |
|---|---|---|
| **Word** | Traitement de texte (rapports, lettres, mémoires) | ✅ sous-app « Document » |
| **PowerPoint** | Présentations / diaporamas | ✅ sous-app « Présentation » |
| **Excel** | Tableur, calculs, graphiques | ✅ sous-app « Classeur » |
| **OneDrive** | Stockage et synchronisation des fichiers | ✅ remplacé par un dépôt GitHub privé |
| **OneNote** | Prise de notes libre en carnets/sections/pages | 🔜 possible comme 4ᵉ type de fichier |
| **Outlook** | Messagerie, calendrier, contacts | ❌ |
| **Teams** | Chat, visioconférence, travail d'équipe | ❌ |
| **Access** | Base de données relationnelle (Windows seulement) | ❌ |
| **Publisher** | Mise en page d'affiches/brochures (arrêté par Microsoft) | ❌ |
| **Forms** | Formulaires et questionnaires | ❌ |
| **SharePoint / Planner / To Do / Loop** | Intranet, tâches, composants collaboratifs | ❌ |
| **Copilot** | Assistant IA intégré aux apps | 🔜 possible plus tard |

### Principes communs aux trois apps principales

| Principe Microsoft | Fonctionnement | État |
|---|---|---|
| **Ruban** | Barre d'outils en onglets (Fichier, Accueil, Insertion…), chaque onglet découpé en groupes nommés | ✅ |
| **Couleur par application** | Bleu Word, vert Excel, orange PowerPoint | ✅ (la barre de titre change selon l'onglet actif) |
| **Onglet Fichier** | Nouveau, ouvrir, enregistrer, exporter, imprimer | ✅ |
| **Enregistrement automatique** | Sauvegarde continue quand le fichier est dans le cloud | ✅ (local immédiat + synchro GitHub) |
| **Annuler / Rétablir** | Historique d'actions (Ctrl+Z / Ctrl+Y) | ✅ |
| **Presse-papiers** | Copier/couper/coller entre apps avec mise en forme | ✅ partiel (texte, cellules, graphique → image) |
| **Formats Open XML** | `.docx`, `.pptx`, `.xlsx` = archives ZIP de fichiers XML | ✅ import + export |
| **Export PDF / impression** | Via la boîte d'impression | ✅ |
| **Thèmes** | Jeux de couleurs et polices partagés | ✅ dans Présentation, 🔜 ailleurs |
| **Correcteur orthographique** | Soulignement rouge, suggestions | ✅ (celui du navigateur) |
| **Rechercher / remplacer** | Ctrl+F / Ctrl+H | ✅ Document, 🔜 Classeur et Présentation |
| **Co-édition en temps réel** | Plusieurs personnes dans le même fichier | ❌ (synchro entre *tes* appareils seulement) |
| **Commentaires et suivi des modifications** | Annotations, révisions acceptées/refusées | 🔜 |
| **Macros VBA / compléments** | Automatisation | ❌ |
| **Modèles** | Documents de départ prédéfinis | 🔜 |

### Ce qu'Atelier ajoute par rapport à Microsoft 365

- **Projet** : un dossier logique qui regroupe documents, présentations et classeurs
  (ex. « Rapport de stage » = le rapport + le diaporama de soutenance + un tableau de données).
- **Onglets par fichier** dans une seule fenêtre, quelle que soit la sous-app.
- **Passerelle entre sous-apps** : un graphique du classeur se copie comme image dans un
  document ou une diapositive du même projet.
- Fonctionne **hors ligne** ; aucune licence, aucun compte Microsoft.

---

## 2. Word → sous-app « Document »

### Fonctionnement de Word

Un document est un flux de **paragraphes** contenant des **segments de texte** (runs) ; chaque
paragraphe porte un **style** (Normal, Titre 1…) et chaque segment une mise en forme de caractères.
Le document est découpé en **sections** qui portent la mise en page (format, marges, orientation,
en-têtes/pieds). La pagination est calculée à l'affichage.

### Fonctionnalités

| Onglet | Fonction | État |
|---|---|---|
| Accueil | Police, taille, gras, italique, souligné, barré, indice, exposant | ✅ |
| Accueil | Couleur du texte, surlignage, effacer la mise en forme | ✅ |
| Accueil | Styles : Normal, Titre, Sous-titre, Titre 1-3, Citation, Code | ✅ |
| Accueil | Listes à puces et numérotées, retraits | ✅ |
| Accueil | Alignement gauche/centré/droite/justifié, interligne | ✅ |
| Accueil | Reproduire la mise en forme, styles personnalisés | 🔜 |
| Insertion | Saut de page, tableau (ajout/suppression de lignes et colonnes) | ✅ |
| Insertion | Image (redimensionnement, alignement), lien, ligne horizontale, date | ✅ |
| Insertion | Sommaire automatique à partir des titres | ✅ |
| Insertion | Image copiée depuis un graphique du classeur | ✅ |
| Insertion | Formes, zones de texte, SmartArt, équations, symboles | 🔜 |
| Insertion | Notes de bas de page, légendes, renvois, bibliographie | 🔜 |
| Mise en page | Format (A4, Letter, A5), orientation, marges | ✅ |
| Mise en page | Numéros de page et texte en pied de page | ✅ (export/impression) |
| Mise en page | En-têtes différents par section, colonnes, filigrane | 🔜 |
| Révision | Rechercher / remplacer, statistiques (mots, caractères) | ✅ |
| Révision | Orthographe | ✅ (navigateur) |
| Révision | Commentaires, suivi des modifications, comparaison | 🔜 |
| Fichier | Export `.docx`, PDF (impression), HTML, texte brut | ✅ |
| Fichier | Import `.docx` | ✅ (texte, styles, listes, tableaux, images ; la mise en page fine peut différer) |
| — | Publipostage, macros, formulaires, table des illustrations | ❌ / 🔜 |

---

## 3. PowerPoint → sous-app « Présentation »

### Fonctionnement de PowerPoint

Une présentation est une suite de **diapositives** de taille fixe (16:9). Chaque diapositive
contient des **objets** positionnés librement (zones de texte, images, formes, tableaux,
graphiques) et hérite d'une **disposition** (titre, titre + contenu…) elle-même issue d'un
**masque** qui porte le thème. Chaque diapositive a des **notes** pour l'orateur, une
**transition** d'entrée, et ses objets peuvent avoir des **animations**.

### Fonctionnalités

| Onglet | Fonction | État |
|---|---|---|
| Accueil | Nouvelle diapositive avec disposition (titre, titre + contenu, deux contenus, section, titre seul, vide) | ✅ |
| Accueil | Dupliquer, supprimer, monter/descendre une diapositive | ✅ |
| Accueil | Police, taille, gras, italique, souligné, couleur, alignement horizontal et vertical, puces | ✅ |
| Accueil | Ordre des objets (premier plan / arrière-plan), dupliquer, supprimer | ✅ |
| Insertion | Zone de texte, image, formes (rectangle, arrondi, ellipse, triangle, flèche, ligne) avec texte | ✅ |
| Insertion | Image copiée depuis un graphique du classeur | ✅ |
| Insertion | Tableau, graphique natif, vidéo, audio, icônes, SmartArt | 🔜 |
| Création | Thèmes (6 fournis), couleur d'arrière-plan par diapositive ou globale | ✅ |
| Création | Masque des diapositives modifiable, variantes de thème | 🔜 |
| Transitions | Aucune, fondu, glissement, zoom ; appliquer à toutes | ✅ |
| Animations | Animations d'objets (apparition, ordre, minutage) | 🔜 |
| Diaporama | Plein écran depuis le début ou la diapositive courante ; clavier, clic, balayage tactile | ✅ |
| Diaporama | Notes de l'orateur | ✅ (saisie) ; mode présentateur à deux écrans 🔜 |
| Édition | Déplacer / redimensionner à la souris ou au doigt, déplacement au clavier, annuler/rétablir | ✅ |
| Édition | Repères d'alignement, rotation, groupes | 🔜 |
| Fichier | Export `.pptx`, PDF (impression, une diapo par page) | ✅ |
| Fichier | Import `.pptx` | ✅ (textes, images, formes simples, fonds unis, notes ; thèmes et animations non repris) |

---

## 4. Excel → sous-app « Classeur »

### Fonctionnement d'Excel

Un classeur contient des **feuilles** ; chaque feuille est une grille de **cellules** adressées
par colonne (A, B…) et ligne (1, 2…). Une cellule contient une valeur (nombre, texte, date,
booléen) ou une **formule** commençant par `=` qui référence d'autres cellules (`A1`), des plages
(`A1:B5`), d'autres feuilles (`Feuil2!A1`) et des fonctions. Les références sont **relatives**
(décalées à la recopie) ou **absolues** (`$A$1`). Le **format de nombre** change l'affichage sans
changer la valeur. Les dates sont des nombres (jours depuis le 30/12/1899). Le classeur est
recalculé à chaque modification. En version française : séparateur d'arguments `;`, décimale `,`,
noms de fonctions traduits.

### Fonctionnalités

| Onglet | Fonction | État |
|---|---|---|
| Grille | Sélection de cellule/plage/ligne/colonne, navigation clavier, saisie directe, barre de formule, zone Nom | ✅ |
| Grille | Redimensionnement des colonnes, plusieurs feuilles (ajout, renommage, suppression) | ✅ |
| Grille | Clic sur une cellule pendant la saisie d'une formule pour insérer sa référence | ✅ |
| Accueil | Gras, italique, souligné, couleur de texte et de fond, bordures, alignement, renvoi à la ligne | ✅ |
| Accueil | Formats : standard, nombre, entier, monétaire €, pourcentage, date, texte | ✅ |
| Accueil | Insérer / supprimer lignes et colonnes (les formules sont réajustées) | ✅ |
| Accueil | Somme automatique, tri croissant/décroissant, recopie vers le bas / la droite, effacer | ✅ |
| Accueil | Copier / couper / coller (références relatives décalées, compatible avec d'autres tableurs) | ✅ |
| Accueil | Fusion de cellules, mise en forme conditionnelle, poignée de recopie, séries | 🔜 |
| Insertion | Graphiques : barres, courbes, secteurs (déplaçables, redimensionnables, copiables en image) | ✅ |
| Insertion | Tableaux croisés dynamiques, segments, sparklines | 🔜 |
| Formules | Moteur de calcul avec références relatives/absolues, plages, inter-feuilles, détection des références circulaires | ✅ |
| Formules | ~75 fonctions, noms français et anglais (liste ci-dessous) | ✅ |
| Données | Filtres automatiques, validation de données, suppression de doublons | 🔜 |
| Affichage | Quadrillage on/off ; figer les volets 🔜 | ✅ partiel |
| Fichier | Export `.xlsx` (valeurs, formules, formats de nombre, largeurs), `.csv`, PDF (impression) | ✅ |
| Fichier | Import `.xlsx` / `.csv` | ✅ (valeurs, formules, formats de nombre ; couleurs et graphiques non repris) |
| — | Macros VBA, Power Query, Power Pivot, solveur | ❌ |

### Fonctions disponibles (nom français / anglais)

- **Maths** : SOMME/SUM, PRODUIT/PRODUCT, SOMMEPROD/SUMPRODUCT, ARRONDI/ROUND, ARRONDI.SUP/ROUNDUP,
  ARRONDI.INF/ROUNDDOWN, ENT/INT, ABS, RACINE/SQRT, PUISSANCE/POWER, MOD, PI, EXP, LN, LOG, LOG10,
  SIN, COS, TAN, ALEA/RAND, ALEA.ENTRE.BORNES/RANDBETWEEN
- **Statistiques** : MOYENNE/AVERAGE, MEDIANE/MEDIAN, MIN, MAX, NB/COUNT, NBVAL/COUNTA,
  NB.VIDE/COUNTBLANK, ECARTYPE/STDEV, GRANDE.VALEUR/LARGE, PETITE.VALEUR/SMALL
- **Conditionnelles** : SI/IF, SIERREUR/IFERROR, ET/AND, OU/OR, NON/NOT, SOMME.SI/SUMIF,
  NB.SI/COUNTIF, MOYENNE.SI/AVERAGEIF
- **Recherche** : RECHERCHEV/VLOOKUP, RECHERCHEH/HLOOKUP, EQUIV/MATCH, INDEX
- **Texte** : CONCATENER/CONCATENATE, CONCAT, NBCAR/LEN, MAJUSCULE/UPPER, MINUSCULE/LOWER,
  SUPPRESPACE/TRIM, GAUCHE/LEFT, DROITE/RIGHT, STXT/MID, CNUM/VALUE
- **Dates** : AUJOURDHUI/TODAY, MAINTENANT/NOW, DATE, ANNEE/YEAR, MOIS/MONTH, JOUR/DAY

---

## 5. OneDrive → synchronisation par dépôt GitHub

| Fonction OneDrive | Équivalent Atelier | État |
|---|---|---|
| Fichiers disponibles sur tous les appareils | Chaque projet = un fichier `projects/<id>.json` dans un dépôt GitHub **privé** | ✅ |
| Enregistrement automatique | Sauvegarde locale immédiate (IndexedDB) puis envoi automatique | ✅ |
| Travail hors ligne | Tout fonctionne hors ligne ; envoi à la reconnexion | ✅ |
| Résolution de conflits | La version modifiée le plus récemment l'emporte | ✅ (simple) |
| Historique des versions | L'historique des commits du dépôt privé | ✅ (via GitHub) |
| Partage par lien | — | ❌ |

**Authentification** : un jeton d'accès GitHub « fine-grained », limité au seul dépôt de données
(permission *Contents : lecture et écriture*), saisi une fois par appareil dans
*Synchronisation*. Il reste stocké sur l'appareil.

---

## 6. Architecture technique

- **PWA sans étape de build** : HTML + CSS + modules JavaScript natifs, servie par GitHub Pages.
- **Installable** : *Ajouter à l'écran d'accueil* (iPhone/Android), *Installer* (Chrome/Edge sur
  Mac et Windows). Un service worker met l'application en cache pour l'usage hors ligne.
- **Stockage local** : IndexedDB (projets + réglages).
- **Bibliothèques chargées à la demande** (uniquement pour l'import/export Office, mises en cache
  ensuite) : JSZip, Mammoth (lecture `.docx`), SheetJS (`.xlsx`), PptxGenJS (écriture `.pptx`).
  L'écriture `.docx` et la lecture `.pptx` sont faites par le code d'Atelier.

| Fichier | Rôle |
|---|---|
| `index.html`, `styles.css` | Coquille et styles |
| `js/app.js` | Projets, onglets, sauvegarde, synchro, impression |
| `js/ui.js` | Ruban, boîtes de dialogue, utilitaires |
| `js/store.js` / `js/sync.js` | IndexedDB / synchronisation GitHub |
| `js/word.js`, `js/docx-io.js` | Sous-app Document, import/export `.docx` |
| `js/slides.js`, `js/pptx-io.js` | Sous-app Présentation, import `.pptx` |
| `js/sheet.js`, `js/formula.js` | Sous-app Classeur, moteur de formules |
| `sw.js`, `manifest.webmanifest` | Hors ligne et installation |

### Modèle de données

```
Projet { id, name, created, modified, files: [Fichier] }
Fichier { id, type: "doc" | "slides" | "sheet", name, modified, data }

doc.data    = { html, page: { size, landscape, margin }, footer: { pageNum, text } }
slides.data = { theme, slides: [{ id, layout, bg, trans, notes, els: [Élément] }] }
  Élément   = { id, type: "text" | "image" | "shape", x, y, w, h (repère 960×540), html, size, … }
sheet.data  = { active, sheets: [{ name, cells: { "A1": { v, s } }, colW, charts }] }
```

---

## 7. Feuille de route suggérée

1. Classeur : filtres, fusion de cellules, figer les volets, mise en forme conditionnelle.
2. Document : notes de bas de page, en-têtes, commentaires, styles personnalisés, modèles (rapport de stage).
3. Présentation : animations d'objets, mode présentateur, tableaux, repères d'alignement.
4. Transversal : modèles de projet, recherche globale, 4ᵉ sous-app « Notes » (OneNote).
