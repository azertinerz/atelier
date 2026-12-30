# Atelier

Suite bureautique tout-en-un : **documents**, **présentations** et **classeurs** réunis par projet,
chaque fichier dans son onglet. Application web installable (PWA) qui fonctionne sur Mac, Windows,
iPhone/iPad et Android, y compris hors ligne.

- Import et export `.docx`, `.pptx`, `.xlsx` (et PDF par l'impression)
- Synchronisation entre appareils via un dépôt GitHub privé
- Aucune étape de build : HTML, CSS et modules JavaScript

## Utiliser

Ouvrir l'adresse GitHub Pages du dépôt, puis :

- **iPhone / iPad** (Safari) : Partager ▸ *Sur l'écran d'accueil*
- **Android** (Chrome) : menu ⋮ ▸ *Installer l'application*
- **Mac / Windows** (Chrome ou Edge) : icône *Installer* dans la barre d'adresse

## Synchroniser

1. Créer un jeton GitHub *fine-grained* limité au dépôt privé de données, permission
   **Contents : Read and write**.
2. Dans Atelier, bouton ☁ : saisir le compte, le nom du dépôt et le jeton (une fois par appareil).

## Développer en local

```bash
python3 -m http.server 8765
```

Puis ouvrir <http://127.0.0.1:8765/>. Le fonctionnement détaillé et la feuille de route sont dans
[skills/microsoft-365-specification.md](skills/microsoft-365-specification.md).
