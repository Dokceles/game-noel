# 🎄 GAME · La Grande Roue de Noël 2026

Tirage au sort à la roulette pour les adhérents de l'GAME — Groupement Associatif des Mathématiciens Entreprises (Le Mans Université).

**100 lots** : 48 tasses de Noël · 10 bonnets de Noël · 30 lots de 4 sucettes · 12 lots de 2 boules Lindor.

- Tirage pondéré par le stock réel (chaque lot restant a la même chance de sortir), aléatoire via `crypto.getRandomValues`
- Stock, gagnants et liste des adhérents sauvegardés dans le navigateur
- ⚙️ Paramètres : stock modifiable, liste des adhérents (copier-coller), un seul lot par adhérent, réinitialisation
- Annuler le dernier tirage, export CSV des gagnants, plein écran pour la projection, son on/off

Site 100 % statique — fonctionne directement sur GitHub Pages.

## Enregistrement Google (Apps Script)
Les tirages sont faits et enregistrés côté serveur par `apps-script/Code.gs`, déployé en application Web sur le compte Google de l'association.
La feuille « GAME · Roue de Noël 2026 — Tirages » contient les onglets **Gagnants**, **Stock**, **Adhérents** et **Archive …**.
Le bouton 🔐 du site ouvre l'espace administrateur (code requis).
