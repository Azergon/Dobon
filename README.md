# 🎴 Dobon — Neo Shogun

Jeu de cartes original, version V57, dépôt de développement public.

## Structure

- `index.html` : application autonome (interface, graphismes intégrés, moteur local).
- `backend/Code.gs` : couche Apps Script de synchronisation des profils et d'archivage des parties locales.
- `backend/appsscript.json` : configuration du runtime Apps Script.
- `database/schema.json` : contrats des 18 onglets PLAYERS et 17 onglets GAMES (580 en-têtes).
- `tests/test_api.cjs` : tests simulés du backend.

## Lancer le jeu

Ouvrir `index.html` dans un navigateur moderne pour le mode local. Le jeu reste fonctionnel sans connexion.

## Configuration privée du backend

Dans ton projet Google Apps Script, copier `backend/Code.gs` et définir les propriétés du script :
- `DOBON_PLAYERS_ID` : identifiant du classeur PLAYERS.
- `DOBON_GAMES_ID` : identifiant du classeur GAMES.
- `DOBON_ENROLLMENT_CODE` : code aléatoire privé pour l'inscription.

Ne jamais ajouter les valeurs de ces propriétés au dépôt. L'application Web est déployée en tant que propriétaire avec accès public à l'API ; les opérations de synchronisation nécessitent un jeton de joueur, et les inscriptions nécessitent le code privé. L'URL `/exec` est configurée dans `APPS_SCRIPT_WEB_APP_URL`. Le jeu est publié à https://azergon.github.io/Dobon/ (branche `main`). Le dépôt est public, mais les propriétés du script et le contenu des Sheets demeurent privés. L'API est destinée à des essais contrôlés, pas à une exploitation multijoueur publique en production.

Le backend d'archivage est un prototype : les données issues du client restent non certifiées. Le multijoueur réseau, le moteur serveur autoritaire, la restauration dans le moteur, les amis et les récompenses certifiées ne sont pas encore implémentés. Les classeurs Drive doivent rester privés.

## Vérification locale

Depuis la racine du dépôt, exécuter `node tests/test_api.cjs`. Le test utilise un stockage simulé, sans toucher les vrais classeurs.

