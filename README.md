# Planning MAS — App Mobile PWA (Liquid Glass)

Application web mobile installable (PWA) au design **Liquid Glass translucide**, pensée pour la consultation rapide du planning d'équipe MAS (M1, M2, M3, Nuit / Transversal) avec synchronisation SharePoint directe et import Excel de secours.

## Fonctionnalités

- **Vues mobiles fluides** :
  - **Jour** : horaire du jour en grand format, **mention NetVie A ou B** bien visible pour M1/M2/M3 (prise en charge des résidents et filtrage NetVie), **heure de pause associée** (avec frise de progression), note du jour, coéquipiers sur la même unité et prochains repères (demain + prochain repos).
  - **Semaine** : compteurs hebdomadaires (heures nettes, jours travaillés, repos, répartition A/B), liste des 7 jours cliquables et grille équipe hebdomadaire.
  - **Mois** : calendrier mensuel 7 colonnes avec pastilles A/B, bilan mensuel complet et inspecteur rapide du jour sélectionné.
- **Recherche par pro & favoris** : recherche instantanée par nom/rôle/unité, épinglage **« Mon planning »**, et bascule **Vue Pro / Toute l'équipe** avec filtres `M1/M2/M3` et `NetVie A/B`.
- **SharePoint multi-années** :
  - Connecteur Microsoft 365 (MSAL / Entra ID) + Microsoft Graph API (double stratégie `Shares API` et fallback site + GUID `sourcedoc`).
  - Ajout en 1 tap d'un **nouveau lien SharePoint** une fois l'année terminée, bascule et gestion des sources.
  - Guide de configuration DSI intégré directement dans l'onglet **SharePoint**.
- **Import Excel de secours (`.xlsx` / `.xls` / `.csv`)** : parseur multi-onglets mensuels français, détection automatique des unités, horaires, mentions A/B et pauses, plus téléchargement d'un fichier `.xlsx` modèle et mode démo réaliste.
- **PWA installable & mode Nuit** : installable sur iPhone & Android, cache hors-ligne (`Service Worker` + `localStorage`), thèmes **Clair** et **Nuit translucide**.

## Démarrage local

```bash
npm install
npm run dev
```

## Scripts disponibles

- `npm run dev` — Lance le serveur de développement Vite
- `npm run build` — Vérifie les types TypeScript et génère le build de production dans `dist/`
- `npm test` — Exécute les tests unitaires Vitest (résolution d'URL SharePoint, parseur horaire/NetVie A/B, cycle Excel `.xlsx`)
- `npm run preview` — Prévisualise le build de production

## Connexion Microsoft 365 (optionnelle via `.env`)

Copiez `.env.example` en `.env.local` pour pré-remplir les identifiants Entra ID (ou saisissez-les directement dans l'onglet **SharePoint** de l'application) :

```env
VITE_AZURE_CLIENT_ID=<id-application-entra-id>
VITE_AZURE_TENANT_ID=common
VITE_DEFAULT_SHAREPOINT_URL=<url-sharepoint-planning>
```
