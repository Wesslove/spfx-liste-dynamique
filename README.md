# projet-liste-dynamique

## Description

Web part SharePoint Framework développé avec React qui affiche dynamiquement les éléments d'une liste SharePoint.

Le composant récupère les éléments d’une liste spécifiée par son nom et l’URL du site, puis affiche les titres des tâches dans un rendu simple.

## Used SharePoint Framework Version

![version](https://img.shields.io/badge/version-1.21.1-green.svg)

## Prérequis

- Node.js >= 22.14.0 et < 23.0.0
- SharePoint Framework 1.21.1
- Compte Microsoft 365 avec un site SharePoint
- Liste SharePoint existante contenant au minimum le champ `Title`

## Installation et exécution

1. Ouvrez une console dans le dossier du projet.
2. Installez les dépendances:
   - `npm install`
3. Lancez le serveur de développement local SPFx:
   - `gulp serve`
4. Déployez ou packagez la solution si besoin:
   - `gulp bundle --ship`
   - `gulp package-solution --ship`

> Pour un développement local, `gulp serve` est suffisant si vous utilisez le Workbench SharePoint.

## Utilisation

1. Ajoutez le web part `Liste Dynamique` à une page SharePoint.
2. Ouvrez le volet de configuration du web part.
3. Renseignez les propriétés:
   - `Nom de la liste SharePoint` : titre exact de la liste à lire
   - `URL du site SharePoint` : URL du site contenant la liste (laisser vide pour utiliser le site courant)
4. Le web part affichera les éléments trouvés dans la liste.

## Caractéristiques

- Lecture des éléments d’une liste SharePoint via l’API REST
- Affichage du champ `Title` de chaque élément
- Support d’un site explicite ou du site courant
- Message d’état pendant le chargement et quand la liste est vide

## Structure du projet

- `src/webparts/listeDynamique/ListeDynamiqueWebPart.ts` : web part SPFx
- `src/webparts/listeDynamique/components/ListeDynamique.tsx` : composant React principal
- `src/webparts/listeDynamique/components/IListeDynamiqueProps.ts` : interface des propriétés

## Dépendances principales

- `@microsoft/sp-core-library` 1.21.1
- `@microsoft/sp-webpart-base` 1.21.1
- `@microsoft/sp-property-pane` 1.21.1
- `react` 17.0.1
- `react-dom` 17.0.1

## Historique des versions

| Version | Date | Commentaires |
| ------- | ---- | ------------ |
| 0.0.1   | 2026  | Version initiale du projet |

## Disclaimer

**THIS CODE IS PROVIDED _AS IS_ WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESS OR IMPLIED, INCLUDING ANY IMPLIED WARRANTIES OF FITNESS FOR A PARTICULAR PURPOSE, MERCHANTABILITY, OR NON-INFRINGEMENT.**

## Références

- [SharePoint Framework documentation](https://aka.ms/spfx)
- [SPFx developer tenant setup](https://learn.microsoft.com/sharepoint/dev/spfx/set-up-your-developer-tenant)
- [SPFx React web part overview](https://learn.microsoft.com/sharepoint/dev/spfx/web-parts/overview)
