# Territoires TREMPLIN — la FEMAS HDF

Appli web de suivi de la Mission TREMPLIN : carte des communes, Kanban du Pipeline 1, Pipeline 2 (MSP en projet), équipes-projets et indicateurs.
Le rendu est celui de l'artefact « Territoires TREMPLIN » validé. Les données ne sont plus lues dans un fichier d'export : l'appli lit et écrit la liste SharePoint directement.

En ligne : https://apps.femas-hdf.fr/TREMPLIN/ (GitHub Pages). Mode démo (données fictives, sans connexion ni écriture) : ajouter `?demo` à l'adresse.

## Où sont les données (site SharePoint TREMPLIN)
| Donnée | Emplacement | Accès par l'appli |
|---|---|---|
| Cartes | liste « Suivi territoires » | lecture ; écriture des seuls champs modifiés |
| Pipeline 2 | Tableau_de_bord_TREMPLIN.xlsx | **lecture seule** |
| Simili MSP (ARS) | Simili_MSP_202609.xlsx (racine) ; autre source : `00 - Pilotage/01 - Tableaux de pilotage/simili-source.json` | lecture ; le JSON est écrit quand on change de fichier source |
| Équipes-projets | `00 - Pilotage/01 - Tableaux de pilotage/equipes-projets.json` + champ « Dynamique » des cartes | lecture et écriture |

Rien n'est copié dans ce dépôt public. `demo/` ne contient que des données fictives ; `geo.json` ne contient que les contours des communes (open data).

## Ce qu'enregistre l'appli
- **Ajouter au journal** : une ligne `JJ/MM/AA : <type> <texte>` (+ « (N km) » pour un déplacement) insérée à sa date dans le Suivi, relu juste avant, sans rien effacer.
- **Changer d'étape** : Statut, Motif de sortie (pour une sortie), Qui a la main, Prochaine relance, et la ligne `JJ/MM/AA : Étape <de> → <vers>` dans le Suivi. Confirmation avec récapitulatif « avant → après » pour une sortie et pour la Phase 2. Aucun jalon n'est daté automatiquement.
- **Équipe-projet** : le fichier des équipes, puis le champ « Dynamique » et une ligne de Suivi sur chaque carte rattachée ou retirée (confirmation avec la liste des cartes). Le fichier refuse l'enregistrement s'il a changé ailleurs entre-temps.
- La liste est relue toutes les 5 minutes (pas pendant une saisie).

## Fichiers
| Fichier | Rôle |
|---|---|
| index.html | l'interface (code de l'artefact), avec la CSP en tête |
| config.js | identifiants de l'appli Entra ID, du site, de la liste et des fichiers (pas des secrets) |
| donnees.js | connexion MSAL, lectures et écritures Microsoft Graph |
| lib/msal-browser.min.js | connexion Microsoft (MSAL 2.39, licence MIT) |
| lib/xlsx.full.min.js | lecture des classeurs Excel (SheetJS 0.18.5, licence Apache 2.0) |
| geo.json | fond de carte des communes des Hauts-de-France |
| manifest.webmanifest, icone-192.png, icone-512.png | installation sur le bureau (Edge > Applications > Installer) |
| demo/ | données fictives du mode démo |
| version.json, publier.sh | rechargement automatique des navigateurs après publication |

## Sécurité
- Connexion Microsoft Entra ID (appli « TREMPLIN »), comptes @femas-hdf.fr seulement : un compte invité ou personnel est refusé.
- Les droits sont ceux de la personne sur le site TREMPLIN : l'appli n'en donne aucun en plus. Historique des versions activé sur la liste.
- CSP : l'appli ne peut joindre que Microsoft Graph, la connexion Microsoft et SharePoint (téléchargement des classeurs). Polices Google tolérées.
- Tout texte venant des données est échappé ; seuls les liens `https://` sont gardés.

## Essayer sur un poste
`python3 -m http.server 5173` dans le dossier, puis http://localhost:5173 (adresse de retour déclarée dans Entra ID).

## Publier
`./publier.sh "message"` : vérifie la syntaxe (`node --check`), met à jour version.json, commit et pousse.
