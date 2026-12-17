<a id="readme-top"></a>

<p align="right"><a href="../../../README.md">English</a> &nbsp;|&nbsp; <a href="README.zh-hans.md">简体中文</a> &nbsp;|&nbsp; <a href="README.zh-hant.md">繁體中文</a> &nbsp;|&nbsp; <a href="README.zh-hant-hk.md">繁體中文（香港）</a> &nbsp;|&nbsp; <a href="README.ja.md">日本語</a> &nbsp;|&nbsp; <a href="README.ko.md">한국어</a> &nbsp;|&nbsp; <a href="README.de.md">Deutsch</a> &nbsp;|&nbsp; <a href="README.es.md">Español</a> &nbsp;|&nbsp; <strong>Français</strong> &nbsp;|&nbsp; <a href="README.it.md">Italiano</a> &nbsp;|&nbsp; <a href="README.pt-br.md">Português (Brasil)</a> &nbsp;|&nbsp; <a href="README.ru.md">Русский</a> &nbsp;|&nbsp; <a href="README.tr.md">Türkçe</a></p>

# Mod Outlook pour Everywhere

Laissez [Everywhere](https://github.com/Sylinko/Everywhere) gérer votre courrier et votre calendrier Outlook.

Le mod connecte un ou plusieurs comptes Microsoft via Microsoft Graph et fournit aux assistants Everywhere
des outils de courrier et de calendrier.

## Fonctionnalités

- **Gestion des comptes** — connectez autant de comptes Microsoft que vous le souhaitez, l'un d'eux étant le compte
  par défaut (utilisé lorsqu'un appel d'outil ne précise pas de compte).

- **Outils de courrier** — lister les dossiers, lister et rechercher les messages, lire les messages, envoyer du
  courrier, marquer comme lu/non lu, définir les catégories et l'importance, et supprimer (déplacer vers
  *Éléments supprimés* ; récupérable, **jamais** supprimé définitivement).
- **Outils de calendrier** — lister les événements par plage horaire, lire les événements, créer/modifier/supprimer des événements.

- **Gestion des autorisations** — chaque compte peut configurer indépendamment six capacités :

  | Capacité | Par défaut |
  | :--- | :--- |
  | Lire l'agenda | Toujours autoriser |
  | Écrire/modifier l'agenda | Demander à chaque fois |
  | Lire le courrier | Toujours autoriser |
  | Envoyer du courrier | Demander à chaque fois |
  | Écrire/modifier le courrier | Demander à chaque fois |
  | Supprimer du courrier | Demander à chaque fois |


## Configuration requise

- Hôte Everywhere `1.0.0-canary` ou ultérieur (API de mod `1.0.0`).

## Connexion

La connexion utilise le flux de code d'autorisation OAuth 2.0 + PKCE, avec le point de terminaison d'autorisation à
`https://login.microsoftonline.com/common/oauth2/v2.0/authorize`

- Comptes Microsoft personnels : prêts à l'emploi. La première page de consentement affiche un avis d'éditeur
  « non vérifié », ce qui est normal ; confirmez-le pour continuer.

- Comptes professionnels/scolaires : comme cette application n'a pas terminé la vérification d'éditeur Microsoft,
  la plupart des organisations empêchent les membres de donner leur consentement seuls et affichent « approbation
  de l'administrateur requise ». Pour l'utiliser, demandez à l'administrateur informatique de votre organisation
  d'approuver cette application.

Portées déléguées demandées : `offline_access Mail.ReadWrite Mail.Send Calendars.ReadWrite User.Read`.
`Mail.ReadWrite` couvre la lecture, la modification et la suppression du courrier ; `Calendars.ReadWrite` couvre
la lecture et l'écriture de l'agenda. Les stratégies plus fines du tableau ci-dessus sont appliquées par le mod,
et non par le jeton lui-même.

Le rappel d'autorisation est reçu par un écouteur temporaire lié uniquement à l'adresse de bouclage. Les jetons
d'accès et de rafraîchissement sont stockés dans le magasin d'informations d'identification du système via le
magasin de secrets de l'hôte et ne sont **pas** écrits dans le fichier de paramètres du mod.

## Divulgation des capacités et du réseau

- **Réseau** : le mod effectue des requêtes HTTPS sortantes vers `login.microsoftonline.com` (connexion et
  actualisation des jetons) et `graph.microsoft.com` (données de courrier et d'agenda) ; il ouvre le navigateur
  système pendant la connexion et lie un port TCP de bouclage sur `localhost` uniquement pendant la connexion.
- **Fichiers locaux** : le mod lit et écrit uniquement `settings.json` dans son propre répertoire de données ;
  les jetons sont stockés dans le magasin d'informations d'identification du système.
- **Aucune télémétrie** : hormis les requêtes Microsoft listées ci-dessus, le mod ne collecte ni n'envoie rien.

## Compilation

1. Copiez `Everywhere.local.props.example` vers `Everywhere.local.props` et pointez `EverywhereHost` vers un
   répertoire Everywhere installé contenant `mod-host.json`.
2. Compilez et créez le package :

   ```powershell
   dotnet build -c Release -t:EverywherePack
   ```

3. Importez le fichier généré
   `bin/Release/net11.0/io.github.requiem-ovo.outlook-1.0.0.zip` dans la page **Mods** d'Everywhere.

## Licence

AGPL-3.0-only. Voir [LICENSE](../../../LICENSE).
