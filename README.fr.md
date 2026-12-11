# RDCore.Demo.NavalBattle
<sup>_This document is available in [English](./README.md)_</sup>

![VIVAT CUCUMIS](./assets/vivat-cucumis-stonecore.png)
<h6 align='center'>V I V A T ❤️ C U C U M I S ™</h6>
<p align='center'><small><a href='https://rubberduckvba.ca'>rubberduckvba.ca</a></small></p>
<hr/>

## Aperçu

Bataille navale RD-VBA est un jeu de bataille navale écrit en VBA par l'auteur de Rubberduck pour montrer la programmation orientée objet en VBA : les interfaces et `Implements`, les méthodes de fabrique, les événements entre classes et les erreurs personnalisées. C'était la vitrine de Rubberduck legacy.

Ce référentiel contient le portage du jeu vers la plateforme [RDCore](https://github.com/rubberduck-vba/RDCore), qui ouvre, exécute et débogue du VBA sans qu'Office l'héberge.

[![Run](https://github.com/rubberduck-vba/RDCore.Demo.NavalBattle/actions/workflows/run.yml/badge.svg)](https://github.com/rubberduck-vba/RDCore.Demo.NavalBattle/actions/workflows/run.yml)

## Installation

Bataille navale RD-VBA est en développement **pré-alpha**. Le jeu se joue dans la fenêtre RDForms, dans la console là où la fenêtre ne peut pas s'ouvrir, et dans une page web : une personne contre l'ordinateur, ou l'ordinateur contre lui-même.

Le jeu n'a pas de version publiée : il s'exécute à partir des sources de ce dépôt, avec la commande `rdc` de la plateforme RDCore, comme l'explique [Lancer le jeu](#lancer-le-jeu).

## Lancer le jeu

Le jeu s'exécute avec `rdc`, la ligne de commande de RDCore, compilée à partir du référentiel [RDCore](https://github.com/rubberduck-vba/RDCore). Son contrôleur web utilise la bibliothèque `RDWeb` de l'extension [RDCore.Web](https://github.com/rubberduck-vba/RDCore.Web), que le projet référence par son nom : `PublishExtension.ps1 -PlatformRoot <le dossier de la plateforme>`, à partir du référentiel RDCore.Web, publie l'extension dans la plateforme. À partir du dossier de ce référentiel :

```
rdc run NavalBattle
```

Le jeu ouvre une fenêtre avec les deux grilles. Choisissez qui joue chaque grille, Human ou l'un des joueurs de l'ordinateur, puis cliquez sur **Ready**. Une personne place ses cinq navires sur sa propre grille : pointez une case pour y déplacer le navire, cliquez avec le bouton droit pour le tourner, et cliquez pour le placer. Cliquez de nouveau sur **Ready**, puis tirez sur l'autre grille en cliquant sur ses cases. Quand l'ordinateur joue les deux grilles, toute la partie se déroule dans la fenêtre. Fermer la fenêtre termine la partie. Avec `--console` (voir plus bas), le jeu se joue plutôt dans la console.

Dans la console, le jeu demande qui joue chaque grille : Human, Random, Fair-play ou Merciless (la première lettre suffit). Une personne place ses cinq navires, puis joue à tour de rôle avec l'ordinateur, un tir chacun, jusqu'à ce qu'une flotte soit coulée. Une case est une lettre de colonne et un numéro de ligne, comme `B3`; un navire part de sa première case vers la droite, ou vers le bas avec un `V` : `B3 V`. Une réponse vide termine la partie. Sous Windows, les questions sont des boîtes de dialogue. Le jeu lui-même est en anglais.

Après le chemin, `--player1 <joueur>` et `--player2 <joueur>` nomment les joueurs (la fenêtre s'ouvre avec ces joueurs déjà choisis), `--msforms` fait jouer dans la fenêtre Microsoft Forms à la place, sous Windows, pour comparer les deux fenêtres, `--console` fait jouer dans la console, et `--seed <nombre>` fixe la graine aléatoire, pour qu'une partie puisse être rejouée coup pour coup :

```
rdc run NavalBattle --player1 merciless --player2 fairplay --seed 42
```

Les tests unitaires du jeu sont un projet à part, `NavalBattle.Tests/`, qui référence le projet du jeu et la bibliothèque `RDTest` de l'extension [RDCore.UnitTesting](https://github.com/rubberduck-vba/RDCore.UnitTesting), publiée dans la plateforme comme RDCore.Web. `rdc test` les exécute, et se termine avec le code 1 quand un test échoue :

```
rdc test NavalBattle.Tests
```

`--unattended` avant le chemin exécute la partie sans personne pour la regarder. `rdc` donne aussi l'option au jeu, et l'ordinateur tire sans la pause qu'il prend avant chaque tir. Personne ne répond non plus aux boîtes de dialogue : une partie sans surveillance se joue donc dans la console, avec les deux joueurs nommés :

```
rdc run --unattended NavalBattle --console --player1 merciless --player2 fairplay
```

![La fenêtre du jeu, où l'ordinateur joue les deux grilles : un tir réussi étourdit le gros canard du navire touché.](./assets/game-form-screenshot.png)

### Dans une page web

Le jeu se joue aussi dans une page web : une interface React dans `web/`, par-dessus le contrôleur du jeu, que sert [RDCore.Web](https://github.com/rubberduck-vba/RDCore.Web). Chaque partie s'exécute sur une machine qui lui est propre, gardée pour elle tant qu'elle se joue. Il faut `rdc`, l'hôte de RDCore.Web (`RDCore.Web.Host`, dans le dossier `Extensions/RDCore.Web/` de la plateforme une fois l'extension publiée) et [Node.js](https://nodejs.org/). À partir du dossier de ce référentiel :

1. `rdc compose NavalBattle` écrit le programme du jeu dans `NavalBattle/bin/Debug/NavalBattle.rdcomposition`.
2. `npm install`, puis `npm run build`, dans `web/` écrit la page dans `web/dist/`.
3. L'hôte sert les deux :

   ```
   RDCore.Web.Host --RDWeb:Composition NavalBattle/bin/Debug/NavalBattle.rdcomposition --webroot web/dist --urls http://localhost:5000
   ```

4. Ouvrez <http://localhost:5000>, choisissez qui joue chaque grille, puis cliquez sur **New game**. La partie se joue comme dans sa fenêtre. **Leave the game** la termine.

Une nouvelle partie prend quelques secondes à démarrer, le temps que sa machine charge le programme. Pour travailler sur la page, `npm run dev` dans `web/` la sert à <http://localhost:5173> et passe ses requêtes à l'hôte que nomme `RDWEB_HOST`, `http://localhost:5000` s'il n'est pas défini. `npm test` exécute les tests de la page.

La page appelle les points de terminaison du jeu par un client typé par le document OpenAPI de l'hôte. Quand les points de terminaison du contrôleur changent, `npm run api` dans `web/`, l'hôte en marche à `http://localhost:5000` et servant le document (`--RDWeb:OpenApi true` ajouté à la commande de l'étape 3), réécrit leurs types dans `web/src/schema.d.ts`.

## Voir aussi

- [RDCore](https://github.com/rubberduck-vba/RDCore) : la plateforme, son _runtime_ et son serveur de langage
- [RDCore.Forms](https://github.com/rubberduck-vba/RDCore.Forms) : RDForms, la bibliothèque de formulaires avec laquelle s'affiche la fenêtre du jeu
- [RDCore.Web](https://github.com/rubberduck-vba/RDCore.Web) : le cadriciel web dont l'hôte sert le contrôleur du jeu à sa page web
- [RDCore.UnitTesting](https://github.com/rubberduck-vba/RDCore.UnitTesting) : l'extension de tests unitaires, dont la bibliothèque `RDTest` sert à écrire les tests du jeu
- [Code de conduite](https://github.com/rubberduck-vba/RDCore/blob/main/CODE_OF_CONDUCT.fr.md)
- [Contribuer](https://github.com/rubberduck-vba/RDCore/blob/main/CONTRIBUTING.md) : ouvert aux individus selon le [CLA de RDCore](https://github.com/rubberduck-vba/RDCore/blob/main/CLA.fr.md), une seule signature pour tous les dépôts de RDCore; les contributions corporatives sont prévues

> [!IMPORTANT]
> **Licence :** Bataille navale RD-VBA est distribuée sous la licence **MIT** ([LICENSE](LICENSE)). [NOTICE.md](NOTICE.md) est l'avis du jeu.

<hr/>
<p align='center'><img alt='Logo™ 9562-7303 Québec inc.' src='./assets/vector-ducky.svg' style='width:200px; align:center;' /></p>
<h6 align='center'>V I V A T ❤️ C U C U M I S ™</h6>
<p align='center' style='font-size:8pt;'>
<small>© Copyright <strong>9562-7303 Québec inc.</strong> (2026)<br/><em>Seul, &quot;Rubberduck&quot; est utilisé pour fins de référence au projet open-source legacy <strong>utilisé publiquement ainsi depuis 2015</strong> et sans lien ni affiliation avec tout tiers détenteur d'une marque semblable dans quelque juridiction que ce soit.<br/>&quot;Rubberduck VBA&quot;, &quot;RDCore&quot; et &quot;VIVAT CUCUMIS&quot; sont des marques de commerce revendiquées par 9562-7303 Québec inc. (en attente); Toutes les marques appartiennent à leur détenteur respectif.<br/>RDCore.Demo.NavalBattle n'est pas un produit de Microsoft et n'est pas affilié à Microsoft, ni directement, ni indirectement.</em><br/><br/><em>If used alone, &quot;Rubberduck&quot; is used as a reference to the legacy open-source project <strong>the same way it has been used publicly since 2015</strong> and without any links or affiliation with any third-party trademark holders of a similar trademark in any jurisdiction.<br/>&quot;Rubberduck VBA&quot;, &quot;RDCore&quot; and &quot;VIVAT CUCUMIS&quot; are trademarks claimed by 9562-7303 Québec inc. (pending). All trademarks belong to their respective owners.<br/>RDCore.Demo.NavalBattle is not a Microsoft product and is not affiliated with Microsoft, directly or indirectly.</em></small>
</p>
