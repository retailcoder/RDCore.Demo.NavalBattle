# RDCore.Demo.NavalBattle
<sup>_Ce document est disponible en [français](./README.fr.md)_</sup>

![VIVAT CUCUMIS](./assets/vivat-cucumis-stonecore.png)
<h6 align='center'>V I V A T ❤️ C U C U M I S ™</h6>
<p align='center'><small><a href='https://rubberduckvba.ca'>rubberduckvba.ca</a></small></p>
<hr/>

## Overview

RD-VBA Naval Battle is a naval battle game written in VBA by the author of Rubberduck to show object-oriented VBA: interfaces and `Implements`, factory methods, events between classes, and custom errors. It was legacy Rubberduck's showcase.

This repository holds the game's port to the [RDCore](https://github.com/rubberduck-vba/RDCore) platform, which opens, runs and debugs VBA without Office hosting it.

[![Run](https://github.com/rubberduck-vba/RDCore.Demo.NavalBattle/actions/workflows/run.yml/badge.svg)](https://github.com/rubberduck-vba/RDCore.Demo.NavalBattle/actions/workflows/run.yml)

## Installation

RD-VBA Naval Battle is in **pre-alpha** development. It plays in the RDForms window, in the console where the window cannot open, and in a web page: a person against the computer, or the computer against itself.

There is no release: the game runs from this repository's source, with an `rdc` of the RDCore platform, as [Running the game](#running-the-game) says.

## Running the game

The game runs with `rdc`, the RDCore command line, built from the [RDCore](https://github.com/rubberduck-vba/RDCore) repository. Its web controller uses the `RDWeb` library of the [RDCore.Web](https://github.com/rubberduck-vba/RDCore.Web) extension, which the project references by name: `PublishExtension.ps1 -PlatformRoot <the platform's folder>`, from the RDCore.Web repository, publishes the extension into the platform. From the folder of this repository:

```
rdc run NavalBattle
```

The game opens a window with both grids. Pick who plays each grid, Human or one of the computer's players, then click **Ready**. A person places their five ships on their own grid: point at a cell to move the ship there, right-click to turn it, and click to place it. Click **Ready** again, then fire at the other grid by clicking its cells. When the computer plays both grids, the whole game plays out in the window. Closing the window ends the game. With `--console` (see below), the game plays in the console instead.

In the console, the game asks who plays each grid: Human, Random, Fair-play or Merciless (the first letter is enough). A person places their five ships, then takes turns with the computer, one shot each, until a fleet is sunk. A cell is a column letter and a row number, like `B3`; a ship goes across the grid from its first cell, or down with a `V`: `B3 V`. An empty answer ends the game. On Windows, the questions are dialog boxes.

After the path, `--player1 <player>` and `--player2 <player>` name the players (the window opens with them already picked), `--msforms` plays in the Microsoft Forms window instead, on Windows, to compare the two windows, `--console` plays in the console, and `--seed <number>` fixes the random seed, so that a game can be played again move for move:

```
rdc run NavalBattle --player1 merciless --player2 fairplay --seed 42
```

The game's unit tests are a project of their own, `NavalBattle.Tests/`, which references the game's project and the `RDTest` library of the [RDCore.UnitTesting](https://github.com/rubberduck-vba/RDCore.UnitTesting) extension, published into the platform as RDCore.Web is. `rdc test` runs them, and exits 1 when a test fails:

```
rdc test NavalBattle.Tests
```

`--unattended` before the path runs the game with nobody to watch it. `rdc` gives the switch to the game as well, and the computer shoots without the pause it takes before each shot. Nobody answers a dialog either, so an unattended game plays in the console, with both players named:

```
rdc run --unattended NavalBattle --console --player1 merciless --player2 fairplay
```

![The game form, with the computer playing both grids: a hit makes the big duck of its ship dizzy.](./assets/game-form-screenshot.png)

### In a web page

The game also plays in a web page: a React front end in `web/`, over the game's controller, which [RDCore.Web](https://github.com/rubberduck-vba/RDCore.Web) serves. Each game runs on a machine of its own, kept for it while it plays. It takes `rdc`, the RDCore.Web host (`RDCore.Web.Host`, in the platform's `Extensions/RDCore.Web/` folder once the extension is published) and [Node.js](https://nodejs.org/). From the folder of this repository:

1. `rdc compose NavalBattle` writes the game's program to `NavalBattle/bin/Debug/NavalBattle.rdcomposition`.
2. `npm install`, then `npm run build`, in `web/` writes the page to `web/dist/`.
3. The host serves both:

   ```
   RDCore.Web.Host --RDWeb:Composition NavalBattle/bin/Debug/NavalBattle.rdcomposition --webroot web/dist --urls http://localhost:5000
   ```

4. Open <http://localhost:5000>, pick who plays each grid, and click **New game**. The game plays as it does in its window. **Leave the game** ends it.

A new game takes a few seconds to start while its machine loads the program. To work on the page, `npm run dev` in `web/` serves it at <http://localhost:5173> and passes its requests on to the host that `RDWEB_HOST` names, `http://localhost:5000` when it is not set. `npm test` runs the page's tests.

The page calls the game's endpoints through a client typed by the host's OpenAPI document. When the controller's endpoints change, `npm run api` in `web/`, with the host running at `http://localhost:5000` and serving the document (`--RDWeb:OpenApi true` added to the command of step 3), writes their types to `web/src/schema.d.ts` again.

## See also

- [RDCore](https://github.com/rubberduck-vba/RDCore): the platform, its runtime and its language server
- [RDCore.Forms](https://github.com/rubberduck-vba/RDCore.Forms): RDForms, the form toolkit the game's window is shown with
- [RDCore.Web](https://github.com/rubberduck-vba/RDCore.Web): the web framework whose host serves the game's controller to its web page
- [RDCore.UnitTesting](https://github.com/rubberduck-vba/RDCore.UnitTesting): the unit testing extension, whose `RDTest` library the game's tests are written with
- [Code of Conduct](https://github.com/rubberduck-vba/RDCore/blob/main/CODE_OF_CONDUCT.md)
- [Contributing](https://github.com/rubberduck-vba/RDCore/blob/main/CONTRIBUTING.md): open to individuals under the [RDCore CLA](https://github.com/rubberduck-vba/RDCore/blob/main/CLA.md), one signature for every RDCore repository; corporate contributions are planned

> [!IMPORTANT]
> **License:** RD-VBA Naval Battle is licensed under the **MIT** license ([LICENSE](LICENSE)). [NOTICE.md](NOTICE.md) is the game's notice.

<hr/>
<p align='center'><img alt='Logo™ 9562-7303 Québec inc.' src='./assets/vector-ducky.svg' style='width:200px; align:center;' /></p>
<h6 align='center'>V I V A T ❤️ C U C U M I S ™</h6>
<p align='center' style='font-size:8pt;'>
<small>© Copyright <strong>9562-7303 Québec inc.</strong> (2026)<br/><em>Seul, &quot;Rubberduck&quot; est utilisé pour fins de référence au projet open-source legacy <strong>utilisé publiquement ainsi depuis 2015</strong> et sans lien ni affiliation avec tout tiers détenteur d'une marque semblable dans quelque juridiction que ce soit.<br/>&quot;Rubberduck VBA&quot;, &quot;RDCore&quot; et &quot;VIVAT CUCUMIS&quot; sont des marques de commerce revendiquées par 9562-7303 Québec inc. (en attente); Toutes les marques appartiennent à leur détenteur respectif.<br/>RDCore.Demo.NavalBattle n'est pas un produit de Microsoft et n'est pas affilié à Microsoft, ni directement, ni indirectement.</em><br/><br/><em>If used alone, &quot;Rubberduck&quot; is used as a reference to the legacy open-source project <strong>the same way it has been used publicly since 2015</strong> and without any links or affiliation with any third-party trademark holders of a similar trademark in any jurisdiction.<br/>&quot;Rubberduck VBA&quot;, &quot;RDCore&quot; and &quot;VIVAT CUCUMIS&quot; are trademarks claimed by 9562-7303 Québec inc. (pending). All trademarks belong to their respective owners.<br/>RDCore.Demo.NavalBattle is not a Microsoft product and is not affiliated with Microsoft, directly or indirectly.</em></small>
</p>
