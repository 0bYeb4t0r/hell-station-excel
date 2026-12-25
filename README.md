<div align="center">

# 🔥 HELL STATION

**English** · [Русский](README.ru.md)

**A retro first-person shooter inside Microsoft Excel**

[![Excel for Windows](https://img.shields.io/badge/Excel-Windows-217346?style=flat-square)](https://github.com/0bYeb4t0r/hell-station-excel/releases/latest/download/DOOM_Excel.xlsm)
[![VBA + GDI](https://img.shields.io/badge/VBA-Win32%20GDI-384862?style=flat-square)](src/Engine.bas)
[![320 x 200](https://img.shields.io/badge/320%C3%97200-raycasting-c54221?style=flat-square)](src/Engine.bas#L250)
[![MIT + NO CLAUDE](https://img.shields.io/badge/License-MITNC--1.0-b2202a?style=flat-square)](LICENSE)

**[⬇️ Download the game (.xlsm)](https://github.com/0bYeb4t0r/hell-station-excel/releases/latest/download/DOOM_Excel.xlsm)** &nbsp;·&nbsp; [📦 ZIP + guide](https://github.com/0bYeb4t0r/hell-station-excel/releases/latest/download/HELL-STATION.zip) &nbsp;·&nbsp; [All releases](https://github.com/0bYeb4t0r/hell-station-excel/releases)

<img src="screenshots/gameplay.png" alt="Firing a shotgun in Berth 01 with the Excel ribbon and game HUD visible" width="100%">

**One deck · 59 enemies · Two weapons · One secret room**

[Title screen](screenshots/menu.png) · [Engine source](src/Engine.bas)

</div>

Deck 01 has gone silent. Clawed creatures and armed robots stand between you and the evacuation bay. Start with the pistol, switch to the shotgun when they get close, and keep an eye on the face in the status bar.

## 🚀 Quick start

1. Download [DOOM_Excel.xlsm](https://github.com/0bYeb4t0r/hell-station-excel/releases/latest/download/DOOM_Excel.xlsm) and open it in **desktop Excel for Windows with VBA7**.
2. The game runs VBA macros. Review the [source](src/) and allow macros only if you trust the workbook and your organization permits it.
3. Click **PLAY**. Press **M** for mouse look. Arrow keys turn the camera by default.

Everything runs offline from the workbook. No Python, add-ins, or separate asset downloads are required. Excel for the web and Excel for macOS are unsupported.

## 🎮 Controls

| Action | Input |
| --- | --- |
| Move and sprint | <kbd>W</kbd> <kbd>A</kbd> <kbd>S</kbd> <kbd>D</kbd> · hold <kbd>Shift</kbd> |
| Turn | <kbd>←</kbd> <kbd>→</kbd> · <kbd>M</kbd> toggles mouse look |
| Fire | <kbd>Ctrl</kbd> or left click |
| Pistol / shotgun | <kbd>1</kbd> / <kbd>2</kbd> |
| Open a door or inspect a panel | <kbd>E</kbd> |
| Map and current objective | <kbd>Tab</kbd> |
| Pause / resume | <kbd>Esc</kbd> / <kbd>Enter</kbd> |
| Main menu / restart | <kbd>Esc</kbd> while paused / <kbd>R</kbd> |
| Sound / FPS counter | <kbd>F</kbd> / <kbd>F3</kbd> |

> 💡 Stay on the catwalks. Green spills drain your health. The green barrels are harmless scenery, so save your ammo.

## 🗝️ Finding the exit

| Coolant | Evac Bay |
| :---: | :---: |
| ![Catwalk over a toxic spill](screenshots/coolant.png) | ![Firefight near the evacuation gate](screenshots/evac.png) |

<details>
<summary>Stuck? Reveal the route and deck map</summary>

Leave **Freight Hall** through the south door. Pick up the gold card in **Coolant**, then use the west gate to loop back to the hall. Unlock the north door. Defeat all six guards in **Evac Bay** and press **E** at the green **EXIT** door.

![Deck map showing doors, the keycard and the exit](screenshots/map.png)

</details>

## 🛠️ How Excel draws a frame

The [game loop](src/Engine.bas#L1232) polls input, advances the simulation using elapsed time and draws into a **320 × 200** pixel buffer. The [raycaster](src/Engine.bas#L250) finds the nearest wall for each screen column. The [sprite renderer](src/Engine.bas#L298) checks those distances to hide enemies behind cover. [Windows GDI](src/Engine.bas#L194) scales the finished frame into the worksheet window.

The hidden `Assets` sheet stores textures, sprites, sounds, the level and lighting data. [ThisWorkbook.vba](src/ThisWorkbook.vba) fits the title screen to the Excel window on launch. The `src` files are included for inspection. The workbook already contains the code.

<details>
<summary>📊 Performance in Excel 16.0 for Windows · 59.18 FPS average</summary>

| Scene | Frames | Average FPS |
| --- | ---: | ---: |
| Berth 01 | 299 | 59.67 |
| Freight Hall | 279 | 55.71 |
| Coolant | 322 | 64.20 |
| Evac Bay | 286 | 57.14 |

The engine presented 1,186 frames in 20.04 seconds at an output size of 1416 × 885 in the foreground Excel window. Performance varies with hardware and window size.

An automated route with precise aiming finished the level in 4 minutes 16 seconds of game time, found the secret room and defeated 58 of 59 enemies. The test driver is excluded from the playable workbook.

</details>

## 👤 Author & license

**Александр Стёпин** · [@0bYeb4t0r](https://github.com/0bYeb4t0r)

The menu background and sprites were created with ImageGen. Sound effects were made with Sound. Surface textures, HUD panels and lighting were generated procedurally.

© 2026 Александр Стёпин (0bYeb4t0r). [MIT + NO CLAUDE (MITNC-1.0)](LICENSE) is an MIT-based license that excludes Anthropic and related parties as defined in Section 2. [License origin](https://github.com/the-shop/mitnc).
