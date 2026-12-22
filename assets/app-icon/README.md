# GridCraft+ app icon

Original hand-crafted desktop app icon for **GridCraft+**: a tilted ivory ledger page (with folded
top-right corner, emerald header row and row-number column, tinted selected cell with its fill
handle, and a double rule under the total) on a full-bleed emerald-gradient rounded tile, anchored
at the bottom-right by the GridCraft+ deep-forest medallion badge with a bold warm-gold `+` symbol.
It is clean-room original vector geometry written by hand for this repository (MIT OR Apache-2.0),
deliberately not modelled on any vendor's spreadsheet logo (no letters, no "X", no overlapping
panels).

## Palette

| Colour | Hex | Used for |
|---|---|---|
| Emerald light → deep | `#22b568` → `#12794a` | Full-bleed tile gradient and subtle inner sheen |
| Header emerald | `#189254` | Ledger header row and row-number column |
| Deep forest | `#11663e` → `#093c24` (`#0d5232`) | Bottom-right `+` medallion fill |
| Warm gold | `#f5c542` | Rounded-cap `+` symbol inside the medallion |
| Ivory paper | `#f3ede0` (fold `#e2d9c6`) | Ledger page body and medallion halo ring |
| Ink | `#0b0b0c` | Line work, selected cell frame, and fill handle |

## Geometry

A 512 × 512 viewBox, clipped to a rounded square with `rx="112"`, with a subtle top-lit inner highlight
and outer contour so the squircle reads crisply on both light and dark Windows taskbars and macOS
Docks. Windows and Linux use the full tile. The macOS icons (`.icns`, `gridcraft-macos-512.png`) sit
on Apple's 824/1024 grid (`viewBox="-62.136 -62.136 636.272 636.272"`) with a transparent margin.
The `+` medallion is centred at `(392, 392)` with radius `76` so it remains concentric with the
bottom-right `rx="112"` corner and stays legible down to 16 × 16 px.

## Files

| File | Use |
|---|---|
| `gridcraft.svg` | Canonical artwork; also `hicolor/scalable` |
| `gridcraft-1024.png` | 1024 px render of the full tile |
| `gridcraft-macos-512.png` | Runtime Dock icon on macOS (for `apps/gridcraft` to embed) |
| `gridcraft.icns` | macOS bundle icon (`CFBundleIconFile`), 11 Apple PNG slots |
| `gridcraft.ico` | Windows exe icon, 9 frames 16–256 px (embedded by `apps/gridcraft/build.rs`) |
| `hicolor/<size>/apps/ai.storyteller.gridcraft.png` | Linux icon theme, 16–512 px; the 256 px one is also the runtime window icon on Windows and Linux |
| `hicolor/scalable/apps/ai.storyteller.gridcraft.svg` | Linux scalable icon |
| `LICENSE.txt` | MIT OR Apache-2.0 |

The app ID is `ai.storyteller.gridcraft`. It's used for the hicolor icon names, the Wayland app
ID and `packaging/linux/ai.storyteller.gridcraft.desktop`.

## Regenerate

Edit `gridcraft.svg`, then run `packaging/icons.sh` (needs `resvg`, and `iconutil` on macOS, plus
`cargo xtask ico`), or render every frame at its native size via headless Chrome and pack the
9-frame `.ico` and 11-slot `.icns` containers. Every frame is rendered directly from the SVG at its
target pixel size (no upscaling).

## Nightly channel

The nightly (`nightly-v1`) derivatives keep the exact GridCraft+ ledger and `+` medallion geometry
and Mac padding unchanged, and deepen only the emerald field to dark pine (`#14532d` → `#0d3b20`)
in `gridcraft-nightly.svg`. There is no channel letter or crescent; the app and the Launcher name
the channel in text (`GridCraft Nightly`, the `ai.storyteller.gridcraft.nightly-v1` window id).

`gridcraft-nightly.svg` is the vector master. `packaging/nightly-icons.py` renders every frame from
it at its own size (never an upscale) and packs the nine-frame ICO and the eleven-slot ICNS; it
uses `resvg` when present, else a headless Chrome. Each output's SHA-256, the palette and the
method are recorded in [`nightly-provenance.json`](nightly-provenance.json), and
`python3 packaging/nightly-icons.py --check` verifies the committed files still match it.
