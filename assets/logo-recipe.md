# The llm-office logo: an SVG recipe

<!-- Written by `npm run logo` from the geometry in scripts/icons.mjs: change the numbers there, not this file. -->

Everything needed to redraw the llm-office logo exactly, in any tool that draws vectors, and
the rules for using it. The finished files are beside this one; the recipe is for when a file
is not enough: a brand sheet, a slide master, a sticker, a sign, another drawing program.

| File | Use it for |
| --- | --- |
| `logo.svg` | The mark, drawn on 96 units. Anything larger than 32 px. |
| `logo-small.svg` | The mark, drawn on 16 units. 16 to 32 px. |
| `logo-lockup.svg` | The mark and the wordmark, on light backgrounds. |
| `logo-lockup-dark.svg` | The mark and the wordmark, on dark backgrounds. |

## The idea

A document that is also a speech bubble: a white sheet with its top-right corner folded over
and a tail at the bottom left, on a rounded tile that runs from indigo through violet to
fuchsia. On the sheet, three dots, a model typing, in emerald, blue and amber: a spreadsheet,
a document and slides, said by colour alone. No letters in the mark, no outlines, flat shapes.

## Palette

| Role | Colour | Hex | RGB |
| --- | --- | --- | --- |
| Tile gradient, start (top left) | indigo | `#4F46E5` | `rgb(79, 70, 229)` |
| Tile gradient, middle | violet | `#7C3AED` | `rgb(124, 58, 237)` |
| Tile gradient, end (bottom right) | fuchsia | `#C026D3` | `rgb(192, 38, 211)` |
| Sheet and tail | white | `#FFFFFF` | `rgb(255, 255, 255)` |
| Fold | pale violet | `#C4B5FD` | `rgb(196, 181, 253)` |
| Dot 1: the spreadsheet | emerald | `#10B981` | `rgb(16, 185, 129)` |
| Dot 2: the document | blue | `#3B82F6` | `rgb(59, 130, 246)` |
| Dot 3: the slides | amber | `#F59E0B` | `rgb(245, 158, 11)` |
| Shadow under the sheet | deep indigo | `#1E1B4B` | `rgb(30, 27, 75)` at 26% opacity |
| Wordmark on a light background | ink | `#0F172A` | `rgb(15, 23, 42)` |
| Wordmark on a dark background | near-white | `#F1F5F9` | `rgb(241, 245, 249)` |

## The mark, on 96 units

Draw back to front, in this order.

1. **Canvas.** A square of 96 × 96 units, origin at the top left, y pointing down.
2. **Tile.** A rounded square that fills the canvas, corner radius 21.12 (22% of the side). Fill it with a linear gradient from the top-left corner to the bottom-right corner: `#4F46E5` at 0%, `#7C3AED` at 50%, `#C026D3` at 100%.
3. **Sheet.** A rectangle from (20, 15) to (76, 68), 56 wide and 53 tall, corners rounded at radius 8. The top-right corner is not rounded: it is cut off by a straight line from (61, 15) to (76, 30).
4. **Tail.** A right triangle hanging from the sheet's bottom edge, upright side on the left: (30, 68), (43, 68) and the tip at (30, 80). Sheet and tail are one shape.
5. **Fill and shadow.** Fill that shape `#FFFFFF`. Under it, a drop shadow: no sideways offset, 2 down, Gaussian blur of standard deviation 2, colour `#1E1B4B` at 26% opacity.
6. **Fold.** The turned-over corner: the triangle (61, 15), (76, 30), (61, 30), with its inner corner at (61, 30) rounded at radius 3. Fill `#C4B5FD`, no shadow.
7. **Dots.** Three circles of radius 5.6 on one row, drawn last: `#10B981` centred at (34, 45), `#3B82F6` centred at (48, 45), `#F59E0B` centred at (62, 45). Left to right they are always emerald, blue, amber.

The sheet and tail as one SVG path, and the fold as another:

```text
M28 15 H61 L76 30 V60 A8 8 0 0 1 68 68 H43 L30 80 V68 H28 A8 8 0 0 1 20 60 V23 A8 8 0 0 1 28 15 Z
M61 15 L76 30 H64 A3 3 0 0 1 61 27 Z
```

The whole drawing as one file (`logo.svg`). Paste it as it is:

```svg
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 96 96" width="96" height="96" role="img" aria-labelledby="llm-logo-title">
  <title id="llm-logo-title">llm-office</title>
  <!-- The llm-office mark at 96 units: a document that is also a speech bubble, and a model typing in it.
       Written by `npm run logo` from the geometry in scripts/icons.mjs: change the numbers there, not this file. -->
  <defs><linearGradient id="llm-logo-tile" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#4F46E5"/><stop offset="0.5" stop-color="#7C3AED"/><stop offset="1" stop-color="#C026D3"/></linearGradient><filter id="llm-logo-shadow" x="-30%" y="-30%" width="160%" height="170%"><feDropShadow dx="0" dy="2" stdDeviation="2" flood-color="#1E1B4B" flood-opacity="0.26"/></filter></defs>
  <rect width="96" height="96" rx="21.12" fill="url(#llm-logo-tile)"/>
  <path d="M28 15 H61 L76 30 V60 A8 8 0 0 1 68 68 H43 L30 80 V68 H28 A8 8 0 0 1 20 60 V23 A8 8 0 0 1 28 15 Z" fill="#FFFFFF" filter="url(#llm-logo-shadow)"/>
  <path d="M61 15 L76 30 H64 A3 3 0 0 1 61 27 Z" fill="#C4B5FD"/>
  <circle cx="34" cy="45" r="5.6" fill="#10B981"/>
  <circle cx="48" cy="45" r="5.6" fill="#3B82F6"/>
  <circle cx="62" cy="45" r="5.6" fill="#F59E0B"/>
</svg>
```

## The small mark, on 16 units

The same shapes, proportioned for few pixels: a bigger fold, and dots two pixels wide with a
pixel between them at 16 px. Every edge is on a half unit, so it lands on a pixel boundary at
32 px. Use it at 32 px and below; scaling the full mark down instead gives a blurred fold and
dots that run together.

1. **Canvas.** A square of 16 × 16 units, origin at the top left, y pointing down.
2. **Tile.** A rounded square that fills the canvas, corner radius 3.5 (21.88% of the side). Fill it with a linear gradient from the top-left corner to the bottom-right corner: `#4F46E5` at 0%, `#7C3AED` at 50%, `#C026D3` at 100%.
3. **Sheet.** A rectangle from (3, 2) to (13, 11), 10 wide and 9 tall, corners rounded at radius 1.5. The top-right corner is not rounded: it is cut off by a straight line from (10, 2) to (13, 5).
4. **Tail.** A right triangle hanging from the sheet's bottom edge, upright side on the left: (5, 11), (7.5, 11) and the tip at (5, 13.5). Sheet and tail are one shape.
5. **Fill and shadow.** Fill that shape `#FFFFFF`. Under it, a drop shadow: no sideways offset, 0.4 down, Gaussian blur of standard deviation 0.4, colour `#1E1B4B` at 26% opacity.
6. **Fold.** The turned-over corner: the triangle (10, 2), (13, 5), (10, 5), with its inner corner at (10, 5) rounded at radius 0.5. Fill `#C4B5FD`, no shadow.
7. **Dots.** Three circles of radius 1.1 on one row, drawn last: `#10B981` centred at (5, 7), `#3B82F6` centred at (8, 7), `#F59E0B` centred at (11, 7). Left to right they are always emerald, blue, amber.

The sheet and tail as one SVG path, and the fold as another:

```text
M4.5 2 H10 L13 5 V9.5 A1.5 1.5 0 0 1 11.5 11 H7.5 L5 13.5 V11 H4.5 A1.5 1.5 0 0 1 3 9.5 V3.5 A1.5 1.5 0 0 1 4.5 2 Z
M10 2 L13 5 H10.5 A0.5 0.5 0 0 1 10 4.5 Z
```

The whole drawing as one file (`logo-small.svg`):

```svg
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 16 16" width="16" height="16" role="img" aria-labelledby="llm-logo-small-title">
  <title id="llm-logo-small-title">llm-office</title>
  <!-- The llm-office mark at 16 units, for 16 and 32 px: every edge on a pixel boundary.
       Written by `npm run logo` from the geometry in scripts/icons.mjs: change the numbers there, not this file. -->
  <defs><linearGradient id="llm-logo-small-tile" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#4F46E5"/><stop offset="0.5" stop-color="#7C3AED"/><stop offset="1" stop-color="#C026D3"/></linearGradient><filter id="llm-logo-small-shadow" x="-30%" y="-30%" width="160%" height="170%"><feDropShadow dx="0" dy="0.4" stdDeviation="0.4" flood-color="#1E1B4B" flood-opacity="0.26"/></filter></defs>
  <rect width="16" height="16" rx="3.5" fill="url(#llm-logo-small-tile)"/>
  <path d="M4.5 2 H10 L13 5 V9.5 A1.5 1.5 0 0 1 11.5 11 H7.5 L5 13.5 V11 H4.5 A1.5 1.5 0 0 1 3 9.5 V3.5 A1.5 1.5 0 0 1 4.5 2 Z" fill="#FFFFFF" filter="url(#llm-logo-small-shadow)"/>
  <path d="M10 2 L13 5 H10.5 A0.5 0.5 0 0 1 10 4.5 Z" fill="#C4B5FD"/>
  <circle cx="5" cy="7" r="1.1" fill="#10B981"/>
  <circle cx="8" cy="7" r="1.1" fill="#3B82F6"/>
  <circle cx="11" cy="7" r="1.1" fill="#F59E0B"/>
</svg>
```

## The lockup

The mark with the name beside it.

1. **Box.** 244 × 80 units.
2. **Mark.** The 96-unit mark at the left edge, scaled by 0.83 so that it is as tall as the box.
3. **Wordmark.** The text `llm-office`, all lower case, starting at x = 98 with its baseline at y = 51, 31 units high, letter spacing -0.4. `llm` is semibold (weight 600) and `-office` is regular (weight 400).
4. **Typeface.** The viewer's own interface font, so no font is fetched or embedded: `-apple-system, BlinkMacSystemFont, 'Segoe UI', system-ui, Roboto, 'Helvetica Neue', Arial, sans-serif`. For print, or anywhere the letterforms must not vary, set the wordmark in one face from that list and convert it to outlines.
5. **Colour.** `#0F172A` on light backgrounds, `#F1F5F9` on dark ones. The mark itself does not change.

For light backgrounds (`logo-lockup.svg`):

```svg
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 244 80" width="244" height="80" role="img" aria-labelledby="llm-lockup-title">
  <title id="llm-lockup-title">llm-office</title>
  <!-- The lockup for light backgrounds: the mark, then the wordmark in the system UI font, so no font
       is fetched or embedded. Written by `npm run logo` from the geometry in scripts/icons.mjs: change the numbers there, not this file. -->
  <defs><linearGradient id="llm-lockup-tile" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#4F46E5"/><stop offset="0.5" stop-color="#7C3AED"/><stop offset="1" stop-color="#C026D3"/></linearGradient><filter id="llm-lockup-shadow" x="-30%" y="-30%" width="160%" height="170%"><feDropShadow dx="0" dy="2" stdDeviation="2" flood-color="#1E1B4B" flood-opacity="0.26"/></filter></defs>
  <g transform="scale(0.83)">
    <rect width="96" height="96" rx="21.12" fill="url(#llm-lockup-tile)"/>
    <path d="M28 15 H61 L76 30 V60 A8 8 0 0 1 68 68 H43 L30 80 V68 H28 A8 8 0 0 1 20 60 V23 A8 8 0 0 1 28 15 Z" fill="#FFFFFF" filter="url(#llm-lockup-shadow)"/>
    <path d="M61 15 L76 30 H64 A3 3 0 0 1 61 27 Z" fill="#C4B5FD"/>
    <circle cx="34" cy="45" r="5.6" fill="#10B981"/>
    <circle cx="48" cy="45" r="5.6" fill="#3B82F6"/>
    <circle cx="62" cy="45" r="5.6" fill="#F59E0B"/>
  </g>
  <text x="98" y="51" font-family="-apple-system, BlinkMacSystemFont, 'Segoe UI', system-ui, Roboto, 'Helvetica Neue', Arial, sans-serif" font-size="31" letter-spacing="-0.4" fill="#0F172A"><tspan font-weight="600">llm</tspan><tspan font-weight="400">-office</tspan></text>
</svg>
```

For dark backgrounds (`logo-lockup-dark.svg`):

```svg
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 244 80" width="244" height="80" role="img" aria-labelledby="llm-lockup-dark-title">
  <title id="llm-lockup-dark-title">llm-office</title>
  <!-- The lockup for dark backgrounds: the mark, then the wordmark in the system UI font, so no font
       is fetched or embedded. Written by `npm run logo` from the geometry in scripts/icons.mjs: change the numbers there, not this file. -->
  <defs><linearGradient id="llm-lockup-dark-tile" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#4F46E5"/><stop offset="0.5" stop-color="#7C3AED"/><stop offset="1" stop-color="#C026D3"/></linearGradient><filter id="llm-lockup-dark-shadow" x="-30%" y="-30%" width="160%" height="170%"><feDropShadow dx="0" dy="2" stdDeviation="2" flood-color="#1E1B4B" flood-opacity="0.26"/></filter></defs>
  <g transform="scale(0.83)">
    <rect width="96" height="96" rx="21.12" fill="url(#llm-lockup-dark-tile)"/>
    <path d="M28 15 H61 L76 30 V60 A8 8 0 0 1 68 68 H43 L30 80 V68 H28 A8 8 0 0 1 20 60 V23 A8 8 0 0 1 28 15 Z" fill="#FFFFFF" filter="url(#llm-lockup-dark-shadow)"/>
    <path d="M61 15 L76 30 H64 A3 3 0 0 1 61 27 Z" fill="#C4B5FD"/>
    <circle cx="34" cy="45" r="5.6" fill="#10B981"/>
    <circle cx="48" cy="45" r="5.6" fill="#3B82F6"/>
    <circle cx="62" cy="45" r="5.6" fill="#F59E0B"/>
  </g>
  <text x="98" y="51" font-family="-apple-system, BlinkMacSystemFont, 'Segoe UI', system-ui, Roboto, 'Helvetica Neue', Arial, sans-serif" font-size="31" letter-spacing="-0.4" fill="#F1F5F9"><tspan font-weight="600">llm</tspan><tspan font-weight="400">-office</tspan></text>
</svg>
```

## Using it

- **Size.** The small mark at 32 px and below, the full mark above that. Nothing smaller than 16 px.
- **Clear space.** Keep a margin of at least a quarter of the tile's side clear on every side of the mark, and a quarter of the box's height around the lockup.
- **Backgrounds.** The mark carries its own tile, so it sits on any background. Choose the lockup by the background's lightness.
- **Raster copies.** `npm run build` writes PNGs at 16, 32, 64, 80, 128 px into `dist/`. For any other size, export from the SVG that suits that size.
- **One colour.** There is no one-colour version of the mark. Where only one ink is available, set the name in type and leave the mark out.

Do not recolour the tile or the dots, reorder the dots, stretch, rotate or skew the mark, add an
outline or a second shadow, remove the fold, the tail or a dot, put letters on the sheet, crop the
tile, or redraw the wordmark in capitals.

## Changing it

The geometry lives once, as numbers, in `scripts/icons.mjs`. Change the numbers there, then run
`npm run logo` (the SVG files, the pane's header mark and this recipe) and `npm run build` (the
PNG icons). `test/logo.test.mjs` fails if any of them is left stale.

## Licence

The logo is part of llm-office and is covered by the `LICENSE` file at the root of the
repository. That licence requires every fork, re-make, re-hash and directly inspired work to
keep this logo and to thank the author it names. Read it before using the logo for anything
that is not llm-office itself.
