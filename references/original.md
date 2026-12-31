# Original presentations

## Design the story

The current model is the writer and designer. The local engine implements the resulting design and checks the rendered file. A topic alone is enough to start. Infer reasonable audience and duration where possible and mention important assumptions in the handoff. Respect the requested tone, slide count, ratio and any visual direction.

- Start with what the audience should notice, decide or do. Write the ending first, then plan what each page must show to get there. Cut pages that add nothing. Keep detailed explanations in speaker notes when useful. Do not invent study results, endorsements, names or metrics. Identify fictional demonstrations and verify material claims.
- Consider two distinct visual approaches briefly. Choose the stronger one and carry its type hierarchy, color roles, alignment and visual motif through the deck. Use installed Korean fonts and check Korean line breaks. For projection, start around 36–54 pt titles and 20–28 pt body on the default canvas, adjusting for the words, room and typeface.
- Make the opening specific to the subject. A lesson can start with an intriguing observation, a briefing with the decision or anomaly, a portfolio with the work. Do not add generic agenda, divider or closing slides by habit.
- Create visuals that help the viewer understand the point. Use an actual comparison, sequence, original illustration, photo, map, diagram or an editable chart where appropriate. Let an important image occupy real space. Avoid a deck of repeated title-and-card grids, gratuitous stickers, or one stock icon per sentence. When only one variable changes, keep the rest of the illustration still. Change composition when the idea changes.
- Build content from the brief. Never silently borrow a previous client's data or make an external template request.

## Local creation

On Linux and macOS, replace the Windows launcher in examples with `bash tools/ppt-studio.sh`.

Write a job-specific design JSON in `work/<job>/` or generate it programmatically. For complex diagrams use a small local script to compute coordinates and named groups. The renderer has no predefined page layouts. Use the existing engine for later fine-grained editing or specialist features. Keep text and numerical data editable.

```powershell
.\tools\ppt-studio.cmd prepare --design work/<job>/design.json --name "<stem>"
.\tools\ppt-studio.cmd inspect "<returned working_path>" --out work/<job>/inspect.json
.\tools\ppt-studio.cmd audit "<returned working_path>" --note "<brief summary>"
.\tools\ppt-studio.cmd export "<returned working_path>" --name "<filename>" --content-edits
```

The equivalent MCP entry is `deck_create_original(design, output_stem)`. It returns a new pair for every draft. The empty baseline has the same number of pages as the draft. It ensures first-draft errors and warnings are visible. Do not substitute a copy of the finished draft for that baseline. Follow the returned versioned paths at every step.

## Design format

Root fields are `title`, optional `font`, `size` (default [960,540] pt), `author` and required `slides`. Each slide has an optional hex `background`, optional plain-text `notes` and ordered `items` from back to front. Every element accepts a descriptive `name` and optional `rotation`. Use six-digit RGB hex colors. Positions are absolute points in `box: [left, top, width, height]`.

| type | Fields |
|---|---|
| text | `text`, `size` in pt, optional `font`, `color`, `bold`, `spacing` (line multiple), `wrap` (default false), `align` left/center/right, `anchor` top/middle/bottom. Use explicit newlines to control line breaks. |
| image | `file` local image path. Center crop to cover. Use the source aspect ratio to show all of it. |
| rect, round, ellipse | `fill`, optional `stroke` and `weight` in pt. |
| path | Same paint fields. `commands` is an array such as [["M",0,0],["C",0,600,400,1000,1000,1000],["L",0,1000],["Z"]]. Coordinates run from 0 to 1000 within the box. Use for editable custom geometry. |
| group | `items` at absolute slide coordinates. Omit box. Group related items so users can move them as a unit. |
| table | `rows` as a rectangular array including header, optional `header_fill`, `header_color`, `fill`, `color`, `font`, `size`, `align`. |
| chart | `kind` column/bar/line, `categories` as labels, `series` as objects with `name`, numeric `values` and optional `color`, `format`. Optional `font` and `size`. Use original units and provide a source. |

## Look at the result before exporting

Inspect the PNG files listed in `overviews` and the full-size pages under `after_dir`. At thumbnail size, check whether the main idea is evident, related visuals stay consistent and the pace varies. At full size check Korean type, contrast, margins, crops, chart axes, notes and any crowded or covered words. Correct defects in the source design and render again. Verify numbers, intended reading order and editability using inspect. A clean XML report cannot judge these qualities. Only acknowledge new warnings after visually confirming intentional effects.
