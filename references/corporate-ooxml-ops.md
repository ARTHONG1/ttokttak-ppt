# Corporate OOXML Operations Reference

Pass `{"ops": [...]}` JSON to `.\tools\ppt-studio.cmd apply-ops <working.pptx> --ops <ops.json>` or MCP `deck_apply_ooxml_ops`.

## Supported Operations

1. **Global or Scoped Run-Preserving Replace (`replace_text`)**
   ```json
   { "op": "replace_text", "find": "2025년", "replace": "2026년", "slide": 1, "shape_id": 4, "expected_count": 1 }
   ```
   Use null slide and shape_id for intentional deck-wide edits. Matches can span adjacent runs within one paragraph, including in tables and grouped text. Breaks and fields end a match. Each run retains its formatting and original share of characters up to the replacement length. The last matched run receives extra characters. Check emphasis and links when lengths differ. The optional expected_count rolls back the batch on mismatch. A pure replace_text batch reports actual slide and shape targets and only serializes the changed slides.

2. **Paragraph & Multi-Run Structured Text (`set_text`)**
   ```json
   {
     "op": "set_text",
     "slide": 2,
     "shape_id": 4,
     "paragraphs": [
       {
         "level": 0,
         "bullet": false,
         "space_after_pt": 6,
         "runs": [
           { "text": "핵심 성과: ", "bold": true, "color_hex": "0F766E" },
           { "text": "연간 사업수익 1,565억 원 달성 (전년 대비 +19.4%)", "bold": false, "color_hex": "1E293B" }
         ]
       }
     ]
   }
   ```
   Clones existing `a:pPr` and `a:rPr` per indent level from the target shape before applying explicit overrides.

3. **Table Row Resize & Cell Styling (`update_table`)**
   ```json
   {
     "op": "update_table",
     "slide": 2,
     "shape_id": 6,
     "rows_data": [
       ["구분", "2025 실적", "2026 목표", "증감률"],
       ["디지털 플랫폼", "482억", "590억", { "text": "+22.4%", "bold": true, "color_hex": "0F766E" }]
     ],
     "cell_updates": [
       { "row": 1, "col": 2, "text": "595억", "bold": true }
     ]
   }
   ```
   Adding/removing rows clones the template's last `<a:tr>` so cell borders, padding, alternating fills, and merged spans stay intact.

4. **Native Chart + Embedded Excel Sync (`update_chart`)**
   ```json
   {
     "op": "update_chart",
     "slide": 2,
     "shape_id": 7,
     "title": "분기별 사업수익 추이 (단위: 억 원)",
     "categories": ["1분기", "2분기", "3분기", "4분기"],
     "series": [
       { "name": "2025 실적", "values": [310, 325, 340, 336] },
       { "name": "2026 목표", "values": [355, 380, 405, 425] }
     ]
   }
   ```

5. **Slide Duplication, Deletion, Reordering (`clone_slide`, `delete_slide`, `reorder_slides`)**
   - `{ "op": "clone_slide", "slide": 2, "insert_after": 2 }` (independently clones chart XML & embedded `.xlsx` workbooks so editing the new slide's chart does not mutate the original slide)
   - `{ "op": "delete_slide", "slide": 4 }`
   - `{ "op": "reorder_slides", "order": [1, 3, 2, 4] }`

6. **Layout Overhaul Primitives (`move_resize_shape`, `delete_shape`, `add_card_shape`, `replace_image`, `set_notes`)**
   - When overhauling a cluttered bullet-wall slide into structured corporate cards:
     1. Keep the slide's header/title/footer master elements untouched.
     2. Delete or resize the cluttered legacy body textbox (`delete_shape` or `move_resize_shape`).
     3. Add clean grid cards via `add_card_shape` (`left_pt`, `top_pt`, `width_pt`, `height_pt`, `fill_hex`, `line_hex`, `corner_radius`, `paragraphs`) using colors from `inspect_deck().theme.colors`.
