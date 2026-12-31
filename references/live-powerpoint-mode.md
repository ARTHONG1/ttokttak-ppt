# Live Microsoft PowerPoint Co-Editing Mode

When working alongside the user in a visible desktop PowerPoint window:

1. **Open & Dock Beside VS Code**
   ```powershell
   .\tools\ppt-studio.cmd live-open workspace\working\deck.working.pptx --slide 1 --dock right
   ```
   `--dock right` positions PowerPoint cleanly on the right half of the monitor while keeping VS Code visible on the left.

2. **Resolve User's Live Selection ("이 도형", "지금 보고 있는 슬라이드")**
   ```powershell
   .\tools\ppt-studio.cmd live-selection
   ```
   Returns `active_slide`, `selection_type` (`slides` | `shapes` | `text`), `selected_shapes` (`shape_id`, `name`, bounds in `pt`, `has_table`, `has_chart`, `text`), and `selected_text`.

3. **Real-Time Live Mutations (`live-apply`)**
   Use `live-apply` for instant visual edits:
   - `{ "op": "goto_slide", "slide": 3 }`
   - `{ "op": "select_shape", "slide": 3, "shape_id": 5 }`
   - `{ "op": "set_text", "slide": 3, "shape_id": 5, "text": "...", "bold": true, "color_hex": "0F172A" }`
   - `{ "op": "find_replace", "find": "기존문구", "replace": "수정문구", "slide": 2 }`
   - `{ "op": "move_resize", "slide": 3, "shape_id": 5, "left_pt": 48, "top_pt": 140, "width_pt": 280, "height_pt": 180 }`
   - `{ "op": "set_fill_line", "slide": 3, "shape_id": 5, "fill_hex": "F8FAFC", "line_hex": "CBD5E1", "line_width_pt": 1.0 }`
   - `{ "op": "update_table_cell", "slide": 2, "shape_id": 6, "row": 1, "col": 2, "text": "590억", "bold": true }`
   - `{ "op": "duplicate_slide", "slide": 2 }`

4. Save and close only the prepared working copy before disk edits. Never discard unsaved user changes. Reopen the working file after editing and audit again.
