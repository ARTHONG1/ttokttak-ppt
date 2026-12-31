"""Read PowerPoint's post-layout geometry in points, without editing slides."""
from __future__ import annotations

import math

try:
    from pywintypes import com_error
except ImportError:
    class com_error(Exception):
        pass

TOLERANCE_PT = 1.5
COM_FAILURES = (com_error, AttributeError, TypeError, ValueError, IndexError)


def _shape_map(shapes, result, rotated=False):
    for shape in shapes:
        try:
            tilted = rotated or abs(float(shape.Rotation)) > 0.01
            if shape.Type == 6:  # msoGroup
                _shape_map(shape.GroupItems, result, tilted)
            else:
                result[int(shape.Id)] = (shape, tilted)
        except COM_FAILURES:
            # Every missing target is reported by measure_slide below.
            continue


def read_bounds(shape, *, relative=False):
    frame = shape.TextFrame
    if frame.Orientation != 1:  # msoTextOrientationHorizontal
        return {"skipped": "vertical_or_mixed"}
    tr = frame.TextRange
    width, height = float(shape.Width), float(shape.Height)
    tw, th = float(tr.BoundWidth), float(tr.BoundHeight)
    if not all(math.isfinite(n) and n > 0 for n in (width, height, tw, th)):
        return {"skipped": "empty_bounds"}
    dx, dy = tw - width, th - height
    # Table cells and group children can use different coordinate origins.
    if not relative:
        x, y = float(tr.BoundLeft) - shape.Left, float(tr.BoundTop) - shape.Top
        dx, dy = max(-x, x + tw - width), max(-y, y + th - height)
    return {"box_pt": [round(width, 2), round(height, 2)],
            "text_pt": [round(tw, 2), round(th, 2)],
            "overflow_pt": [round(max(0, dx), 2), round(max(0, dy), 2)]}


def measure_slide(slide, info):
    shapes, records = {}, []
    _shape_map(slide.Shapes, shapes)
    for item in info["shapes"]:
        sid = item["shape_id"]
        table = item.get("table")
        targets = []
        if table:
            for r, row in enumerate(table["cells"], 1):
                for c, cell in enumerate(row, 1):
                    if not cell["is_spanned"] and cell["text"].strip():
                        targets.append((r, c))
        elif (item.get("text") or "").strip():
            targets.append(None)
        for cell in targets:
            record = {"slide": info["slide_number"], "shape_id": sid}
            if cell:
                record["cell"] = list(cell)
            try:
                shape, rotated = shapes[sid]
                if rotated:
                    record["skipped"] = "rotated"
                else:
                    target = shape.Table.Cell(*cell).Shape if cell else shape
                    record.update(read_bounds(target, relative=bool(cell or item.get("parent_group_id"))))
                    if cell and "box_pt" in record and item.get("parent_group_id") is None:
                        r, c = cell[0] - 1, cell[1] - 1
                        span = table["cells"][r][c]["span_height"]
                        declared = sum(table["row_heights_pt"][r:r + span])
                        if record["box_pt"][1] > declared + TOLERANCE_PT:
                            record["row_growth_pt"] = round(record["box_pt"][1] - declared, 2)
            except (KeyError, *COM_FAILURES):
                record["skipped"] = "com_unavailable"
            records.append(record)
    return records


def native_issues(records):
    issues = []
    rows = {}
    for item in records:
        cell = item.get("cell")
        where = f"도형 #{item['shape_id']}"
        if cell:
            where += f" 표 {cell[0]}행 {cell[1]}열"
            if "row_growth_pt" in item:
                key = (item["slide"], item["shape_id"], cell[0])
                rows[key] = max(rows.get(key, 0), item["row_growth_pt"])
        if item.get("skipped"):
            kind = "text_measurement_skipped"
            message = f"{where} 실측 불가 ({item['skipped']}). 렌더링 확인 필요."
        elif max(item["overflow_pt"]) > TOLERANCE_PT:
            kind = "native_text_overflow"
            x, y = item["overflow_pt"]
            message = f"{where} 글자 영역이 가로 {x:g}pt, 세로 {y:g}pt 벗어납니다."
        else:
            continue
        issues.append({**item, "severity": "warning", "kind": kind, "message": message})
    for (slide, sid, row), growth in rows.items():
        issues.append({"slide": slide, "shape_id": sid, "row": row, "row_growth_pt": growth,
                       "severity": "warning", "kind": "native_table_growth",
                       "message": f"표 #{sid} {row}행 높이가 저장된 값보다 {growth:g}pt 커졌습니다."})
    return issues
