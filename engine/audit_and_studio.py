from __future__ import annotations

import json
import math
import re
import time
from pathlib import Path
from typing import Any

import numpy as np
from PIL import Image

from .ooxml_engine import inspect_deck, validate_pptx
from .delivery import compare_template, file_digest
from .openxml_sdk import validate_schema
from .platform_ppt import get_live_status, render_deck_via_powerpoint
from .text_bounds import native_issues, TOLERANCE_PT


LEFTOVER_PATTERNS = [
    re.compile(r"(?<![0-9A-Za-z])000(?![0-9A-Za-z])"),
    re.compile(r"OOO|○○○|□□□"),
    re.compile(r"입력하세요|작성하세요|내용을\s*입력"),
    re.compile(r"Click to add", re.IGNORECASE),
    re.compile(r"Lorem ipsum", re.IGNORECASE),
    re.compile(r"\[제목\]|\[소제목\]|\[본문\]"),
]


def _is_cjk(ch: str) -> bool:
    code = ord(ch)
    return (
        0xAC00 <= code <= 0xD7A3
        or 0x3130 <= code <= 0x318F
        or 0x4E00 <= code <= 0x9FFF
        or 0xFF00 <= code <= 0xFFEF
    )


def _estimate_text_height_pt(shape: dict[str, Any]) -> tuple[float, float]:
    bounds = shape.get("bounds_pt", {})
    w_pt = max(12.0, float(bounds.get("width", 0.0)) - 16.0)
    h_pt = float(bounds.get("height", 0.0))
    paragraphs = shape.get("paragraphs") or []
    if not paragraphs:
        return 0.0, h_pt

    total_h = 8.0
    for p in paragraphs:
        txt = p.get("text") or ""
        style = p.get("style") or {}
        fsz = float(style.get("font_size_pt") or 14.0)
        line_h = fsz * 1.38
        if not txt.strip():
            total_h += line_h * 0.65
            continue
        for raw_line in txt.split("\n"):
            line_w = 0.0
            for ch in raw_line:
                line_w += fsz * (1.02 if _is_cjk(ch) else 0.56)
            wrapped_lines = max(1, math.ceil(line_w / max(w_pt, fsz)))
            total_h += wrapped_lines * line_h
        total_h += fsz * 0.22
    return round(total_h, 1), round(h_pt, 1)


def _rect_intersection_ratio(a: dict[str, float], b: dict[str, float]) -> float:
    ax1, ay1 = a["left"], a["top"]
    ax2, ay2 = ax1 + a["width"], ay1 + a["height"]
    bx1, by1 = b["left"], b["top"]
    bx2, by2 = bx1 + b["width"], by1 + b["height"]

    ix1, iy1 = max(ax1, bx1), max(ay1, by1)
    ix2, iy2 = min(ax2, bx2), min(ay2, by2)
    if ix2 <= ix1 or iy2 <= iy1:
        return 0.0
    inter = (ix2 - ix1) * (iy2 - iy1)
    min_area = min(max(1.0, a["width"] * a["height"]), max(1.0, b["width"] * b["height"]))
    return inter / min_area


def audit_deck_structure(deck_info: dict[str, Any], package_validation: dict[str, Any],
                         bounds: list[dict] | None = None) -> dict[str, Any]:
    issues = native_issues(bounds or [])
    measured = {(m["slide"], m["shape_id"]) for m in bounds or [] if "text_pt" in m}
    slide_w = float(deck_info["slide_size"]["width_pt"])
    slide_h = float(deck_info["slide_size"]["height_pt"])

    for err in package_validation.get("errors", []):
        issues.append({"severity": "error", "slide": 0, "kind": "ooxml_integrity", "message": err})

    fonts = deck_info.get("fonts_detected") or []
    if len(fonts) > 4:
        issues.append(
            {
                "severity": "warning",
                "slide": 0,
                "kind": "font_sprawl",
                "message": f"글꼴 종류가 {len(fonts)}개로 많습니다: {', '.join(fonts)}",
            }
        )

    for sl in deck_info.get("slides", []):
        s_num = sl["slide_number"]
        content_boxes: list[dict[str, Any]] = []

        for shp in sl.get("shapes", []):
            if shp.get("group_child_count"):
                continue
            b = shp["bounds_pt"]
            sid = shp["shape_id"]
            sname = shp["name"]

            if (
                b["left"] < -6.0
                or b["top"] < -6.0
                or (b["left"] + b["width"]) > (slide_w + 6.0)
                or (b["top"] + b["height"]) > (slide_h + 6.0)
            ):
                issues.append(
                    {
                        "severity": "warning",
                        "slide": s_num,
                        "shape_id": sid,
                        "kind": "out_of_bounds",
                        "message": f"도형 '{sname}'(#{sid})이 슬라이드 경계({slide_w}×{slide_h} pt)를 벗어났습니다.",
                    }
                )

            txt = (shp.get("text") or "").strip()
            if txt and b["height"] > 10 and (s_num, sid) not in measured:
                est_h, box_h = _estimate_text_height_pt(shp)
                if est_h > box_h * 1.22 and (est_h - box_h) > 10.0:
                    issues.append(
                        {
                            "severity": "warning",
                            "slide": s_num,
                            "shape_id": sid,
                            "kind": "text_overflow_risk",
                            "message": f"도형 '{sname}'(#{sid}) 텍스트 예상 높이({est_h} pt)가 상자 높이({box_h} pt)를 초과할 위험이 있습니다.",
                        }
                    )

            if txt:
                for pat in LEFTOVER_PATTERNS:
                    m = pat.search(txt)
                    if m:
                        issues.append(
                            {
                                "severity": "warning",
                                "slide": s_num,
                                "shape_id": sid,
                                "kind": "leftover_placeholder",
                                "message": f"도형 '{sname}'(#{sid})에 미치환 템플릿 문구('{m.group(0)}')가 남아 있습니다.",
                            }
                        )
                        break

            if "table" in shp:
                for r_i, row in enumerate(shp["table"]["cells"]):
                    for c_i, cell in enumerate(row):
                        if cell.get("is_spanned"):
                            continue
                        ctxt = (cell.get("text") or "").strip()
                        for pat in LEFTOVER_PATTERNS:
                            m = pat.search(ctxt)
                            if m:
                                issues.append(
                                    {
                                        "severity": "warning",
                                        "slide": s_num,
                                        "shape_id": sid,
                                        "kind": "leftover_placeholder",
                                        "message": f"표 '{sname}'(#{sid}) [{r_i},{c_i}] 셀에 미치환 문구('{m.group(0)}')가 남아 있습니다.",
                                    }
                                )
                                break

            has_foreground_content = bool(txt) or ("table" in shp) or ("chart" in shp)
            is_full_bg = b["width"] > slide_w * 0.85 and b["height"] > slide_h * 0.85
            if has_foreground_content and not is_full_bg and shp.get("parent_group_id") is None:
                content_boxes.append(shp)

        for i in range(len(content_boxes)):
            for j in range(i + 1, len(content_boxes)):
                s1, s2 = content_boxes[i], content_boxes[j]
                ratio = _rect_intersection_ratio(s1["bounds_pt"], s2["bounds_pt"])
                if ratio > 0.20:
                    issues.append(
                        {
                            "severity": "warning",
                            "slide": s_num,
                            "shape_id": s1["shape_id"],
                            "kind": "shape_overlap",
                            "message": f"콘텐츠 도형 '{s1['name']}'(#{s1['shape_id']})와 '{s2['name']}'(#{s2['shape_id']}) 영역이 {round(ratio * 100)}% 겹칩니다.",
                        }
                    )

    err_cnt = sum(1 for x in issues if x["severity"] == "error")
    warn_cnt = sum(1 for x in issues if x["severity"] == "warning")
    return {
        "passed": err_cnt == 0 and warn_cnt == 0,
        "error_count": err_cnt,
        "warning_count": warn_cnt,
        "issues": issues,
    }


def _generate_diff_image(before_png: Path, after_png: Path, diff_png: Path) -> float:
    img_a = Image.open(before_png).convert("RGB")
    img_b = Image.open(after_png).convert("RGB")
    if img_a.size != img_b.size:
        img_a = img_a.resize(img_b.size, Image.Resampling.LANCZOS)

    arr_a = np.asarray(img_a, dtype=np.int16)
    arr_b = np.asarray(img_b, dtype=np.int16)
    delta = np.max(np.abs(arr_a - arr_b), axis=2)
    mask = delta > 18

    changed_pct = float(np.count_nonzero(mask)) / float(mask.size) * 100.0

    # Dim unchanged areas slightly and highlight changed pixels with crisp coral-magenta tint
    base = (arr_b.astype(np.float32) * 0.42 + 16.0).clip(0, 255).astype(np.uint8)
    out = base.copy()
    highlight = arr_b.astype(np.float32) * 0.55 + np.array([255.0, 72.0, 130.0], dtype=np.float32) * 0.45
    out[mask] = highlight[mask].clip(0, 255).astype(np.uint8)

    diff_png.parent.mkdir(parents=True, exist_ok=True)
    Image.fromarray(out, mode="RGB").save(diff_png, format="PNG")
    return round(changed_pct, 2)


def validate_with_sdk(path: Path, baseline: Path | None = None) -> dict:
    result = validate_pptx(path)
    if not result["valid"]:
        return result
    sdk = validate_schema(path, baseline)
    result["openxml_sdk"] = sdk
    if not sdk["completed"]:
        result["errors"].append("Open XML SDK 검사 실패: " + sdk["failure"])
    else:
        for error in sdk["new_errors"]:
            result["errors"].append(f"Open XML SDK {error['part']} {error['xpath']} {error['description']}")
    result["valid"] = not result["errors"]
    return result


def _overviews(render: dict, directory: Path) -> list[str]:
    """Build review sheets from this render only, in presentation order."""
    paths = []
    slides = render["slides"]
    for start in range(0, len(slides), 9):
        batch = slides[start:start+9]
        cols = min(2 if len(batch) <= 6 else 3, len(batch))
        width = 600 if cols <= 2 else 440
        height = min(650, round(width * batch[0]["height_px"] / batch[0]["width_px"]))
        gap = 12
        sheet = Image.new("RGB", (cols*(width+gap)+gap, math.ceil(len(batch)/cols)*(height+gap)+gap), "#D7D9DC")
        for pos, slide in enumerate(batch):
            with Image.open(slide["png_path"]) as image:
                small = image.convert("RGB")
                small.thumbnail((width, height), Image.Resampling.LANCZOS)
                sheet.paste(small, (gap + (pos % cols)*(width+gap) + (width-small.width)//2,
                                    gap + (pos // cols)*(height+gap) + (height-small.height)//2))
        path = directory / f"overview_{start//9 + 1:02d}.png"
        sheet.save(path)
        paths.append(str(path))
    return paths


def audit_and_sync_studio(
    working_pptx: str | Path,
    workspace_root: str | Path,
    baseline_pptx: str | Path | None = None,
    width_px: int = 1600,
    re_render_baseline: bool = False,
    summary_note: str | None = None,
    structure_only: bool = False,
) -> dict[str, Any]:
    ws_root = Path(workspace_root).resolve()
    work_deck = Path(working_pptx).resolve()
    base_deck = Path(baseline_pptx).resolve() if baseline_pptx else None

    slug = re.sub(r"[^0-9A-Za-z가-힣_-]+", "_", work_deck.stem.replace(".working", ""))
    if structure_only:
        slug += "-structure"
    renders_root = ws_root / "work" / "renders" / slug
    after_dir = renders_root / "after"
    before_dir = renders_root / "before"
    diff_dir = renders_root / "diff"

    working_digest = file_digest(work_deck)
    baseline_digest = file_digest(base_deck) if base_deck else None
    pkg_val = validate_with_sdk(work_deck, base_deck)
    deck_info = inspect_deck(work_deck)
    def render(*args, **kwargs):
        if structure_only:
            return {"text_bounds": [], "mode": "structure-only", "slides": []}
        return render_deck_via_powerpoint(*args, **kwargs)

    after_render = render(work_deck, after_dir, width_px=width_px, deck_info=deck_info)
    mode = after_render.get("mode", "PowerPoint COM")
    bounds = after_render["text_bounds"]

    before_map: dict[int, Path] = {}
    if base_deck is not None:
        cache = before_dir / "source.json"
        key = {"sha256": baseline_digest, "width": width_px, "measurement_version": 1, "renderer": mode}
        try:
            cached = json.loads(cache.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            cached = {}
        base_info = inspect_deck(base_deck)
        count = base_info["slide_count"]
        before_map = {i: before_dir / f"slide_{i:02d}.png" for i in range(1, count + 1)}
        if structure_only:
            cached, before_map = {"bounds": []}, {}
        elif (re_render_baseline or cached.get("key") != key or "bounds" not in cached
                or not all(p.is_file() for p in before_map.values())):
            cache.unlink(missing_ok=True)
            rendered = render(base_deck, before_dir, width_px=width_px, deck_info=base_info)
            if rendered["slide_count"] != count or not all(p.is_file() for p in before_map.values()):
                raise ValueError("Incomplete baseline render")
            cached = {"key": key, "bounds": rendered["text_bounds"]}
            cache.write_text(json.dumps(cached), encoding="utf-8")

    if not structure_only and (after_render["slide_count"] != deck_info["slide_count"] or
            not all(Path(s["png_path"]).is_file() for s in after_render["slides"])):
        raise ValueError("Incomplete PowerPoint render")
    if file_digest(work_deck) != working_digest or (base_deck and file_digest(base_deck) != baseline_digest):
        raise ValueError("Presentation changed during rendering. Run audit again.")
    audit = audit_deck_structure(deck_info, pkg_val, bounds)
    audit["native_text"] = {
        "measured": sum("text_pt" in m for m in bounds),
        "skipped": sum("skipped" in m for m in bounds),
        "table_cells": sum("cell" in m and "text_pt" in m for m in bounds),
        "overflow_count": sum(i["kind"] == "native_text_overflow" for i in audit["issues"]),
        "grown_rows": sum(i["kind"] == "native_table_growth" for i in audit["issues"]),
        "tolerance_pt": TOLERANCE_PT,
    }
    template_diff = None
    if base_deck:
        prior = audit_deck_structure(base_info, {}, cached["bounds"])["issues"]
        audit["baseline_warning_count"] = len(prior)
        audit["new_issues"] = [item for item in audit["issues"] if item not in prior]
        template_diff = compare_template(base_deck, work_deck)
    live_state = {} if structure_only else get_live_status()

    ts = int(time.time() * 1000)

    def rel_web_url(p: Path | None) -> str | None:
        if p is None or not p.exists():
            return None
        return p.relative_to(ws_root).as_posix() + f"?v={ts}"

    slides_manifest: list[dict[str, Any]] = []
    for sl_meta in deck_info["slides"]:
        s_num = sl_meta["slide_number"]
        after_png = after_dir / f"slide_{s_num:02d}.png"
        # Compare against same slide number in baseline if available (capped to baseline count)
        before_png = before_map.get(s_num)
        diff_png = diff_dir / f"slide_{s_num:02d}.png"
        changed_pct = None
        if before_png and before_png.exists() and after_png.exists():
            changed_pct = _generate_diff_image(before_png, after_png, diff_png)

        slide_issues = [iss for iss in audit["issues"] if iss.get("slide") == s_num]
        slides_manifest.append(
            {
                "slide_number": s_num,
                "layout_name": sl_meta["layout_name"],
                "shape_count": sl_meta["shape_count"],
                "text_bounds": [m for m in bounds if m["slide"] == s_num],
                "notes": sl_meta["notes"],
                "after_url": None if structure_only else rel_web_url(after_png),
                "before_url": rel_web_url(before_png),
                "diff_url": rel_web_url(diff_png) if changed_pct is not None else None,
                "changed_pct": changed_pct,
                "issues": slide_issues,
                "shapes": sl_meta["shapes"],
            }
        )

    overviews = [] if structure_only else _overviews(after_render, renders_root)
    manifest = {
        "render_mode": mode,
        "overviews": overviews,
        "updated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "timestamp_ms": ts,
        "summary_note": mode if structure_only else (summary_note or mode),
        "deck": {
            "file_name": work_deck.name,
            "working_path": str(work_deck),
            "baseline_path": str(base_deck) if base_deck else None,
            "working_sha256": working_digest,
            "baseline_sha256": baseline_digest,
            "slide_count": deck_info["slide_count"],
            "slide_size": deck_info["slide_size"],
            "theme": deck_info["theme"],
            "fonts_detected": deck_info["fonts_detected"],
        },
        "live_powerpoint": live_state,
        "template_diff": template_diff,
        "audit": audit,
        "validation": pkg_val,
        "slides": slides_manifest,
    }

    manifest_path = ws_root / "work" / "studio-manifest.json"
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    return {
        "manifest_path": str(manifest_path),
        "render_mode": mode,
        "overviews": overviews,
        "template_diff": template_diff,
        "slide_count": deck_info["slide_count"],
        "audit": audit,
        "validation": pkg_val,
        "after_dir": str(after_dir),
    }
