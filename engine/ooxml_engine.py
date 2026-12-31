from __future__ import annotations

import copy
import io
import json
import posixpath
import re
import shutil
import tempfile
import zipfile
from pathlib import Path
from typing import Any

import defusedxml.ElementTree as DefusedET
import openpyxl
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Pt

EMU_PER_PT = 12700
EMU_PER_INCH = 914400

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}

A_NS = "{" + NS["a"] + "}"
P_NS = "{" + NS["p"] + "}"
R_NS = "{" + NS["r"] + "}"
C_NS = "{" + NS["c"] + "}"
REL_NS = "{" + NS["rel"] + "}"
CT_NS = "{" + NS["ct"] + "}"


def emu_to_pt(val: int | None) -> float:
    if val is None:
        return 0.0
    return round(float(val) / EMU_PER_PT, 2)


def pt_to_emu(val: float | int) -> int:
    return int(round(float(val) * EMU_PER_PT))


def clean_hex(hex_str: str | None) -> str | None:
    if not hex_str:
        return None
    cleaned = hex_str.strip().lstrip("#").upper()
    return cleaned if re.fullmatch(r"[0-9A-F]{6}", cleaned) else None


def _extract_theme_summary(zf: zipfile.ZipFile) -> dict[str, Any]:
    theme_files = sorted(
        n for n in zf.namelist() if re.match(r"^ppt/theme/theme\d+\.xml$", n)
    )
    if not theme_files:
        return {"name": None, "colors": {}, "fonts": {}}

    root = etree.fromstring(zf.read(theme_files[0]))
    theme_name = root.get("name")
    colors: dict[str, str] = {}
    clr_scheme = root.find(".//a:themeElements/a:clrScheme", NS)
    if clr_scheme is not None:
        for child in clr_scheme:
            slot = etree.QName(child).localname
            srgb = child.find("a:srgbClr", NS)
            sys_clr = child.find("a:sysClr", NS)
            if srgb is not None and srgb.get("val"):
                colors[slot] = "#" + srgb.get("val").upper()
            elif sys_clr is not None and sys_clr.get("lastClr"):
                colors[slot] = "#" + sys_clr.get("lastClr").upper()

    fonts: dict[str, str | None] = {}
    font_scheme = root.find(".//a:themeElements/a:fontScheme", NS)
    if font_scheme is not None:
        for kind, prefix in (("majorFont", "major"), ("minorFont", "minor")):
            node = font_scheme.find(f"a:{kind}", NS)
            if node is not None:
                latin = node.find("a:latin", NS)
                ea = node.find("a:ea", NS)
                fonts[f"{prefix}_latin"] = latin.get("typeface") if latin is not None else None
                fonts[f"{prefix}_ea"] = ea.get("typeface") if ea is not None else None
                for script_font in node.findall("a:font", NS):
                    if script_font.get("script") == "Hang" and not fonts.get(f"{prefix}_ea"):
                        fonts[f"{prefix}_ea"] = script_font.get("typeface")

    return {"name": theme_name, "colors": colors, "fonts": fonts}


def _extract_rpr_info(rpr: etree._Element | None) -> dict[str, Any]:
    if rpr is None:
        return {}
    info: dict[str, Any] = {}
    sz = rpr.get("sz")
    if sz and sz.isdigit():
        info["font_size_pt"] = round(int(sz) / 100.0, 2)
    if rpr.get("b") in ("1", "true"):
        info["bold"] = True
    elif rpr.get("b") in ("0", "false"):
        info["bold"] = False
    if rpr.get("i") in ("1", "true"):
        info["italic"] = True
    latin = rpr.find("a:latin", NS)
    ea = rpr.find("a:ea", NS)
    if latin is not None and latin.get("typeface"):
        info["font_latin"] = latin.get("typeface")
    if ea is not None and ea.get("typeface"):
        info["font_ea"] = ea.get("typeface")
    solid = rpr.find("a:solidFill", NS)
    if solid is not None:
        srgb = solid.find("a:srgbClr", NS)
        scheme = solid.find("a:schemeClr", NS)
        if srgb is not None and srgb.get("val"):
            info["color_hex"] = "#" + srgb.get("val").upper()
        elif scheme is not None and scheme.get("val"):
            info["scheme_color"] = scheme.get("val")
    return info


def _extract_fill_hex(el: etree._Element) -> dict[str, str | None]:
    result: dict[str, str | None] = {"fill_hex": None, "fill_scheme": None}
    sp_pr = el.find("p:spPr", NS)
    if sp_pr is None:
        return result
    if sp_pr.find("a:noFill", NS) is not None:
        result["fill_hex"] = "none"
        return result
    solid = sp_pr.find("a:solidFill", NS)
    if solid is not None:
        srgb = solid.find("a:srgbClr", NS)
        scheme = solid.find("a:schemeClr", NS)
        if srgb is not None and srgb.get("val"):
            result["fill_hex"] = "#" + srgb.get("val").upper()
        elif scheme is not None and scheme.get("val"):
            result["fill_scheme"] = scheme.get("val")
    return result


def _inspect_shape(
    shape: Any,
    slide_w_emu: int,
    slide_h_emu: int,
    parent_group_id: int | None = None,
) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    left_emu = int(shape.left or 0)
    top_emu = int(shape.top or 0)
    width_emu = int(shape.width or 0)
    height_emu = int(shape.height or 0)

    is_ph = bool(shape.is_placeholder)
    ph_type = None
    ph_idx = None
    if is_ph:
        try:
            ph_type = str(shape.placeholder_format.type).split(".")[-1].split(" ")[0]
            ph_idx = int(shape.placeholder_format.idx)
        except Exception:
            pass

    entry: dict[str, Any] = {
        "shape_id": int(shape.shape_id),
        "name": shape.name,
        "shape_type": str(shape.shape_type).split(".")[-1].split(" ")[0],
        "parent_group_id": parent_group_id,
        "is_placeholder": is_ph,
        "placeholder_type": ph_type,
        "placeholder_idx": ph_idx,
        "bounds_pt": {
            "left": emu_to_pt(left_emu),
            "top": emu_to_pt(top_emu),
            "width": emu_to_pt(width_emu),
            "height": emu_to_pt(height_emu),
        },
        "bounds_pct": {
            "left": round(left_emu / slide_w_emu * 100.0, 3) if slide_w_emu else 0.0,
            "top": round(top_emu / slide_h_emu * 100.0, 3) if slide_h_emu else 0.0,
            "width": round(width_emu / slide_w_emu * 100.0, 3) if slide_w_emu else 0.0,
            "height": round(height_emu / slide_h_emu * 100.0, 3) if slide_h_emu else 0.0,
        },
        **_extract_fill_hex(shape._element),
    }

    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        entry["group_child_count"] = len(shape.shapes)
        items.append(entry)
        for child in shape.shapes:
            items.extend(_inspect_shape(child, slide_w_emu, slide_h_emu, parent_group_id=int(shape.shape_id)))
        return items

    if getattr(shape, "has_text_frame", False):
        tf = shape.text_frame
        paragraphs_info = []
        for p in tf.paragraphs:
            p_el = p._p
            ppr = p_el.find("a:pPr", NS)
            align = ppr.get("algn") if ppr is not None else None
            runs_info = []
            for r in p.runs:
                r_info = {"text": r.text, **_extract_rpr_info(r._r.find("a:rPr", NS))}
                runs_info.append(r_info)
            def_rpr = _extract_rpr_info(ppr.find("a:defRPr", NS)) if ppr is not None else {}
            first_style = runs_info[0] if runs_info else def_rpr
            paragraphs_info.append(
                {
                    "text": p.text,
                    "level": int(p.level or 0),
                    "align": align,
                    "style": {k: v for k, v in first_style.items() if k != "text"},
                    "runs": runs_info,
                }
            )
        entry["text"] = tf.text
        entry["paragraphs"] = paragraphs_info

    if getattr(shape, "has_table", False):
        tbl = shape.table
        rows_count = len(tbl.rows)
        cols_count = len(tbl.columns)
        matrix: list[list[dict[str, Any]]] = []
        for r_idx in range(rows_count):
            row_cells = []
            for c_idx in range(cols_count):
                cell = tbl.cell(r_idx, c_idx)
                tc = cell._tc
                first_rpr = tc.find(".//a:r/a:rPr", NS)
                row_cells.append(
                    {
                        "text": cell.text,
                        "is_merge_origin": bool(cell.is_merge_origin),
                        "is_spanned": bool(cell.is_spanned),
                        "span_height": int(cell.span_height),
                        "span_width": int(cell.span_width),
                        "style": _extract_rpr_info(first_rpr),
                    }
                )
            matrix.append(row_cells)
        entry["table"] = {
            "rows": rows_count,
            "cols": cols_count,
            "col_widths_pt": [emu_to_pt(c.width) for c in tbl.columns],
            "row_heights_pt": [emu_to_pt(r.height) for r in tbl.rows],
            "cells": matrix,
        }

    if getattr(shape, "has_chart", False):
        chart = shape.chart
        chart_part = chart.part
        workbook_part = None
        try:
            if chart_part.chart_workbook and chart_part.chart_workbook.xlsx_part:
                workbook_part = str(chart_part.chart_workbook.xlsx_part.partname)
        except Exception:
            pass
        categories: list[str] = []
        try:
            if chart.plots and chart.plots[0].categories:
                categories = [str(c) for c in chart.plots[0].categories]
        except Exception:
            pass
        series_list = []
        for s in chart.series:
            vals = []
            try:
                vals = [float(v) if v is not None else None for v in s.values]
            except Exception:
                pass
            series_list.append({"name": str(s.name), "values": vals})
        chart_title = None
        try:
            if chart.has_title:
                chart_title = chart.chart_title.text_frame.text
        except Exception:
            pass
        entry["chart"] = {
            "chart_type": str(chart.chart_type).split(".")[-1].split(" ")[0],
            "title": chart_title,
            "categories": categories,
            "series": series_list,
            "chart_part": str(chart_part.partname),
            "workbook_part": workbook_part,
        }

    items.append(entry)
    return items


def inspect_deck(pptx_path: str | Path) -> dict[str, Any]:
    path = Path(pptx_path).resolve()
    if not path.exists():
        raise FileNotFoundError(f"PPTX file not found: {path}")

    with zipfile.ZipFile(path, "r") as zf:
        theme = _extract_theme_summary(zf)

    prs = Presentation(str(path))
    w_emu = int(prs.slide_width or 12192000)
    h_emu = int(prs.slide_height or 6858000)

    masters = []
    for m_idx, master in enumerate(prs.slide_masters, start=1):
        layouts = []
        for l_idx, layout in enumerate(master.slide_layouts):
            phs = []
            for ph in layout.placeholders:
                try:
                    phs.append(
                        {
                            "idx": int(ph.placeholder_format.idx),
                            "type": str(ph.placeholder_format.type).split(".")[-1].split(" ")[0],
                            "name": ph.name,
                        }
                    )
                except Exception:
                    pass
            layouts.append({"layout_index": l_idx, "name": layout.name, "placeholders": phs})
        masters.append({"master_index": m_idx, "layout_count": len(layouts), "layouts": layouts})

    slides_info = []
    fonts_used: set[str] = set()
    for tf_font in theme.get("fonts", {}).values():
        if tf_font:
            fonts_used.add(tf_font)

    for s_idx, slide in enumerate(prs.slides, start=1):
        shapes_flat: list[dict[str, Any]] = []
        for shp in slide.shapes:
            shapes_flat.extend(_inspect_shape(shp, w_emu, h_emu))
        for item in shapes_flat:
            for p in item.get("paragraphs", []):
                for r in p.get("runs", []):
                    if r.get("font_latin"):
                        fonts_used.add(r["font_latin"])
                    if r.get("font_ea"):
                        fonts_used.add(r["font_ea"])
        notes_text = ""
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes_text = slide.notes_slide.notes_text_frame.text
        except Exception:
            pass

        slides_info.append(
            {
                "slide_number": s_idx,
                "slide_id": int(slide.slide_id),
                "layout_name": slide.slide_layout.name if slide.slide_layout else None,
                "shape_count": len(shapes_flat),
                "notes": notes_text,
                "shapes": shapes_flat,
            }
        )

    return {
        "file_path": str(path),
        "file_name": path.name,
        "slide_size": {
            "width_emu": w_emu,
            "height_emu": h_emu,
            "width_pt": emu_to_pt(w_emu),
            "height_pt": emu_to_pt(h_emu),
            "width_in": round(w_emu / EMU_PER_INCH, 3),
            "height_in": round(h_emu / EMU_PER_INCH, 3),
        },
        "slide_count": len(slides_info),
        "theme": theme,
        "fonts_detected": sorted(f for f in fonts_used if not f.startswith("+")),
        "masters": masters,
        "slides": slides_info,
    }


def create_working_copy(
    src_path: str | Path,
    working_dir: str | Path,
    stem_override: str | None = None,
) -> dict[str, str]:
    src = Path(src_path).resolve()
    if not src.is_file():
        raise FileNotFoundError(f"Source PPTX not found: {src}")
    if src.suffix.lower() not in {".pptx", ".potx"}:
        raise ValueError("prepare expects a .pptx or .potx template")
    wdir = Path(working_dir).resolve()
    wdir.mkdir(parents=True, exist_ok=True)
    base = stem_override or src.stem
    if Path(base).name != base or base in (".", "..") or ":" in base:
        raise ValueError("Use a file stem without a path")
    version = 1
    while True:
        stem = base if version == 1 else f"{base}_v{version}"
        baseline_path = wdir / f"{stem}.baseline.pptx"
        working_path = wdir / f"{stem}.working.pptx"
        if not baseline_path.exists() and not working_path.exists():
            break
        version += 1
    with tempfile.TemporaryDirectory(dir=wdir) as stage:
        staged = Path(stage) / "prepared.pptx"
        if src.suffix.lower() == ".potx":
            with zipfile.ZipFile(src) as original, zipfile.ZipFile(staged, "w") as converted:
                types = etree.fromstring(original.read("[Content_Types].xml"))
                main = types.find("ct:Override[@PartName='/ppt/presentation.xml']", NS)
                prefix = "application/vnd.openxmlformats-officedocument.presentationml."
                if main is None or main.get("ContentType") != prefix + "template.main+xml":
                    raise ValueError("Invalid POTX presentation content type")
                main.set("ContentType", prefix + "presentation.main+xml")
                for part in original.infolist():
                    data = (etree.tostring(types, encoding="UTF-8", xml_declaration=True)
                            if part.filename == "[Content_Types].xml" else original.read(part))
                    converted.writestr(part, data)
        else:
            shutil.copyfile(src, staged)
        staged_work = Path(stage) / "working.pptx"
        shutil.copyfile(staged, staged_work)
        baseline_path.hardlink_to(staged)
        try:
            working_path.hardlink_to(staged_work)
        except OSError:
            baseline_path.unlink()
            raise
    return {
        "source_path": str(src),
        "baseline_path": str(baseline_path),
        "working_path": str(working_path),
    }


def _resolve_rel_target(base_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    base_dir = posixpath.dirname(base_part)
    return posixpath.normpath(posixpath.join(base_dir, target))


def _make_rel_target(from_part: str, to_part: str) -> str:
    from_dir = posixpath.dirname(from_part)
    return posixpath.relpath(to_part, from_dir)


def _next_numbered_part(existing: set[str], pattern: str, prefix: str, suffix: str) -> str:
    max_num = 0
    rx = re.compile(pattern)
    for name in existing:
        m = rx.match(name)
        if m:
            max_num = max(max_num, int(m.group(1)))
    return f"{prefix}{max_num + 1}{suffix}"


def _next_rid(rels_root: etree._Element) -> str:
    used = {
        int(m.group(1))
        for rel in rels_root.findall("rel:Relationship", NS)
        if (rid := rel.get("Id")) and (m := re.match(r"^rId(\d+)$", rid))
    }
    nxt = 1
    while nxt in used:
        nxt += 1
    return f"rId{nxt}"


def _ensure_content_type_override(ct_root: etree._Element, part_name: str, content_type: str) -> None:
    part_uri = "/" + part_name.lstrip("/")
    for ov in ct_root.findall("ct:Override", NS):
        if ov.get("PartName") == part_uri:
            ov.set("ContentType", content_type)
            return
    ov = etree.SubElement(ct_root, CT_NS + "Override")
    ov.set("PartName", part_uri)
    ov.set("ContentType", content_type)


def clone_slide_ooxml(
    pptx_path: str | Path,
    source_slide_number: int,
    insert_after: int | None = None,
    output_path: str | Path | None = None,
) -> dict[str, Any]:
    src = Path(pptx_path).resolve()
    dst = Path(output_path).resolve() if output_path else src

    with zipfile.ZipFile(src, "r") as zf:
        files: dict[str, bytes] = {name: zf.read(name) for name in zf.namelist()}

    pres_xml = etree.fromstring(files["ppt/presentation.xml"])
    pres_rels = etree.fromstring(files["ppt/_rels/presentation.xml.rels"])
    ct_xml = etree.fromstring(files["[Content_Types].xml"])

    sld_id_lst = pres_xml.find("p:sldIdLst", NS)
    if sld_id_lst is None:
        raise ValueError("Presentation has no p:sldIdLst")

    sld_ids = sld_id_lst.findall("p:sldId", NS)
    if source_slide_number < 1 or source_slide_number > len(sld_ids):
        raise ValueError(f"source_slide_number {source_slide_number} out of range 1..{len(sld_ids)}")

    src_sld_el = sld_ids[source_slide_number - 1]
    src_rid = src_sld_el.get(R_NS + "id")
    rid_to_target = {
        rel.get("Id"): _resolve_rel_target("ppt/presentation.xml", rel.get("Target", ""))
        for rel in pres_rels.findall("rel:Relationship", NS)
    }
    src_slide_part = rid_to_target[src_rid]
    src_slide_rels_part = posixpath.join(
        posixpath.dirname(src_slide_part), "_rels", posixpath.basename(src_slide_part) + ".rels"
    )

    existing_names = set(files.keys())
    new_slide_part = _next_numbered_part(
        existing_names, r"^ppt/slides/slide(\d+)\.xml$", "ppt/slides/slide", ".xml"
    )
    existing_names.add(new_slide_part)
    new_slide_rels_part = posixpath.join(
        "ppt/slides/_rels", posixpath.basename(new_slide_part) + ".rels"
    )

    new_slide_xml = etree.fromstring(files[src_slide_part])
    if src_slide_rels_part in files:
        new_slide_rels = etree.fromstring(files[src_slide_rels_part])
    else:
        new_slide_rels = etree.Element(REL_NS + "Relationships")

    for rel in list(new_slide_rels.findall("rel:Relationship", NS)):
        rel_type = rel.get("Type", "")
        if rel.get("TargetMode") == "External":
            continue
        resolved = _resolve_rel_target(src_slide_part, rel.get("Target", ""))
        if rel_type.endswith("/notesSlide"):
            new_slide_rels.remove(rel)
            continue
        if rel_type.endswith("/chart") and resolved in files:
            new_chart_part = _next_numbered_part(
                existing_names, r"^ppt/charts/chart(\d+)\.xml$", "ppt/charts/chart", ".xml"
            )
            existing_names.add(new_chart_part)
            chart_bytes = files[resolved]
            src_chart_rels_part = posixpath.join(
                posixpath.dirname(resolved), "_rels", posixpath.basename(resolved) + ".rels"
            )
            if src_chart_rels_part in files:
                chart_rels = etree.fromstring(files[src_chart_rels_part])
                for crel in list(chart_rels.findall("rel:Relationship", NS)):
                    if crel.get("TargetMode") == "External":
                        continue
                    c_target = _resolve_rel_target(resolved, crel.get("Target", ""))
                    if c_target.endswith(".xlsx") and c_target in files:
                        new_xlsx = _next_numbered_part(
                            existing_names,
                            r"^ppt/embeddings/Microsoft_Excel_Worksheet(\d+)\.xlsx$",
                            "ppt/embeddings/Microsoft_Excel_Worksheet",
                            ".xlsx",
                        )
                        existing_names.add(new_xlsx)
                        files[new_xlsx] = files[c_target]
                        crel.set("Target", _make_rel_target(new_chart_part, new_xlsx))
                    else:
                        crel.set("Target", _make_rel_target(new_chart_part, c_target))
                new_chart_rels_part = posixpath.join(
                    "ppt/charts/_rels", posixpath.basename(new_chart_part) + ".rels"
                )
                files[new_chart_rels_part] = etree.tostring(
                    chart_rels, xml_declaration=True, encoding="UTF-8", standalone=True
                )
            files[new_chart_part] = chart_bytes
            _ensure_content_type_override(
                ct_xml,
                new_chart_part,
                "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
            )
            rel.set("Target", _make_rel_target(new_slide_part, new_chart_part))
        else:
            rel.set("Target", _make_rel_target(new_slide_part, resolved))

    files[new_slide_part] = etree.tostring(
        new_slide_xml, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    files[new_slide_rels_part] = etree.tostring(
        new_slide_rels, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    _ensure_content_type_override(
        ct_xml,
        new_slide_part,
        "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
    )

    new_pres_rid = _next_rid(pres_rels)
    rel_el = etree.SubElement(pres_rels, REL_NS + "Relationship")
    rel_el.set("Id", new_pres_rid)
    rel_el.set(
        "Type",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
    )
    rel_el.set("Target", _make_rel_target("ppt/presentation.xml", new_slide_part))

    used_sld_ids = {int(el.get("id", "256")) for el in sld_ids}
    next_sld_id = max(used_sld_ids | {255}) + 1
    new_sld_el = etree.Element(P_NS + "sldId")
    new_sld_el.set("id", str(next_sld_id))
    new_sld_el.set(R_NS + "id", new_pres_rid)

    target_pos = source_slide_number if insert_after is None else max(0, min(len(sld_ids), insert_after))
    sld_id_lst.insert(target_pos, new_sld_el)

    files["ppt/presentation.xml"] = etree.tostring(
        pres_xml, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    files["ppt/_rels/presentation.xml.rels"] = etree.tostring(
        pres_rels, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    files["[Content_Types].xml"] = etree.tostring(
        ct_xml, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    _write_zip_atomic(dst, files)
    return {
        "cloned_from": source_slide_number,
        "inserted_at": target_pos + 1,
        "new_slide_part": new_slide_part,
        "total_slides": len(sld_ids) + 1,
    }


def delete_slide_ooxml(
    pptx_path: str | Path,
    slide_number: int,
    output_path: str | Path | None = None,
) -> dict[str, Any]:
    src = Path(pptx_path).resolve()
    dst = Path(output_path).resolve() if output_path else src

    with zipfile.ZipFile(src, "r") as zf:
        files: dict[str, bytes] = {name: zf.read(name) for name in zf.namelist()}

    pres_xml = etree.fromstring(files["ppt/presentation.xml"])
    pres_rels = etree.fromstring(files["ppt/_rels/presentation.xml.rels"])
    ct_xml = etree.fromstring(files["[Content_Types].xml"])

    sld_id_lst = pres_xml.find("p:sldIdLst", NS)
    sld_ids = sld_id_lst.findall("p:sldId", NS) if sld_id_lst is not None else []
    if len(sld_ids) <= 1:
        raise ValueError("Cannot delete the last remaining slide in the presentation")
    if slide_number < 1 or slide_number > len(sld_ids):
        raise ValueError(f"slide_number {slide_number} out of range 1..{len(sld_ids)}")

    target_el = sld_ids[slide_number - 1]
    rid = target_el.get(R_NS + "id")
    sld_id_lst.remove(target_el)

    removed_part = None
    for rel in list(pres_rels.findall("rel:Relationship", NS)):
        if rel.get("Id") == rid:
            removed_part = _resolve_rel_target("ppt/presentation.xml", rel.get("Target", ""))
            pres_rels.remove(rel)
            break

    if removed_part:
        files.pop(removed_part, None)
        rels_part = posixpath.join(
            posixpath.dirname(removed_part), "_rels", posixpath.basename(removed_part) + ".rels"
        )
        files.pop(rels_part, None)
        for ov in list(ct_xml.findall("ct:Override", NS)):
            if ov.get("PartName") == "/" + removed_part:
                ct_xml.remove(ov)

    files["ppt/presentation.xml"] = etree.tostring(
        pres_xml, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    files["ppt/_rels/presentation.xml.rels"] = etree.tostring(
        pres_rels, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    files["[Content_Types].xml"] = etree.tostring(
        ct_xml, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    _write_zip_atomic(dst, files)
    return {"deleted_slide": slide_number, "remaining_slides": len(sld_ids) - 1}


def reorder_slides_ooxml(
    pptx_path: str | Path,
    new_order: list[int],
    output_path: str | Path | None = None,
) -> dict[str, Any]:
    src = Path(pptx_path).resolve()
    dst = Path(output_path).resolve() if output_path else src

    with zipfile.ZipFile(src, "r") as zf:
        files: dict[str, bytes] = {name: zf.read(name) for name in zf.namelist()}

    pres_xml = etree.fromstring(files["ppt/presentation.xml"])
    sld_id_lst = pres_xml.find("p:sldIdLst", NS)
    sld_ids = sld_id_lst.findall("p:sldId", NS) if sld_id_lst is not None else []
    expected = sorted(range(1, len(sld_ids) + 1))
    if sorted(new_order) != expected:
        raise ValueError(f"new_order must be a permutation of 1..{len(sld_ids)}, got {new_order}")

    reordered = [sld_ids[idx - 1] for idx in new_order]
    for el in list(sld_ids):
        sld_id_lst.remove(el)
    for el in reordered:
        sld_id_lst.append(el)

    files["ppt/presentation.xml"] = etree.tostring(
        pres_xml, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    _write_zip_atomic(dst, files)
    return {"new_order": new_order, "slide_count": len(reordered)}


def _write_zip_atomic(dst: Path, files: dict[str, bytes]) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = dst.with_suffix(dst.suffix + ".tmp")
    with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in files.items():
            zout.writestr(name, data)
    tmp_path.replace(dst)


def _iter_shapes_recursive(shapes: Any):
    for shp in shapes:
        yield shp
        if shp.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes_recursive(shp.shapes)


def _find_target_shape(
    slide: Any,
    shape_id: int | None = None,
    shape_name: str | None = None,
    placeholder_idx: int | None = None,
) -> Any:
    for shp in _iter_shapes_recursive(slide.shapes):
        if shape_id is not None and int(shp.shape_id) == int(shape_id):
            return shp
        if shape_name is not None and shp.name == shape_name:
            return shp
        if placeholder_idx is not None and shp.is_placeholder:
            try:
                if int(shp.placeholder_format.idx) == int(placeholder_idx):
                    return shp
            except Exception:
                pass
    raise KeyError(
        f"Shape not found on slide (shape_id={shape_id}, shape_name={shape_name}, placeholder_idx={placeholder_idx})"
    )


def _apply_rpr_overrides(rpr: etree._Element, spec: dict[str, Any]) -> None:
    if "font_size_pt" in spec and spec["font_size_pt"] is not None:
        rpr.set("sz", str(int(round(float(spec["font_size_pt"]) * 100))))
    if "bold" in spec and spec["bold"] is not None:
        rpr.set("b", "1" if spec["bold"] else "0")
    if "italic" in spec and spec["italic"] is not None:
        rpr.set("i", "1" if spec["italic"] else "0")

    font_name = spec.get("font_name")
    font_ea = spec.get("font_ea") or font_name
    font_latin = spec.get("font_latin") or font_name
    if font_latin:
        latin = rpr.find("a:latin", NS)
        if latin is None:
            latin = etree.SubElement(rpr, A_NS + "latin")
        latin.set("typeface", font_latin)
    if font_ea:
        ea = rpr.find("a:ea", NS)
        if ea is None:
            ea = etree.SubElement(rpr, A_NS + "ea")
        ea.set("typeface", font_ea)

    hex_val = clean_hex(spec.get("color_hex"))
    scheme_val = spec.get("scheme_color")
    if hex_val or scheme_val:
        for tag in ("noFill", "solidFill", "gradFill", "pattFill"):
            old = rpr.find(f"a:{tag}", NS)
            if old is not None:
                rpr.remove(old)
        solid = etree.Element(A_NS + "solidFill")
        if hex_val:
            clr = etree.SubElement(solid, A_NS + "srgbClr")
            clr.set("val", hex_val)
        elif scheme_val:
            clr = etree.SubElement(solid, A_NS + "schemeClr")
            clr.set("val", scheme_val)
        insert_idx = 0
        for idx, child in enumerate(rpr):
            local = etree.QName(child).localname
            if local in ("ln",):
                insert_idx = idx + 1
        rpr.insert(insert_idx, solid)


def _replace_in_paragraph_xml(p_el: etree._Element, find_str: str, replace_str: str) -> int:
    """Replace within contiguous runs. Breaks and dynamic fields are hard boundaries."""
    if not find_str:
        raise ValueError("replace_text requires a nonempty find string")
    count = 0
    spans = []
    offset = 0
    for child in [*p_el, None]:
        if child is not None and child.tag == A_NS + "r":
            node = child.find(A_NS + "t")
            if node is not None and node.text:
                end = offset + len(node.text)
                spans.append((offset, end, node))
                offset = end
            continue
        if not spans:
            continue
        joined = "".join(node.text for _, _, node in spans)
        # Work backwards so original offsets remain valid. Preserve run lengths
        # until the final participating run, which absorbs any extra characters.
        for match in reversed(list(re.finditer(re.escape(find_str), joined))):
            start, stop = match.span()
            for left, right, node in spans:
                if left >= stop:
                    break
                if right <= start:
                    continue
                a, b = max(start, left), min(stop, right)
                part = replace_str[a-start : b-start if b < stop else None]
                node.text = node.text[:a-left] + part + node.text[b-left:]
            count += 1
        spans.clear()
        offset = 0
    return count


def _set_txbody_paragraphs(tx_body: etree._Element, paragraphs_spec: list[dict[str, Any] | str]) -> None:
    existing_ps = tx_body.findall("a:p", NS)
    ppr_by_level: dict[int, etree._Element] = {}
    rpr_by_level: dict[int, etree._Element] = {}
    fallback_ppr: etree._Element | None = None
    fallback_rpr: etree._Element | None = None

    for p_el in existing_ps:
        ppr = p_el.find("a:pPr", NS)
        lvl = int(ppr.get("lvl", "0")) if ppr is not None and ppr.get("lvl") else 0
        if ppr is not None and lvl not in ppr_by_level:
            ppr_by_level[lvl] = copy.deepcopy(ppr)
            if fallback_ppr is None:
                fallback_ppr = copy.deepcopy(ppr)
        r_el = p_el.find("a:r/a:rPr", NS)
        if r_el is None:
            r_el = p_el.find("a:endParaRPr", NS)
        if r_el is not None and lvl not in rpr_by_level:
            rpr_by_level[lvl] = copy.deepcopy(r_el)
            rpr_by_level[lvl].tag = A_NS + "rPr"
            if fallback_rpr is None:
                fallback_rpr = copy.deepcopy(rpr_by_level[lvl])

    for p_el in existing_ps:
        tx_body.remove(p_el)

    for item in paragraphs_spec:
        if isinstance(item, str):
            spec: dict[str, Any] = {"text": item}
        else:
            spec = dict(item)

        lvl = int(spec.get("level", 0))
        new_p = etree.SubElement(tx_body, A_NS + "p")

        proto_ppr = ppr_by_level[lvl] if lvl in ppr_by_level else fallback_ppr
        if proto_ppr is not None:
            ppr = copy.deepcopy(proto_ppr)
            new_p.append(ppr)
        else:
            ppr = etree.SubElement(new_p, A_NS + "pPr")

        if lvl > 0 or ppr.get("lvl") is not None:
            ppr.set("lvl", str(lvl))

        align_key = str(spec.get("align", "")).lower()
        if align_key in ("left", "l"):
            ppr.set("algn", "l")
        elif align_key in ("center", "ctr", "c"):
            ppr.set("algn", "ctr")
        elif align_key in ("right", "r"):
            ppr.set("algn", "r")
        elif align_key in ("justify", "just"):
            ppr.set("algn", "just")

        if "bullet" in spec:
            for btag in ("buNone", "buChar", "buAutoNum", "buBlip"):
                old_b = ppr.find(f"a:{btag}", NS)
                if old_b is not None:
                    ppr.remove(old_b)
            if spec["bullet"] is False or spec["bullet"] is None:
                etree.SubElement(ppr, A_NS + "buNone")
            elif isinstance(spec["bullet"], str):
                bu = etree.SubElement(ppr, A_NS + "buChar")
                bu.set("char", spec["bullet"])
            elif spec["bullet"] is True:
                bu = etree.SubElement(ppr, A_NS + "buChar")
                bu.set("char", "•")

        if "space_after_pt" in spec and spec["space_after_pt"] is not None:
            old_sa = ppr.find("a:spcAft", NS)
            if old_sa is not None:
                ppr.remove(old_sa)
            spc_aft = etree.SubElement(ppr, A_NS + "spcAft")
            pts = etree.SubElement(spc_aft, A_NS + "spcPts")
            pts.set("val", str(int(round(float(spec["space_after_pt"]) * 100))))

        proto_rpr = rpr_by_level[lvl] if lvl in rpr_by_level else fallback_rpr
        runs_spec = spec.get("runs")
        if not runs_spec:
            runs_spec = [{"text": str(spec.get("text", "")), **{k: v for k, v in spec.items() if k != "text"}}]

        for r_spec in runs_spec:
            run_el = etree.SubElement(new_p, A_NS + "r")
            rpr = copy.deepcopy(proto_rpr) if proto_rpr is not None else etree.Element(A_NS + "rPr", lang="ko-KR", dirty="0")
            _apply_rpr_overrides(rpr, r_spec)
            run_el.append(rpr)
            t_el = etree.SubElement(run_el, A_NS + "t")
            t_el.text = str(r_spec.get("text", ""))


def _set_cell_text_preserving_style(tc_el: etree._Element, text: str, overrides: dict[str, Any] | None = None) -> None:
    tx_body = tc_el.find("a:txBody", NS)
    if tx_body is None:
        return
    lines = str(text).split("\n")
    para_specs = []
    for line in lines:
        item: dict[str, Any] = {"text": line}
        if overrides:
            item.update(overrides)
        para_specs.append(item)
    _set_txbody_paragraphs(tx_body, para_specs)


def _sync_table_rows_and_cells(shape: Any, op: dict[str, Any]) -> dict[str, Any]:
    if not getattr(shape, "has_table", False):
        raise ValueError(f"Shape {shape.shape_id} ({shape.name}) is not a table")

    tbl = shape.table
    tbl_el = tbl._tbl
    rows_data: list[list[Any]] | None = op.get("rows_data")

    if rows_data is not None:
        target_rows = len(rows_data)
        tr_list = tbl_el.findall("a:tr", NS)
        orig_total_h = sum(int(tr.get("h") or 381000) for tr in tr_list) or (target_rows * 381000)
        orig_row_cnt = len(tr_list)
        if target_rows < 1:
            raise ValueError("rows_data must contain at least 1 row")
        while len(tr_list) < target_rows:
            template_tr = copy.deepcopy(tr_list[-1])
            tbl_el.append(template_tr)
            tr_list = tbl_el.findall("a:tr", NS)
        while len(tr_list) > target_rows:
            tbl_el.remove(tr_list[-1])
            tr_list = tbl_el.findall("a:tr", NS)
        if target_rows != orig_row_cnt and target_rows > 0:
            header_h = int(tr_list[0].get("h") or (orig_total_h // max(1, orig_row_cnt)))
            if target_rows > 1 and orig_total_h > header_h:
                body_h = max(228600, (orig_total_h - header_h) // (target_rows - 1))
                for tr_el in tr_list[1:]:
                    tr_el.set("h", str(body_h))

        for r_idx, row_vals in enumerate(rows_data):
            tr_el = tr_list[r_idx]
            tc_list = tr_el.findall("a:tc", NS)
            for c_idx, cell_val in enumerate(row_vals):
                if c_idx >= len(tc_list):
                    break
                tc_el = tc_list[c_idx]
                if tc_el.get("hMerge") in ("1", "true") or tc_el.get("vMerge") in ("1", "true"):
                    continue
                if isinstance(cell_val, dict):
                    _set_cell_text_preserving_style(
                        tc_el,
                        str(cell_val.get("text", "")),
                        {k: v for k, v in cell_val.items() if k != "text"},
                    )
                else:
                    _set_cell_text_preserving_style(tc_el, str(cell_val))

    cell_updates: list[dict[str, Any]] = op.get("cell_updates") or []
    tr_list = tbl_el.findall("a:tr", NS)
    for cu in cell_updates:
        r_idx = int(cu["row"])
        c_idx = int(cu["col"])
        tc_el = tr_list[r_idx].findall("a:tc", NS)[c_idx]
        _set_cell_text_preserving_style(
            tc_el,
            str(cu.get("text", "")),
            {k: v for k, v in cu.items() if k not in ("row", "col", "text")},
        )

    return {"rows": len(tbl_el.findall("a:tr", NS)), "updated_cells": len(cell_updates)}


def _col_letter(col_idx_1based: int) -> str:
    res = ""
    n = col_idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _update_chart_xml_and_workbook(shape: Any, op: dict[str, Any]) -> dict[str, Any]:
    if not getattr(shape, "has_chart", False):
        raise ValueError(f"Shape {shape.shape_id} ({shape.name}) is not a chart")

    categories: list[str] = [str(c) for c in op["categories"]]
    series_input: list[dict[str, Any]] = op["series"]

    chart_part = shape.chart.part
    chart_el = chart_part._element

    xlsx_updated = False
    try:
        xlsx_part = chart_part.chart_workbook.xlsx_part
        if xlsx_part is not None:
            wb = openpyxl.load_workbook(io.BytesIO(xlsx_part.blob))
            ws = wb.active
            for row in ws.iter_rows(
                min_row=1,
                max_row=max(ws.max_row, len(categories) + 5),
                min_col=1,
                max_col=max(ws.max_column, len(series_input) + 3),
            ):
                for cell in row:
                    cell.value = None
            ws.cell(1, 1, "")
            for s_idx, s_spec in enumerate(series_input, start=2):
                ws.cell(1, s_idx, str(s_spec["name"]))
            for c_idx, cat_name in enumerate(categories, start=2):
                ws.cell(c_idx, 1, cat_name)
                for s_idx, s_spec in enumerate(series_input, start=2):
                    val = s_spec["values"][c_idx - 2] if (c_idx - 2) < len(s_spec["values"]) else 0
                    ws.cell(c_idx, s_idx, float(val) if val is not None else None)
            buf = io.BytesIO()
            wb.save(buf)
            xlsx_part.blob = buf.getvalue()
            xlsx_updated = True
    except Exception:
        pass

    ser_container = None
    existing_sers = chart_el.findall(".//c:plotArea/*/c:ser", NS)
    if existing_sers:
        ser_container = existing_sers[0].getparent()

    last_row = len(categories) + 1
    if ser_container is not None:
        while len(existing_sers) < len(series_input):
            cloned = copy.deepcopy(existing_sers[-1])
            ser_container.append(cloned)
            existing_sers = ser_container.findall("c:ser", NS)
        while len(existing_sers) > len(series_input):
            ser_container.remove(existing_sers[-1])
            existing_sers = ser_container.findall("c:ser", NS)

        for idx, (ser_el, s_spec) in enumerate(zip(existing_sers, series_input)):
            idx_el = ser_el.find("c:idx", NS)
            if idx_el is not None:
                idx_el.set("val", str(idx))
            order_el = ser_el.find("c:order", NS)
            if order_el is not None:
                order_el.set("val", str(idx))

            col_let = _col_letter(idx + 2)
            tx_el = ser_el.find("c:tx", NS)
            if tx_el is None:
                tx_el = etree.Element(C_NS + "tx")
                ser_el.insert(2, tx_el)
            str_ref = tx_el.find("c:strRef", NS)
            if str_ref is not None:
                f_el = str_ref.find("c:f", NS)
                if f_el is not None:
                    sheet_prefix = f_el.text.split("!")[0] if f_el.text and "!" in f_el.text else "Sheet1"
                    f_el.text = f"{sheet_prefix}!$" + col_let + "$1"
                sc = str_ref.find("c:strCache", NS)
                if sc is None:
                    sc = etree.SubElement(str_ref, C_NS + "strCache")
                for child in list(sc):
                    sc.remove(child)
                etree.SubElement(sc, C_NS + "ptCount", val="1")
                pt_el = etree.SubElement(sc, C_NS + "pt", idx="0")
                v_el = etree.SubElement(pt_el, C_NS + "v")
                v_el.text = str(s_spec["name"])
            else:
                for child in list(tx_el):
                    tx_el.remove(child)
                v_el = etree.SubElement(tx_el, C_NS + "v")
                v_el.text = str(s_spec["name"])

            cat_el = ser_el.find("c:cat", NS)
            if cat_el is not None:
                cat_ref = cat_el.find("c:strRef", NS)
                if cat_ref is None:
                    cat_ref = cat_el.find("c:numRef", NS)
                if cat_ref is not None:
                    f_el = cat_ref.find("c:f", NS)
                    if f_el is not None:
                        sheet_prefix = f_el.text.split("!")[0] if f_el.text and "!" in f_el.text else "Sheet1"
                        f_el.text = f"{sheet_prefix}!$A$2:$A$" + str(last_row)
                    cache = cat_ref.find("c:strCache", NS)
                    if cache is None:
                        cache = cat_ref.find("c:numCache", NS)
                    if cache is not None:
                        fmt_el = cache.find("c:formatCode", NS)
                        for child in list(cache):
                            if child is not fmt_el:
                                cache.remove(child)
                        etree.SubElement(cache, C_NS + "ptCount", val=str(len(categories)))
                        for c_i, c_val in enumerate(categories):
                            pt_el = etree.SubElement(cache, C_NS + "pt", idx=str(c_i))
                            v_el = etree.SubElement(pt_el, C_NS + "v")
                            v_el.text = str(c_val)

            val_el = ser_el.find("c:val", NS)
            if val_el is not None:
                num_ref = val_el.find("c:numRef", NS)
                if num_ref is not None:
                    f_el = num_ref.find("c:f", NS)
                    if f_el is not None:
                        sheet_prefix = f_el.text.split("!")[0] if f_el.text and "!" in f_el.text else "Sheet1"
                        f_el.text = f"{sheet_prefix}!$" + col_let + "$2:$" + col_let + "$" + str(last_row)
                    nc = num_ref.find("c:numCache", NS)
                    if nc is None:
                        nc = etree.SubElement(num_ref, C_NS + "numCache")
                    fmt_el = nc.find("c:formatCode", NS)
                    for child in list(nc):
                        if child is not fmt_el:
                            nc.remove(child)
                    vals = s_spec["values"]
                    etree.SubElement(nc, C_NS + "ptCount", val=str(len(vals)))
                    for v_i, num_v in enumerate(vals):
                        if num_v is None:
                            continue
                        pt_el = etree.SubElement(nc, C_NS + "pt", idx=str(v_i))
                        v_el = etree.SubElement(pt_el, C_NS + "v")
                        v_el.text = str(num_v)

    if "title" in op and op["title"] is not None:
        title_t = chart_el.find(".//c:title//a:t", NS)
        if title_t is not None:
            title_t.text = str(op["title"])
        else:
            shape.chart.has_title = True
            shape.chart.chart_title.text_frame.text = str(op["title"])

    return {
        "categories_count": len(categories),
        "series_count": len(series_input),
        "workbook_synced": xlsx_updated,
    }


def _add_card_shape_to_slide(slide: Any, op: dict[str, Any], default_font_ea: str = "맑은 고딕") -> dict[str, Any]:
    left = Emu(pt_to_emu(op["left_pt"]))
    top = Emu(pt_to_emu(op["top_pt"]))
    width = Emu(pt_to_emu(op["width_pt"]))
    height = Emu(pt_to_emu(op["height_pt"]))

    geom_name = str(op.get("geometry", "rounded_rectangle")).lower()
    mso_geom = MSO_SHAPE.ROUNDED_RECTANGLE if "round" in geom_name else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(mso_geom, left, top, width, height)
    if op.get("name"):
        shp.name = str(op["name"])

    if mso_geom == MSO_SHAPE.ROUNDED_RECTANGLE and shp.adjustments:
        shp.adjustments[0] = float(op.get("corner_radius", 0.06))

    fill_hex = clean_hex(op.get("fill_hex"))
    if op.get("fill_hex") == "none":
        shp.fill.background()
    elif fill_hex:
        shp.fill.solid()
        shp.fill.fore_color.rgb = RGBColor.from_string(fill_hex)

    line_hex = clean_hex(op.get("line_hex"))
    if op.get("line_hex") == "none" or not line_hex:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = RGBColor.from_string(line_hex)
        shp.line.width = Pt(float(op.get("line_width_pt", 1.0)))

    effect_lst = shp._element.find("p:spPr/a:effectLst", NS)
    if effect_lst is not None:
        shp._element.find("p:spPr", NS).remove(effect_lst)
    sp_style = shp._element.find("p:style", NS)
    if sp_style is not None:
        eff_ref = sp_style.find("a:effectRef", NS)
        if eff_ref is not None:
            eff_ref.set("idx", "0")

    tf = shp.text_frame
    tf.word_wrap = True
    pad_l = Pt(float(op.get("pad_left_pt", 14)))
    pad_r = Pt(float(op.get("pad_right_pt", 14)))
    pad_t = Pt(float(op.get("pad_top_pt", 12)))
    pad_b = Pt(float(op.get("pad_bottom_pt", 12)))
    tf.margin_left, tf.margin_right, tf.margin_top, tf.margin_bottom = pad_l, pad_r, pad_t, pad_b

    valign = str(op.get("valign", "top")).lower()
    tf.vertical_anchor = (
        MSO_ANCHOR.MIDDLE if valign == "middle" else MSO_ANCHOR.BOTTOM if valign == "bottom" else MSO_ANCHOR.TOP
    )

    paragraphs = op.get("paragraphs") or []
    normalized_paras = []
    for p in paragraphs:
        p_copy = {"text": p} if isinstance(p, str) else dict(p)
        p_copy.setdefault("font_ea", op.get("font_ea", default_font_ea))
        p_copy.setdefault("font_latin", op.get("font_latin", default_font_ea))
        p_copy.setdefault("align", op.get("align", "left"))
        p_copy.setdefault("color_hex", op.get("text_color_hex", "1E293B"))
        normalized_paras.append(p_copy)

    if normalized_paras:
        _set_txbody_paragraphs(shp._element.find("p:txBody", NS), normalized_paras)

    return {"added_shape_id": int(shp.shape_id), "name": shp.name}


def _replace_slide_text(src: Path, dst: Path, ops: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Only serialize changed slide parts. Leave masters and opaque vendor parts intact."""
    with zipfile.ZipFile(src) as package:
        pres = etree.fromstring(package.read("ppt/presentation.xml"))
        rels = etree.fromstring(package.read("ppt/_rels/presentation.xml.rels"))
        paths = {rel.get("Id"): _resolve_rel_target("ppt/presentation.xml", rel.get("Target"))
                 for rel in rels.findall("rel:Relationship", NS)}
        slides = [paths[s.get(R_NS + "id")] for s in pres.findall("p:sldIdLst/p:sldId", NS)]
        edited = {}
        results = []
        for op in ops:
            find, replace = str(op["find"]), str(op["replace"])
            targets = range(1, len(slides) + 1) if op.get("slide") is None else [int(op["slide"])]
            changes = []
            for number in targets:
                if not 1 <= number <= len(slides):
                    raise ValueError(f"Slide {number} out of range")
                path = slides[number - 1]
                slide = edited.get(path)
                if slide is None:
                    slide = etree.fromstring(package.read(path))
                for shape in slide.iter(P_NS + "sp", P_NS + "graphicFrame", P_NS + "cxnSp"):
                    props = shape.find("*/p:cNvPr", NS)
                    if props is None:
                        continue
                    sid = int(props.get("id"))
                    if op.get("shape_id") is not None and sid != int(op["shape_id"]):
                        continue
                    paragraphs = shape.findall("p:txBody/a:p", NS)
                    paragraphs.extend(shape.findall(".//a:tc/a:txBody/a:p", NS))
                    count = sum(_replace_in_paragraph_xml(p, find, replace) for p in paragraphs)
                    if count:
                        edited[path] = slide
                        changes.append({"slide": number, "shape_id": sid, "count": count})
            total = sum(c["count"] for c in changes)
            _check_replace_count(op, total)
            results.append({"op": "replace_text", "find": find, "replaced_count": total, "targets": changes})
        with zipfile.ZipFile(dst, "w") as out:
            for part in package.infolist():
                data = (etree.tostring(edited[part.filename], encoding="UTF-8", xml_declaration=True,
                                       standalone=True) if part.filename in edited else package.read(part))
                out.writestr(part, data)
    return results


def _check_replace_count(op: dict[str, Any], actual: int) -> None:
    expected = op.get("expected_count")
    if expected is not None and actual != int(expected):
        raise ValueError(f"replace_text expected {expected} matches, found {actual}")


def apply_ooxml_ops(
    pptx_path: str | Path,
    ops: list[dict[str, Any]],
    output_path: str | Path | None = None,
) -> dict[str, Any]:
    src = Path(pptx_path).resolve()
    dst = Path(output_path).resolve() if output_path else src
    root = Path(__file__).resolve().parents[1]
    from .paths import folders
    if (dst.name.lower().endswith(".baseline.pptx") or
            any(dst.is_relative_to(folder.resolve()) for folder in
                [*folders(root), root / "workspace/templates", root / "workspace/input"])):
        raise ValueError("Originals and baselines are protected. Use prepare and edit the working copy.")
    if not isinstance(ops, list) or not ops:
        raise ValueError("Expected a nonempty list of operations")
    for op in ops:
        if op.get("slide") is not None and int(op["slide"]) < 1:
            raise ValueError("Slide numbers start at 1")
        if op.get("op") == "replace_text" and not op["find"]:
            raise ValueError("replace_text requires a nonempty find string")
    dst.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=dst.parent) as stage:
        staged = Path(stage) / dst.name
        if all(op.get("op") == "replace_text" for op in ops):
            results = _replace_slide_text(src, staged, ops)
        else:
            shutil.copyfile(src, staged)
            results = _apply_mixed_ops(staged, ops)
        validation = validate_pptx(staged)
        if validation["valid"]:
            staged.replace(dst)
    return {
        "output_path": str(dst) if validation["valid"] else None,
        "applied_count": len(results) if validation["valid"] else 0,
        "results": results,
        "validation": validation,
    }


def _apply_mixed_ops(dst: Path, ops: list[dict[str, Any]]) -> list[dict[str, Any]]:
    results: list[dict[str, Any]] = []

    idx = 0
    while idx < len(ops):
        op = ops[idx]
        op_type = op.get("op")

        if op_type == "clone_slide":
            res = clone_slide_ooxml(dst, int(op["slide"]), op.get("insert_after"), dst)
            results.append({"op": op_type, **res})
            idx += 1
            continue
        if op_type == "delete_slide":
            res = delete_slide_ooxml(dst, int(op["slide"]), dst)
            results.append({"op": op_type, **res})
            idx += 1
            continue
        if op_type == "reorder_slides":
            res = reorder_slides_ooxml(dst, [int(x) for x in op["order"]], dst)
            results.append({"op": op_type, **res})
            idx += 1
            continue

        prs = Presentation(str(dst))
        with zipfile.ZipFile(dst, "r") as zf:
            theme = _extract_theme_summary(zf)
        default_ea = (
            theme.get("fonts", {}).get("minor_ea")
            or theme.get("fonts", {}).get("major_ea")
            or "맑은 고딕"
        )

        while idx < len(ops) and ops[idx].get("op") not in ("clone_slide", "delete_slide", "reorder_slides"):
            cur = ops[idx]
            ctype = cur.get("op")

            if ctype == "replace_text":
                find_s = str(cur["find"])
                repl_s = str(cur["replace"])
                slide_num = cur.get("slide")
                target_shape_id = cur.get("shape_id")
                replaced_total = 0
                target_slides = (
                    [prs.slides[int(slide_num) - 1]] if slide_num is not None else list(prs.slides)
                )
                for sl in target_slides:
                    for shp in _iter_shapes_recursive(sl.shapes):
                        if target_shape_id is not None and int(shp.shape_id) != int(target_shape_id):
                            continue
                        if getattr(shp, "has_text_frame", False):
                            for p_el in shp._element.findall(".//a:p", NS):
                                replaced_total += _replace_in_paragraph_xml(p_el, find_s, repl_s)
                        if getattr(shp, "has_table", False):
                            for p_el in shp._element.findall(".//a:tc//a:p", NS):
                                replaced_total += _replace_in_paragraph_xml(p_el, find_s, repl_s)
                _check_replace_count(cur, replaced_total)
                results.append({"op": ctype, "find": find_s, "replaced_count": replaced_total})

            elif ctype == "set_text":
                sl = prs.slides[int(cur["slide"]) - 1]
                shp = _find_target_shape(
                    sl,
                    shape_id=cur.get("shape_id"),
                    shape_name=cur.get("shape_name"),
                    placeholder_idx=cur.get("placeholder_idx"),
                )
                tx_body = shp._element.find("p:txBody", NS)
                if tx_body is None:
                    raise ValueError(f"Shape {shp.shape_id} has no p:txBody")
                paras = cur.get("paragraphs")
                if paras is None and "text" in cur:
                    paras = str(cur["text"]).split("\n")
                _set_txbody_paragraphs(tx_body, paras or [])
                results.append({"op": ctype, "slide": int(cur["slide"]), "shape_id": int(shp.shape_id)})

            elif ctype == "move_resize_shape":
                sl = prs.slides[int(cur["slide"]) - 1]
                shp = _find_target_shape(sl, shape_id=cur.get("shape_id"), shape_name=cur.get("shape_name"))
                if "left_pt" in cur and cur["left_pt"] is not None:
                    shp.left = Emu(pt_to_emu(cur["left_pt"]))
                if "top_pt" in cur and cur["top_pt"] is not None:
                    shp.top = Emu(pt_to_emu(cur["top_pt"]))
                if "width_pt" in cur and cur["width_pt"] is not None:
                    shp.width = Emu(pt_to_emu(cur["width_pt"]))
                if "height_pt" in cur and cur["height_pt"] is not None:
                    shp.height = Emu(pt_to_emu(cur["height_pt"]))
                results.append({"op": ctype, "slide": int(cur["slide"]), "shape_id": int(shp.shape_id)})

            elif ctype == "delete_shape":
                sl = prs.slides[int(cur["slide"]) - 1]
                shp = _find_target_shape(sl, shape_id=cur.get("shape_id"), shape_name=cur.get("shape_name"))
                shp._element.getparent().remove(shp._element)
                results.append({"op": ctype, "slide": int(cur["slide"]), "deleted_shape_id": int(shp.shape_id)})

            elif ctype == "add_card_shape":
                sl = prs.slides[int(cur["slide"]) - 1]
                res = _add_card_shape_to_slide(sl, cur, default_font_ea=default_ea)
                results.append({"op": ctype, "slide": int(cur["slide"]), **res})

            elif ctype == "update_table":
                sl = prs.slides[int(cur["slide"]) - 1]
                shp = _find_target_shape(sl, shape_id=cur.get("shape_id"), shape_name=cur.get("shape_name"))
                res = _sync_table_rows_and_cells(shp, cur)
                results.append({"op": ctype, "slide": int(cur["slide"]), "shape_id": int(shp.shape_id), **res})

            elif ctype == "update_chart":
                sl = prs.slides[int(cur["slide"]) - 1]
                shp = _find_target_shape(sl, shape_id=cur.get("shape_id"), shape_name=cur.get("shape_name"))
                res = _update_chart_xml_and_workbook(shp, cur)
                results.append({"op": ctype, "slide": int(cur["slide"]), "shape_id": int(shp.shape_id), **res})

            elif ctype == "replace_image":
                sl = prs.slides[int(cur["slide"]) - 1]
                shp = _find_target_shape(sl, shape_id=cur.get("shape_id"), shape_name=cur.get("shape_name"))
                img_path = Path(cur["image_path"]).resolve()
                if not img_path.exists():
                    raise FileNotFoundError(f"Image not found: {img_path}")
                blip = shp._element.find(".//a:blip", NS)
                if blip is None:
                    raise ValueError(f"Shape {shp.shape_id} has no a:blip picture fill")
                img_part, r_id = sl.part.get_or_add_image_part(str(img_path))
                blip.set(R_NS + "embed", r_id)
                results.append({"op": ctype, "slide": int(cur["slide"]), "shape_id": int(shp.shape_id)})

            elif ctype == "set_notes":
                sl = prs.slides[int(cur["slide"]) - 1]
                notes_slide = sl.notes_slide
                notes_slide.notes_text_frame.text = str(cur.get("text", ""))
                results.append({"op": ctype, "slide": int(cur["slide"])})

            else:
                raise ValueError(f"Unsupported operation type: {ctype}")

            idx += 1

        prs.save(str(dst))

    return results


def validate_pptx(pptx_path: str | Path) -> dict[str, Any]:
    path = Path(pptx_path).resolve()
    errors: list[str] = []
    warnings: list[str] = []

    if not path.exists():
        return {"valid": False, "errors": [f"File does not exist: {path}"], "warnings": []}

    try:
        with zipfile.ZipFile(path, "r") as zf:
            names = set(zf.namelist())
            for req in ("[Content_Types].xml", "_rels/.rels", "ppt/presentation.xml"):
                if req not in names:
                    errors.append(f"Missing required OOXML part: {req}")

            for name in sorted(names):
                if name.endswith((".xml", ".rels")):
                    raw = zf.read(name)
                    try:
                        DefusedET.fromstring(raw)
                    except Exception as exc:
                        errors.append(f"Malformed XML in {name}: {exc}")
                        continue

                    if name.endswith(".rels"):
                        owner = "" if name == "_rels/.rels" else re.sub(r"(^|/)_rels/([^/]+)\.rels$", r"\1\2", name)
                        rels_el = etree.fromstring(raw)
                        seen_ids: set[str] = set()
                        for rel in rels_el.findall("rel:Relationship", NS):
                            rid = rel.get("Id", "")
                            if rid in seen_ids:
                                errors.append(f"Duplicate Relationship Id {rid} in {name}")
                            seen_ids.add(rid)
                            if rel.get("TargetMode") == "External":
                                continue
                            tgt = rel.get("Target", "")
                            resolved = _resolve_rel_target(owner, tgt)
                            if resolved not in names:
                                errors.append(f"Broken relationship {rid} in {name} -> {resolved}")

            if "ppt/presentation.xml" in names:
                pres = etree.fromstring(zf.read("ppt/presentation.xml"))
                sld_ids = [el.get("id") for el in pres.findall("p:sldIdLst/p:sldId", NS)]
                if len(sld_ids) != len(set(sld_ids)):
                    errors.append("Duplicate p:sldId values in ppt/presentation.xml")

    except zipfile.BadZipFile as exc:
        errors.append(f"Corrupt ZIP archive: {exc}")

    return {"valid": len(errors) == 0, "errors": errors, "warnings": warnings}
