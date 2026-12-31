from __future__ import annotations

import ctypes
import time
from pathlib import Path
from typing import Any

import pythoncom
import win32com.client

from .text_bounds import measure_slide

MSO_FALSE = 0
MSO_TRUE = -1

PP_VIEW_NORMAL = 9
PP_SELECTION_NONE = 0
PP_SELECTION_SLIDES = 1
PP_SELECTION_SHAPES = 2
PP_SELECTION_TEXT = 3


def hex_to_com_bgr(hex_str: str) -> int:
    cleaned = hex_str.strip().lstrip("#")
    r = int(cleaned[0:2], 16)
    g = int(cleaned[2:4], 16)
    b = int(cleaned[4:6], 16)
    return r | (g << 8) | (b << 16)


def _norm_path(p: str | Path) -> str:
    try:
        return str(Path(p).resolve()).lower()
    except Exception:
        return str(p).lower()


def _get_active_ppt_app() -> Any | None:
    pythoncom.CoInitialize()
    try:
        return win32com.client.GetActiveObject("PowerPoint.Application")
    except Exception:
        return None


def _get_or_create_ppt_app(visible: bool = False) -> tuple[Any, bool]:
    pythoncom.CoInitialize()
    existing = _get_active_ppt_app()
    if existing is not None:
        if visible:
            existing.Visible = MSO_TRUE
        return existing, True
    app = win32com.client.Dispatch("PowerPoint.Application")
    if visible:
        app.Visible = MSO_TRUE
    return app, False


def _find_open_presentation(app: Any, target_path: str | Path | None = None) -> Any | None:
    if app is None or app.Presentations.Count == 0:
        return None
    if target_path is None:
        try:
            return app.ActivePresentation
        except Exception:
            return app.Presentations(1)
    want = _norm_path(target_path)
    for idx in range(1, app.Presentations.Count + 1):
        pres = app.Presentations(idx)
        try:
            if _norm_path(pres.FullName) == want:
                return pres
        except Exception:
            continue
    return None


def _dock_ppt_window(app: Any, dock_mode: str) -> None:
    if dock_mode not in ("right", "left", "maximized"):
        return
    try:
        if dock_mode == "maximized":
            app.WindowState = 3  # ppWindowMaximized
            return
        app.WindowState = 1  # ppWindowNormal
        user32 = ctypes.windll.user32
        screen_w = user32.GetSystemMetrics(0)
        screen_h = user32.GetSystemMetrics(1)
        # PowerPoint Application.Left/Top/Width/Height are in points (72 dpi vs 96 dpi logical pixels -> * 0.75)
        w_pt = (screen_w * 0.75) / 2.0
        h_pt = (screen_h * 0.75) * 0.95
        app.Top = 0
        app.Left = w_pt if dock_mode == "right" else 0
        app.Width = w_pt
        app.Height = h_pt
    except Exception:
        pass


def get_live_status() -> dict[str, Any]:
    app = _get_active_ppt_app()
    if app is None:
        return {
            "running": False,
            "presentations": [],
            "active_presentation": None,
            "selection": None,
        }

    pres_list = []
    for i in range(1, app.Presentations.Count + 1):
        p = app.Presentations(i)
        pres_list.append(
            {
                "name": p.Name,
                "full_name": p.FullName,
                "slide_count": int(p.Slides.Count),
                "saved": bool(p.Saved),
            }
        )

    active_name = None
    selection_info = None
    try:
        if app.Presentations.Count > 0 and app.Windows.Count > 0:
            active_name = app.ActivePresentation.FullName
            selection_info = _extract_window_selection(app.ActiveWindow)
    except Exception:
        pass

    return {
        "running": True,
        "visible": bool(app.Visible),
        "presentations": pres_list,
        "active_presentation": active_name,
        "selection": selection_info,
    }


def _extract_window_selection(win: Any) -> dict[str, Any]:
    info: dict[str, Any] = {
        "active_slide": None,
        "selection_type": "none",
        "selected_shapes": [],
        "selected_text": None,
    }
    try:
        info["active_slide"] = int(win.View.Slide.SlideIndex)
    except Exception:
        pass

    try:
        sel = win.Selection
        sel_type = int(sel.Type)
        if sel_type == PP_SELECTION_SLIDES:
            info["selection_type"] = "slides"
            info["selected_slides"] = [
                int(sel.SlideRange(i).SlideIndex) for i in range(1, sel.SlideRange.Count + 1)
            ]
        elif sel_type in (PP_SELECTION_SHAPES, PP_SELECTION_TEXT):
            info["selection_type"] = "text" if sel_type == PP_SELECTION_TEXT else "shapes"
            sr = sel.HasChildShapeRange and sel.ChildShapeRange or sel.ShapeRange
            shapes_out = []
            for i in range(1, sr.Count + 1):
                shp = sr(i)
                shp_text = None
                try:
                    if shp.HasTextFrame and shp.TextFrame.HasText:
                        shp_text = shp.TextFrame.TextRange.Text
                except Exception:
                    pass
                shapes_out.append(
                    {
                        "shape_id": int(shp.Id),
                        "name": str(shp.Name),
                        "left_pt": round(float(shp.Left), 2),
                        "top_pt": round(float(shp.Top), 2),
                        "width_pt": round(float(shp.Width), 2),
                        "height_pt": round(float(shp.Height), 2),
                        "has_table": bool(shp.HasTable),
                        "has_chart": bool(shp.HasChart),
                        "text": shp_text,
                    }
                )
            info["selected_shapes"] = shapes_out
            if sel_type == PP_SELECTION_TEXT:
                try:
                    info["selected_text"] = str(sel.TextRange.Text)
                except Exception:
                    pass
    except Exception:
        pass

    return info


def get_live_selection(pptx_path: str | Path | None = None) -> dict[str, Any]:
    app = _get_active_ppt_app()
    if app is None or app.Presentations.Count == 0:
        return {"connected": False, "reason": "No open PowerPoint presentation found"}
    pres = _find_open_presentation(app, pptx_path)
    if pres is None:
        return {"connected": False, "reason": f"Presentation not open in PowerPoint: {pptx_path}"}
    if pres.Windows.Count == 0:
        return {"connected": False, "reason": "Presentation is open headless without a visible window"}
    win = pres.Windows(1)
    return {
        "connected": True,
        "presentation_path": pres.FullName,
        "slide_count": int(pres.Slides.Count),
        **_extract_window_selection(win),
    }


def open_live_presentation(
    pptx_path: str | Path,
    slide_number: int = 1,
    dock_mode: str = "right",
    reload_from_disk: bool = False,
) -> dict[str, Any]:
    path = Path(pptx_path).resolve()
    if not path.exists():
        raise FileNotFoundError(f"PPTX not found: {path}")

    app, _ = _get_or_create_ppt_app(visible=True)
    pres = _find_open_presentation(app, path)

    if pres is not None and reload_from_disk:
        try:
            if pres.Windows.Count > 0 and slide_number <= 0:
                slide_number = int(pres.Windows(1).View.Slide.SlideIndex)
        except Exception:
            pass
        if not pres.Saved:
            raise ValueError("Save changes before reload")
        pres.Close()
        pres = None

    if pres is None:
        pres = app.Presentations.Open(str(path), MSO_FALSE, MSO_FALSE, MSO_TRUE)
    elif pres.Windows.Count == 0:
        pres.NewWindow()

    win = pres.Windows(1)
    win.Activate()
    try:
        win.ViewType = PP_VIEW_NORMAL
    except Exception:
        pass

    target_slide = max(1, min(int(pres.Slides.Count), int(slide_number or 1)))
    try:
        win.View.GotoSlide(target_slide)
    except Exception:
        pass

    _dock_ppt_window(app, dock_mode)
    try:
        app.Activate()
    except Exception:
        pass

    return {
        "status": "live_open",
        "presentation_path": str(path),
        "slide_count": int(pres.Slides.Count),
        "active_slide": target_slide,
        "dock_mode": dock_mode,
    }


def close_live_presentation(pptx_path: str | Path, save_changes: bool = True) -> dict[str, Any]:
    app = _get_active_ppt_app()
    if app is None:
        return {"closed": False, "reason": "PowerPoint is not running"}
    pres = _find_open_presentation(app, pptx_path)
    if pres is None:
        return {"closed": False, "reason": "Target presentation is not open"}
    from .paths import require_working
    require_working(pres.FullName)
    if not save_changes and not pres.Saved:
        raise ValueError("Save unsaved changes before closing the working copy")
    if save_changes:
        pres.Save()
    pres.Close()
    quit_app = False
    if app.Presentations.Count == 0:
        app.Quit()
        quit_app = True
    return {"closed": True, "app_quit": quit_app}


def _find_com_shape(slide: Any, shape_id: int | None = None, shape_name: str | None = None) -> Any:
    for i in range(1, slide.Shapes.Count + 1):
        shp = slide.Shapes(i)
        if shape_id is not None and int(shp.Id) == int(shape_id):
            return shp
        if shape_name is not None and str(shp.Name) == str(shape_name):
            return shp
        if int(shp.Type) == 6:  # msoGroup
            for j in range(1, shp.GroupItems.Count + 1):
                gshp = shp.GroupItems(j)
                if shape_id is not None and int(gshp.Id) == int(shape_id):
                    return gshp
                if shape_name is not None and str(gshp.Name) == str(shape_name):
                    return gshp
    raise KeyError(f"COM Shape not found on slide (shape_id={shape_id}, shape_name={shape_name})")


def apply_live_com_ops(
    ops: list[dict[str, Any]],
    pptx_path: str | Path | None = None,
    auto_save: bool = True,
) -> dict[str, Any]:
    app = _get_active_ppt_app()
    if app is None or app.Presentations.Count == 0:
        if pptx_path is None:
            raise RuntimeError("No running PowerPoint presentation; provide pptx_path or call open_live_presentation first")
        open_live_presentation(pptx_path, dock_mode="right")
        app = _get_active_ppt_app()

    pres = _find_open_presentation(app, pptx_path)
    if pres is None:
        if pptx_path is not None:
            open_live_presentation(pptx_path, dock_mode="right")
            pres = _find_open_presentation(app, pptx_path)
        if pres is None:
            raise RuntimeError("Target presentation not open in PowerPoint")

    win = pres.Windows(1) if pres.Windows.Count > 0 else None
    from .paths import require_working
    require_working(pres.FullName)
    applied: list[dict[str, Any]] = []

    for op in ops:
        kind = op.get("op")

        if kind == "goto_slide":
            s_idx = int(op["slide"])
            if win is not None:
                win.View.GotoSlide(s_idx)
            applied.append({"op": kind, "slide": s_idx})

        elif kind == "select_shape":
            s_idx = int(op["slide"])
            if win is not None:
                win.View.GotoSlide(s_idx)
            sl = pres.Slides(s_idx)
            shp = _find_com_shape(sl, op.get("shape_id"), op.get("shape_name"))
            shp.Select()
            applied.append({"op": kind, "slide": s_idx, "shape_id": int(shp.Id)})

        elif kind == "set_text":
            s_idx = int(op["slide"])
            if win is not None:
                win.View.GotoSlide(s_idx)
            sl = pres.Slides(s_idx)
            shp = _find_com_shape(sl, op.get("shape_id"), op.get("shape_name"))
            tr = shp.TextFrame.TextRange
            tr.Text = str(op["text"])
            if op.get("font_size_pt") is not None:
                tr.Font.Size = float(op["font_size_pt"])
            if op.get("bold") is not None:
                tr.Font.Bold = MSO_TRUE if op["bold"] else MSO_FALSE
            if op.get("color_hex"):
                tr.Font.Color.RGB = hex_to_com_bgr(op["color_hex"])
            if op.get("font_name"):
                tr.Font.Name = str(op["font_name"])
                try:
                    tr.Font.NameFarEast = str(op["font_name"])
                except Exception:
                    pass
            applied.append({"op": kind, "slide": s_idx, "shape_id": int(shp.Id)})

        elif kind == "find_replace":
            find_s = str(op["find"])
            repl_s = str(op["replace"])
            slide_filter = op.get("slide")
            slides_iter = [pres.Slides(int(slide_filter))] if slide_filter else [pres.Slides(i) for i in range(1, pres.Slides.Count + 1)]
            hits = 0
            for sl in slides_iter:
                for i in range(1, sl.Shapes.Count + 1):
                    shp = sl.Shapes(i)
                    if shp.HasTextFrame and shp.TextFrame.HasText:
                        tr = shp.TextFrame.TextRange
                        after = tr.Replace(FindWhat=find_s, ReplaceWhat=repl_s, WholeWords=MSO_FALSE)
                        while after is not None:
                            hits += 1
                            next_start = int(after.Start) + len(repl_s)
                            after = tr.Replace(FindWhat=find_s, ReplaceWhat=repl_s, After=next_start - 1, WholeWords=MSO_FALSE)
            applied.append({"op": kind, "find": find_s, "hits": hits})

        elif kind == "move_resize":
            s_idx = int(op["slide"])
            if win is not None:
                win.View.GotoSlide(s_idx)
            sl = pres.Slides(s_idx)
            shp = _find_com_shape(sl, op.get("shape_id"), op.get("shape_name"))
            if op.get("left_pt") is not None:
                shp.Left = float(op["left_pt"])
            if op.get("top_pt") is not None:
                shp.Top = float(op["top_pt"])
            if op.get("width_pt") is not None:
                shp.Width = float(op["width_pt"])
            if op.get("height_pt") is not None:
                shp.Height = float(op["height_pt"])
            applied.append({"op": kind, "slide": s_idx, "shape_id": int(shp.Id)})

        elif kind == "set_fill_line":
            s_idx = int(op["slide"])
            sl = pres.Slides(s_idx)
            shp = _find_com_shape(sl, op.get("shape_id"), op.get("shape_name"))
            if op.get("fill_hex") == "none":
                shp.Fill.Visible = MSO_FALSE
            elif op.get("fill_hex"):
                shp.Fill.Visible = MSO_TRUE
                shp.Fill.Solid()
                shp.Fill.ForeColor.RGB = hex_to_com_bgr(op["fill_hex"])
            if op.get("line_hex") == "none":
                shp.Line.Visible = MSO_FALSE
            elif op.get("line_hex"):
                shp.Line.Visible = MSO_TRUE
                shp.Line.ForeColor.RGB = hex_to_com_bgr(op["line_hex"])
                if op.get("line_width_pt") is not None:
                    shp.Line.Weight = float(op["line_width_pt"])
            applied.append({"op": kind, "slide": s_idx, "shape_id": int(shp.Id)})

        elif kind == "update_table_cell":
            s_idx = int(op["slide"])
            sl = pres.Slides(s_idx)
            shp = _find_com_shape(sl, op.get("shape_id"), op.get("shape_name"))
            r_1based = int(op["row"]) + 1
            c_1based = int(op["col"]) + 1
            cell_shp = shp.Table.Cell(r_1based, c_1based).Shape
            cell_shp.TextFrame.TextRange.Text = str(op["text"])
            if op.get("bold") is not None:
                cell_shp.TextFrame.TextRange.Font.Bold = MSO_TRUE if op["bold"] else MSO_FALSE
            if op.get("color_hex"):
                cell_shp.TextFrame.TextRange.Font.Color.RGB = hex_to_com_bgr(op["color_hex"])
            applied.append({"op": kind, "slide": s_idx, "row": op["row"], "col": op["col"]})

        elif kind == "duplicate_slide":
            s_idx = int(op["slide"])
            dup_range = pres.Slides(s_idx).Duplicate()
            new_idx = int(dup_range(1).SlideIndex)
            if win is not None:
                win.View.GotoSlide(new_idx)
            applied.append({"op": kind, "source_slide": s_idx, "new_slide": new_idx})

        elif kind == "delete_slide":
            s_idx = int(op["slide"])
            pres.Slides(s_idx).Delete()
            applied.append({"op": kind, "deleted_slide": s_idx})

        elif kind == "save":
            pres.Save()
            applied.append({"op": kind, "saved_to": pres.FullName})

        elif kind == "save_copy_as":
            copy_dst = str(Path(op["output_path"]).resolve())
            if Path(copy_dst).exists() or Path(copy_dst).parent != Path(pres.FullName).resolve().parent or not copy_dst.endswith(".pptx"):
                raise ValueError("Use a new file in workspace/working")
            pres.SaveCopyAs(copy_dst)
            applied.append({"op": kind, "saved_copy": copy_dst})

        else:
            raise ValueError(f"Unsupported live COM op: {kind}")

    if auto_save:
        pres.Save()

    return {
        "presentation_path": pres.FullName,
        "applied_count": len(applied),
        "results": applied,
        "saved": bool(pres.Saved),
    }


def render_deck_via_powerpoint(
    pptx_path: str | Path,
    out_dir: str | Path,
    width_px: int = 1920,
    slide_numbers: list[int] | None = None,
    deck_info: dict[str, Any] | None = None,
) -> dict[str, Any]:
    src = Path(pptx_path).resolve()
    if not src.exists():
        raise FileNotFoundError(f"PPTX not found for rendering: {src}")

    dest = Path(out_dir).resolve()
    dest.mkdir(parents=True, exist_ok=True)

    app, was_running = _get_or_create_ppt_app(visible=False)
    opened_temporarily = False
    pres = _find_open_presentation(app, src)

    try:
        if pres is None:
            pres = app.Presentations.Open(str(src), MSO_TRUE, MSO_FALSE, MSO_FALSE)
            opened_temporarily = True
        elif not pres.Saved:
            raise ValueError("Save the open presentation before auditing the file on disk.")

        w_pt = float(pres.PageSetup.SlideWidth)
        h_pt = float(pres.PageSetup.SlideHeight)
        height_px = max(1, int(round(width_px * (h_pt / w_pt))))
        total = int(pres.Slides.Count)

        targets = slide_numbers if slide_numbers else list(range(1, total + 1))
        exported_files: list[dict[str, Any]] = []
        measurements = []
        for s_num in targets:
            if s_num < 1 or s_num > total:
                continue
            png_path = dest / f"slide_{s_num:02d}.png"
            slide = pres.Slides(s_num)
            slide.Export(str(png_path), "PNG", width_px, height_px)
            if deck_info is not None:
                info = deck_info["slides"][s_num - 1]
                if slide.SlideID != info["slide_id"]:
                    raise ValueError("Open slide differs from disk. Reload the presentation before audit.")
                measurements.extend(measure_slide(slide, info))
            exported_files.append(
                {
                    "slide_number": s_num,
                    "png_path": str(png_path),
                    "width_px": width_px,
                    "height_px": height_px,
                }
            )

        return {
            "source_path": str(src),
            "out_dir": str(dest),
            "slide_count": total,
            "slides": exported_files,
            "text_bounds": measurements,
        }
    finally:
        if opened_temporarily and pres is not None:
            try:
                pres.Saved = MSO_TRUE
                pres.Close()
            except Exception:
                pass
        if not was_running:
            try:
                if app.Presentations.Count == 0:
                    app.Quit()
            except Exception:
                pass
