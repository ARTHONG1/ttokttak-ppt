from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

WORKSPACE_ROOT = Path(__file__).resolve().parent.parent
if str(WORKSPACE_ROOT) not in sys.path:
    sys.path.insert(0, str(WORKSPACE_ROOT))

from mcp.server.mcpserver import MCPServer

from engine.audit_and_studio import audit_and_sync_studio, validate_with_sdk
from engine.delivery import export_audited
from engine.original import prepare_original
from engine.ooxml_engine import (
    apply_ooxml_ops,
    create_working_copy,
    inspect_deck,
)
from engine.paths import folders, require_working
from engine.platform_ppt import (
    apply_live_com_ops,
    close_live_presentation,
    get_live_selection,
    get_live_status,
    open_live_presentation,
)

mcp = MCPServer(
    "ttokttak-ppt",
    instructions=(
        "Workspace-native PPT Precision Studio for corporate/institutional PPTX editing, "
        "layout overhaul, Live Microsoft PowerPoint co-editing, on Windows, and rendered visual QA."
    ),
)


@mcp.tool(description="Inspect a .pptx file: slide dimensions, theme colors, Korean/Latin fonts, masters, layouts, shapes, tables, and native charts.")
def deck_inspect(pptx_path: str) -> str:
    return json.dumps(inspect_deck(pptx_path), ensure_ascii=False, indent=2)


@mcp.tool(description="Build editable slides from a model-authored design, without a source deck. See ttokttak-ppt references/original.md for layout JSON. Then render and audit the returned pair.")
def deck_create_original(design: dict[str, Any], output_stem: str | None = None) -> str:
    pair = prepare_original(design, WORKSPACE_ROOT / "workspace/working", output_stem)
    return json.dumps(pair, ensure_ascii=False, indent=2)


@mcp.tool(description="Create safe baseline + working copies of a template .pptx inside workspace/working and optionally render initial baseline PNGs.")
def deck_prepare_working_copy(
    source_pptx_path: str,
    output_stem: str | None = None,
    render_baseline: bool = False,
) -> str:
    copies = create_working_copy(
        source_pptx_path, WORKSPACE_ROOT / "workspace" / "working", output_stem
    )
    if render_baseline:
        copies["audit"] = audit_and_sync_studio(
            copies["working_path"],
            WORKSPACE_ROOT,
            baseline_pptx=copies["baseline_path"],
            re_render_baseline=True,
            summary_note="원본 양식 기준선(Baseline) 준비 완료",
        )
    return json.dumps(copies, ensure_ascii=False, indent=2)


@mcp.tool(
    description=(
        "Apply format-preserving OOXML operations to a .pptx file (replace_text, set_text, "
        "update_table, update_chart, clone_slide, delete_slide, reorder_slides, move_resize_shape, "
        "delete_shape, add_card_shape, replace_image, set_notes)."
    )
)
def deck_apply_ooxml_ops(
    pptx_path: str,
    ops: list[dict[str, Any]],
    output_path: str | None = None,
) -> str:
    res = apply_ooxml_ops(require_working(pptx_path), ops, require_working(output_path) if output_path else None)
    return json.dumps(res, ensure_ascii=False, indent=2)


@mcp.tool(description="Check PowerPoint package and Microsoft 365 Open XML schema without rendering. Optionally compare against a template baseline.")
def deck_validate_schema(pptx_path: str, baseline_pptx_path: str | None = None) -> str:
    result = validate_with_sdk(Path(pptx_path), Path(baseline_pptx_path) if baseline_pptx_path else None)
    return json.dumps(result, ensure_ascii=False, indent=2)


@mcp.tool(description="Render via PowerPoint or Linux LibreOffice, measure text boxes and table cells on Windows, check Open XML schema, diff against baseline and refresh Studio.")
def deck_render_and_audit(
    working_pptx_path: str,
    baseline_pptx_path: str | None = None,
    width_px: int = 1600,
    summary_note: str | None = None,
    structure_only: bool = False,
) -> str:
    if not baseline_pptx_path:
        candidate = Path(working_pptx_path).resolve().with_name(
            Path(working_pptx_path).name.replace(".working.pptx", ".baseline.pptx")
        )
        if candidate.exists() and candidate != Path(working_pptx_path).resolve():
            baseline_pptx_path = str(candidate)
    res = audit_and_sync_studio(
        working_pptx_path,
        WORKSPACE_ROOT,
        baseline_pptx=baseline_pptx_path,
        width_px=width_px,
        summary_note=summary_note, structure_only=structure_only,
    )
    return json.dumps(res, ensure_ascii=False, indent=2)


@mcp.tool(description="Export the latest audited working copy to OUTPUT without overwriting. Default permits text-only replacements. Review new warnings and PNGs first.")
def deck_export_audited(working_pptx_path: str, name: str | None = None,
                        content_edits: bool = False, reviewed_warnings: bool = False, draft: bool = False) -> str:
    result = export_audited(working_pptx_path, WORKSPACE_ROOT, name, content_edits, reviewed_warnings, draft)
    return json.dumps(result, ensure_ascii=False, indent=2)


@mcp.tool(description="Find the user's local INPUT and OUTPUT folders.")
def deck_folders() -> str:
    return json.dumps(dict(zip(["input", "output"], map(str, folders(WORKSPACE_ROOT)))), ensure_ascii=False)


if sys.platform == "win32":
    @mcp.tool(description="Check if desktop Microsoft PowerPoint is running, which presentations are open, and what slide/shapes the user currently selected.")
    def live_status() -> str:
        return json.dumps(get_live_status(), ensure_ascii=False, indent=2)


    @mcp.tool(description="Open or reload a .pptx inside a visible interactive Microsoft PowerPoint window (with optional screen docking) so the user can watch edits in real time.")
    def live_open(
        pptx_path: str,
        slide_number: int = 1,
        dock_mode: str = "right",
        reload_from_disk: bool = False,
    ) -> str:
        res = open_live_presentation(pptx_path, slide_number, dock_mode, reload_from_disk)
        return json.dumps(res, ensure_ascii=False, indent=2)


    @mcp.tool(description="Read the currently active slide and user-selected shapes/text in the live PowerPoint window.")
    def live_get_selection(pptx_path: str | None = None) -> str:
        return json.dumps(get_live_selection(pptx_path), ensure_ascii=False, indent=2)


    @mcp.tool(description="Apply real-time COM operations directly to an open live PowerPoint window (goto_slide, select_shape, set_text, find_replace, move_resize, set_fill_line, update_table_cell, duplicate_slide, delete_slide, save, save_copy_as).")
    def live_apply_ops(
        ops: list[dict[str, Any]],
        pptx_path: str | None = None,
        auto_save: bool = True,
    ) -> str:
        res = apply_live_com_ops(ops, pptx_path, auto_save=auto_save)
        return json.dumps(res, ensure_ascii=False, indent=2)


    @mcp.tool(description="Close a presentation open in Live Microsoft PowerPoint.")
    def live_close(pptx_path: str, save_changes: bool = True) -> str:
        return json.dumps(close_live_presentation(pptx_path, save_changes=save_changes), ensure_ascii=False, indent=2)


if __name__ == "__main__":
    mcp.run(transport="stdio")
