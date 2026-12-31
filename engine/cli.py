from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

WORKSPACE_ROOT = Path(__file__).resolve().parent.parent
if str(WORKSPACE_ROOT) not in sys.path:
    sys.path.insert(0, str(WORKSPACE_ROOT))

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


def _load_json_arg(raw: str) -> Any:
    if raw == "-":
        return json.loads(sys.stdin.read())
    p = Path(raw)
    if p.exists() and p.is_file():
        return json.loads(p.read_text(encoding="utf-8-sig"))
    return json.loads(raw)


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    parser = argparse.ArgumentParser(description="PPT Precision Studio CLI")
    sub = parser.add_subparsers(dest="command", required=True)

    p_ins = sub.add_parser("inspect", help="Inspect PPTX structure, theme, fonts, tables, and charts")
    p_ins.add_argument("pptx", help="Path to .pptx")
    p_ins.add_argument("--out", help="Optional JSON output file")

    p_prep = sub.add_parser("prepare", help="Create safe baseline + working copy in workspace/working")
    p_prep.add_argument("pptx", nargs="?", help="Source .pptx/.potx (default: single template in input/)")
    p_prep.add_argument("--design", help="Model-authored original slide JSON, no template required")
    p_prep.add_argument("--name", help="Optional output stem override")
    p_prep.add_argument("--audit", action="store_true", help="Immediately render & audit baseline")

    p_ops = sub.add_parser("apply-ops", help="Apply format-preserving OOXML operations")
    p_ops.add_argument("pptx", help="Target .pptx")
    p_ops.add_argument("--ops", required=True, help="JSON string, JSON file path, or '-' for stdin")
    p_ops.add_argument("--out", help="Optional output .pptx path (defaults to editing target)")

    p_aud = sub.add_parser("audit", help="Render with PowerPoint and run layout audit")
    p_aud.add_argument("pptx", help="Working .pptx path")
    p_aud.add_argument("--baseline", help="Optional baseline .pptx for Before/After diff")
    p_aud.add_argument("--width", type=int, default=1600, help="PNG render width px")
    p_aud.add_argument("--re-render-baseline", action="store_true")
    p_aud.add_argument("--note", help="Summary note shown in Studio header")

    p_export = sub.add_parser("export", help="Publish the latest audited working copy to OUTPUT")
    p_export.add_argument("pptx")
    p_export.add_argument("--name", help="Output filename")
    p_export.add_argument("--content-edits", action="store_true", help="Allow edits beyond run text, keep masters/layouts/themes protected")
    p_export.add_argument("--reviewed-warnings", action="store_true", help="Confirm manual review of new warnings")

    sub.add_parser("live-status", help="Check live Microsoft PowerPoint status & open presentations")

    p_lsel = sub.add_parser("live-selection", help="Read current user selection in live PowerPoint")
    p_lsel.add_argument("--pptx", help="Optional presentation path filter")

    p_lopen = sub.add_parser("live-open", help="Open presentation in visible interactive PowerPoint window")
    p_lopen.add_argument("pptx", help="Path to .pptx")
    p_lopen.add_argument("--slide", type=int, default=1, help="1-based slide number to focus")
    p_lopen.add_argument("--dock", default="right", choices=["right", "left", "maximized", "none"])
    p_lopen.add_argument("--reload", action="store_true", help="Reload from disk if already open")

    p_lapply = sub.add_parser("live-apply", help="Apply real-time COM edits directly to live PowerPoint window")
    p_lapply.add_argument("--ops", required=True, help="JSON string, JSON file path, or '-'")
    p_lapply.add_argument("--pptx", help="Optional presentation path")
    p_lapply.add_argument("--no-save", action="store_true")

    p_lclose = sub.add_parser("live-close", help="Close presentation in live PowerPoint")
    p_lclose.add_argument("pptx", help="Path to .pptx")
    p_lclose.add_argument("--discard", action="store_true")

    sub.add_parser("check")
    sub.add_parser("folders")
    p_aud.add_argument("--structure-only", action="store_true")
    p_export.add_argument("--draft", action="store_true")
    p_val = sub.add_parser("validate", help="Check package relationships and Open XML SDK schema")
    p_val.add_argument("pptx")
    p_val.add_argument("--baseline", help="Only fail for new SDK violations compared with this file")

    args = parser.parse_args()
    cmd = args.command

    if cmd == "check":
        from engine.check import check
        print(json.dumps(check(WORKSPACE_ROOT), ensure_ascii=False, indent=2))
        return 0
    if cmd == "folders":
        print(json.dumps(dict(zip(["input", "output"], map(str, folders(WORKSPACE_ROOT)))), ensure_ascii=False))
        return 0
    if cmd == "inspect":
        res = inspect_deck(args.pptx)
        if args.out:
            with Path(args.out).open("x", encoding="utf-8") as stream:
                json.dump(res, stream, ensure_ascii=False, indent=2)
            print(json.dumps({"status": "ok", "saved_to": str(Path(args.out).resolve()), "slide_count": res["slide_count"]}, ensure_ascii=False))
        else:
            print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if cmd == "prepare":
        if args.design and args.pptx:
            parser.error("Choose either a source presentation or --design")
        if not args.pptx and not args.design:
            candidates = sorted(p for p in folders(WORKSPACE_ROOT)[0].glob("*")
                                if p.is_file() and p.suffix.lower() in {".pptx", ".potx"}
                                and not p.name.startswith("~$"))
            if len(candidates) != 1:
                parser.error(f"Specify a template path. Found {len(candidates)} in input/: {[p.name for p in candidates]}")
            args.pptx = candidates[0]
        folder = WORKSPACE_ROOT / "workspace" / "working"
        if args.design:
            copies = prepare_original(_load_json_arg(args.design), folder, args.name)
        else:
            copies = create_working_copy(args.pptx, folder, args.name)
        if args.audit:
            aud = audit_and_sync_studio(
                copies["working_path"],
                WORKSPACE_ROOT,
                baseline_pptx=copies["baseline_path"],
                re_render_baseline=True,
                summary_note="새 발표 자료 첫 시안 검수" if args.design else "원본 템플릿 기준선(Baseline) 로드 및 초기 검수 완료",
            )
            copies["audit"] = aud
        print(json.dumps(copies, ensure_ascii=False, indent=2))
        return 1 if args.audit and not copies["audit"]["validation"]["valid"] else 0

    if cmd == "apply-ops":
        ops_payload = _load_json_arg(args.ops)
        ops_list = ops_payload["ops"] if isinstance(ops_payload, dict) and "ops" in ops_payload else ops_payload
        res = apply_ooxml_ops(require_working(args.pptx), ops_list, require_working(args.out) if args.out else None)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["validation"]["valid"] else 1

    if cmd == "audit":
        baseline = args.baseline
        if not baseline:
            candidate = Path(args.pptx).resolve().with_name(
                Path(args.pptx).name.replace(".working.pptx", ".baseline.pptx")
            )
            if candidate.exists() and candidate != Path(args.pptx).resolve():
                baseline = str(candidate)
        res = audit_and_sync_studio(
            args.pptx,
            WORKSPACE_ROOT,
            baseline_pptx=baseline,
            width_px=args.width,
            re_render_baseline=args.re_render_baseline,
            summary_note=args.note, structure_only=args.structure_only,
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["validation"]["valid"] else 1

    if cmd == "export":
        try:
            res = export_audited(args.pptx, WORKSPACE_ROOT, args.name, args.content_edits, args.reviewed_warnings, args.draft)
        except (ValueError, OSError) as exc:
            parser.error(str(exc))
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if cmd == "live-status":
        print(json.dumps(get_live_status(), ensure_ascii=False, indent=2))
        return 0

    if cmd == "live-selection":
        print(json.dumps(get_live_selection(args.pptx), ensure_ascii=False, indent=2))
        return 0

    if cmd == "live-open":
        res = open_live_presentation(args.pptx, args.slide, args.dock, args.reload)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if cmd == "live-apply":
        ops_payload = _load_json_arg(args.ops)
        ops_list = ops_payload["ops"] if isinstance(ops_payload, dict) and "ops" in ops_payload else ops_payload
        res = apply_live_com_ops(ops_list, args.pptx, auto_save=not args.no_save)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if cmd == "live-close":
        res = close_live_presentation(args.pptx, save_changes=not args.discard)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if cmd == "validate":
        res = validate_with_sdk(Path(args.pptx), Path(args.baseline) if args.baseline else None)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["valid"] else 1

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
