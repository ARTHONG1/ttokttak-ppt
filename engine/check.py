"""Run an end-to-end check without touching any user document or active audit."""
import json
import subprocess
import sys
import tempfile
from threading import Timer
from pathlib import Path

from .audit_and_studio import audit_and_sync_studio
from .delivery import export_audited, file_digest
from .ooxml_engine import apply_ooxml_ops, inspect_deck, create_working_copy
from .original import prepare_original
from .paths import folders


def mcp_check(app):
    requests = [
        {"id": 1, "method": "initialize", "params": {"protocolVersion": "2025-06-18",
         "capabilities": {}, "clientInfo": {"name": "check", "version": "1"}}},
        {"method": "notifications/initialized"},
        {"id": 2, "method": "tools/list", "params": {}}
    ]
    # Wait for each response before sending the next request or closing stdin.
    cmd = [sys.executable, "-I", "-X", "utf8", app / "mcp/ppt_studio_mcp.py"]
    with tempfile.TemporaryFile() as log, subprocess.Popen(
            cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=log,
            text=True, encoding="utf8") as proc:
        timer = Timer(60, proc.kill)
        timer.start()
        try:
            for request in requests:
                proc.stdin.write(json.dumps(dict(request, jsonrpc="2.0")) + "\n")
                proc.stdin.flush()
                if "id" not in request:
                    continue
                while True:
                    line = proc.stdout.readline()
                    if not line:
                        log.seek(0)
                        raise RuntimeError("MCP stopped before " + request["method"] + ": "
                                           + log.read().decode("utf-8", "replace")[-1000:])
                    message = json.loads(line)
                    if message.get("id") == request["id"]:
                        if "error" in message:
                            raise RuntimeError(str(message["error"]))
                        break
            tools = {item["name"] for item in message["result"]["tools"]}
            if not {"deck_folders", "deck_create_original", "deck_export_audited"}.issubset(tools):
                raise RuntimeError("Incomplete MCP tool list")
            return len(tools)
        finally:
            proc.stdin.close()
            try:
                proc.wait(timeout=5)
            except subprocess.TimeoutExpired:
                proc.kill()
                proc.wait()
            timer.cancel()


def check(app):
    settings = json.loads((app / "settings.json").read_text("utf8")) if (app / "settings.json").exists() else {}
    cli = settings.get("cli_only", False)
    result = {"cli_only": cli, "mcp_tools": 0 if cli else mcp_check(app), "folders": list(map(str, folders(app)))}
    (app / "work").mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory(dir=app / "work") as tmp:
        root = Path(tmp).resolve()
        font = {"win32": "맑은 고딕", "darwin": "Apple SD Gothic Neo", "linux": "Noto Sans CJK KR"}[sys.platform]
        design = {"title": "검사", "font": font,
                  "slides": [{"items": [
                      dict(type="text", box=[45, 25, 850, 66], text="이번 주 참여 현황", size=32),
                      dict(type="chart", kind="column", box=[40, 120, 500, 320], categories=["월", "화"],
                           series=[dict(name="참여", values=[5, 9], color="336699")]),
                      dict(type="table", box=[590, 150, 300, 180], rows=[["요일", "참여"], ["월", "5"], ["화", "9"]])
                  ]}]}
        src = Path(prepare_original(design, root / "new")["working_path"])
        before = file_digest(src)
        pair = create_working_copy(src, root / "workspace/working", "양식")
        work, base = Path(pair["working_path"]), Path(pair["baseline_path"])
        apply_ooxml_ops(work, [dict(op="replace_text", find="이번 주", replace="지난주", expected_count=1)])
        if file_digest(src) != before or file_digest(base) != before or "지난주" not in inspect_deck(work)["slides"][0]["shapes"][0]["text"]:
            raise RuntimeError("원본 보존 또는 한글 수정 실패")
        try:
            audit = audit_and_sync_studio(work, root, base)
        except Exception as exc:
            result["render_error"] = str(exc)[:500]
            audit = audit_and_sync_studio(work, root, base, structure_only=True)
        if not audit["validation"]["valid"]:
            raise RuntimeError(str(audit["validation"]["errors"][:4]))
        result.update(render_mode=audit["render_mode"], sdk="OK", text=audit["audit"]["native_text"])
        if sys.platform != "linux":
            result["powerpoint"] = audit["render_mode"]
        export_audited(work, root, draft=audit["render_mode"] == "structure-only")
        result["create_edit_export"] = "OK"
    return result
