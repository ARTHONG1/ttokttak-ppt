"""Compare a template pair and publish only the audited file."""
from __future__ import annotations

import hashlib
import json
import re
import shutil
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

from .ooxml_engine import NS


def file_digest(path: Path) -> str:
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def _slide_without_text(raw: bytes) -> bytes:
    root = etree.fromstring(raw)
    for node in root.findall(".//a:p/a:r/a:t", NS):
        node.text = ""
    return etree.tostring(root, method="c14n")


def _normalized_xml(name: str, raw: bytes) -> bytes:
    node = etree.fromstring(raw)
    if name.endswith(".rels"):
        node[:] = sorted(node, key=lambda rel: rel.get("Id", ""))
    return etree.tostring(node, method="c14n")


def compare_template(baseline: Path, working: Path) -> dict:
    changed, non_text, protected_changes = [], [], []
    protected = ("ppt/theme/", "ppt/slideMasters/", "ppt/slideLayouts/", "ppt/fonts/",
                 "ppt/tableStyles.xml", "ppt/notesMasters/", "ppt/handoutMasters/")
    with zipfile.ZipFile(baseline) as a, zipfile.ZipFile(working) as b:
        names_a, names_b = set(a.namelist()), set(b.namelist())
        if len(names_a) != len(a.infolist()) or len(names_b) != len(b.infolist()):
            raise ValueError("Duplicate package parts")
        for name in sorted(names_a | names_b):
            if name in names_a and name in names_b:
                with a.open(name) as left, b.open(name) as right:
                    if hashlib.file_digest(left, "sha256").digest() == hashlib.file_digest(right, "sha256").digest():
                        continue
                if re.fullmatch(r"ppt/slides/slide\d+\.xml", name):
                    if _slide_without_text(a.read(name)) == _slide_without_text(b.read(name)):
                        changed.append(name)
                        continue
            # Mixed edits may initialize a notes master or reserialize equivalent
            # XML. Check the existing master parts without treating either as loss.
            if name in names_a and name.startswith(protected):
                if (name not in names_b or not name.endswith((".xml", ".rels"))
                        or _normalized_xml(name, a.read(name)) != _normalized_xml(name, b.read(name))):
                    protected_changes.append(name)
            changed.append(name)
            non_text.append(name)
    return {"changed_parts": changed, "non_text_changes": non_text,
            "protected_changes": protected_changes}


def export_audited(working: str | Path, root: Path, name: str | None = None,
                   content_edits: bool = False, reviewed_warnings: bool = False, draft: bool = False) -> dict:
    path = Path(working).resolve()
    suffix = ".working.pptx"
    if path.parent != (root / "workspace/working").resolve() or not path.name.endswith(suffix):
        raise ValueError("Export requires a prepared workspace/working/*.working.pptx")
    stem = path.name.removesuffix(suffix)
    baseline = path.with_name(stem + ".baseline.pptx")
    manifest = json.loads((root / "work/studio-manifest.json").read_text(encoding="utf-8"))
    deck = manifest["deck"]
    for key, file in [("working", path), ("baseline", baseline)]:
        if (str(file) != deck.get(key + "_path") or not file.is_file()
                or file_digest(file) != deck.get(key + "_sha256")):
            raise ValueError("File differs from the latest audit. Run audit on this pair again.")
    schema = manifest["validation"].get("openxml_sdk", {})
    if not schema.get("completed") or "native_text" not in manifest["audit"]:
        raise ValueError("Run audit with Open XML SDK and layout checks before export")
    if schema["new_errors"] or not manifest["validation"]["valid"] or manifest["audit"]["error_count"]:
        raise ValueError("Resolve validation errors before export")
    if manifest["audit"]["new_issues"] and not reviewed_warnings:
        raise ValueError("Review new warnings and rendered images before using --reviewed-warnings")
    diff = manifest["template_diff"]
    blocked = diff["protected_changes"] if content_edits else diff["non_text_changes"]
    if blocked:
        raise ValueError(f"Unexpected template changes: {blocked[:10]}")

    filename = name or stem
    if filename.lower().endswith(".pptx"):
        filename = filename[:-5]
    if not filename.strip() or Path(filename).name != filename or ":" in filename:
        raise ValueError("Choose a filename without a path")
    from .paths import folders
    if manifest.get("render_mode") == "structure-only" and not draft:
        raise ValueError("No rendered preview. Use --draft only for a clearly labelled draft.")
    if draft:
        filename += "_화면미검수"
    output = folders(root)[1]
    output.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=output) as stage:
        tmp = Path(stage) / "checked.pptx"
        shutil.copyfile(path, tmp)
        if file_digest(tmp) != deck["working_sha256"]:
            raise ValueError("File changed during export")
        version = 1
        while True:
            target = output / (filename + (f"_v{version}" if version > 1 else "") + ".pptx")
            try:
                # A hard link publishes the complete copy atomically without replacing any file.
                target.hardlink_to(tmp)
                break
            except FileExistsError:
                version += 1
    return {"output_path": str(target), "sha256": deck["working_sha256"],
            "existing_schema_errors": schema["total"], "native_text": manifest["audit"]["native_text"],
            "warning_count": manifest["audit"]["warning_count"],
            "new_warning_count": len(manifest["audit"]["new_issues"]), "template_diff": diff}
