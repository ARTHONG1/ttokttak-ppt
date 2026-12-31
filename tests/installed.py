"""Acceptance test for a disposable --test-root only. Run from the checkout."""
import json
from pathlib import Path
import subprocess
import sys
import tomllib
import unittest

home = Path(sys.argv[1]).resolve()
app = home / ".ttokttak-ppt"
assert Path(sys.executable).resolve().is_relative_to(app)
sys.path.insert(0, str(app))
from engine.create_sample_template import build_sample_template
from engine.delivery import file_digest
from engine.paths import folders


def cli(*args, success=True):
    result = subprocess.run([sys.executable, "-I", "-X", "utf8", app / "engine/cli.py", *args],
                            encoding="utf-8", capture_output=True)
    if not success:
        assert result.returncode, "Expected refusal"
        return
    if result.returncode:
        raise RuntimeError(result.stderr + result.stdout[:800])
    return json.loads(result.stdout)


if __name__ == "__main__":
    standalone = "--cli" in sys.argv
    if not standalone:
        config = home / ".codex/config.toml"
        old = config.read_bytes()
        server = tomllib.loads(old.decode("utf-8-sig"))["mcp_servers"]["ttokttak-ppt"]
        assert Path(server["command"]).resolve() == Path(sys.executable).resolve()
        assert Path(server["args"][-1]).is_file()
        assert (home / ".agents/skills/ttokttak-ppt/SKILL.md").is_file()
    input_dir, output = folders(app)
    desktop = home / ("바탕화면" if "--xdg" in sys.argv else "Desktop")
    if standalone:
        desktop = home
    assert input_dir == desktop / "PPT 편집/INPUT"
    assert output == desktop / "PPT 편집/OUTPUT"
    assert not any(input_dir.iterdir()) and not any(output.iterdir())
    src = build_sample_template(input_dir / "테스트 양식.pptx")
    original = file_digest(src)
    duplicate = subprocess.run([sys.executable, "-I", "-X", "utf8", "setup/install.py", "--test-root", home],
                               capture_output=True, encoding="utf-8")
    assert duplicate.returncode and "기존 항목" in duplicate.stderr
    assert standalone or config.read_bytes() == old
    pair = cli("prepare")
    ops = json.dumps([dict(op="replace_text", slide=2, find="사업 부문", replace="사업 종류", expected_count=1)])
    work = pair["working_path"]
    cli("apply-ops", src, "--ops", ops, success=False)
    cli("apply-ops", work, "--ops", ops)
    report = cli("audit", work, "--structure-only")
    assert report["validation"]["valid"] and report["render_mode"] == "structure-only"
    assert report["validation"]["openxml_sdk"]["total"] == 0
    cli("export", work, success=False)
    first = Path(cli("export", work, "--draft")["output_path"])
    second = Path(cli("export", work, "--draft")["output_path"])
    assert first.parent == output and first != second and first.is_file() and second.is_file()
    assert "화면미검수" in first.name and original == file_digest(src)
    if sys.platform == "linux":
        from engine.platform_ppt import get_live_status
        from PIL import Image, ImageChops
        from unittest.mock import patch
        from engine.platform_ppt import render_deck_via_powerpoint

        assert get_live_status()["libreoffice"]
        with patch("engine.platform_ppt._office", return_value=None):
            with unittest.TestCase().assertRaisesRegex(RuntimeError, "LibreOffice Impress"):
                render_deck_via_powerpoint(work, app / "work/absent")

        check = cli("check")
        assert check["render_mode"] == "LibreOffice Impress PDF", check
        assert check["sdk"] == "OK" and check["cli_only"] == standalone
        assert (check["mcp_tools"] == 0 if standalone else check["mcp_tools"] >= 8)
        report = cli("audit", work, "--width", "1280")
        assert report["render_mode"] == "LibreOffice Impress PDF" and report["slide_count"] == 3
        assert report["validation"]["valid"] and not report["template_diff"]["non_text_changes"]
        after = Path(report["after_dir"])
        for n in (1, 2, 3):
            name = f"slide_{n:02d}.png"
            with Image.open(after / name) as img, Image.open(after.parent / "before" / name) as base:
                assert 1279 <= img.width <= 1281 and len(img.convert("L").getcolors()) > 20
                changed = ImageChops.difference(img.convert("RGB"), base.convert("RGB")).getbbox()
                assert bool(changed) == (n == 2), (n, changed)
        final = Path(cli("export", work)["output_path"])
        assert final.parent == output and final.name == src.name
        assert file_digest(final) == file_digest(Path(work)) and file_digest(src) == original
        print("PASS: Linux, isolated LibreOffice, before/after PNGs and full export", flush=True)
    if sys.platform == "darwin":
        import pypdfium2
        from engine.platform_ppt import get_live_status
        assert not get_live_status()["live_com"]
    print("PASS: installation, collision, original protection, draft and versioned OUTPUT", flush=True)
    suite = unittest.defaultTestLoader.discover(str(Path(__file__).resolve().parent))
    raise SystemExit(not unittest.TextTestRunner(verbosity=2).run(suite).wasSuccessful())
