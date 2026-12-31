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
    config = home / ".codex/config.toml"
    old = config.read_bytes()
    server = tomllib.loads(old.decode("utf-8-sig"))["mcp_servers"]["ttokttak-ppt"]
    assert Path(server["command"]).resolve() == Path(sys.executable).resolve()
    assert Path(server["args"][-1]).is_file()
    assert (home / ".agents/skills/ttokttak-ppt/SKILL.md").is_file()
    input_dir, output = folders(app)
    assert input_dir == home / "Desktop/PPT 편집/INPUT"
    assert output == home / "Desktop/PPT 편집/OUTPUT"
    assert not any(input_dir.iterdir()) and not any(output.iterdir())
    src = build_sample_template(input_dir / "테스트 양식.pptx")
    original = file_digest(src)
    duplicate = subprocess.run([sys.executable, "-I", "-X", "utf8", "setup/install.py", "--test-root", home],
                               capture_output=True, encoding="utf-8")
    assert duplicate.returncode and "기존 항목" in duplicate.stderr and config.read_bytes() == old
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
    if sys.platform == "darwin":
        import pypdfium2
        from engine.platform_ppt import get_live_status
        assert not get_live_status()["live_com"]
    print("PASS: installation, collision, original protection, draft and versioned OUTPUT", flush=True)
    suite = unittest.defaultTestLoader.discover(str(app / "tests"))
    raise SystemExit(not unittest.TextTestRunner(verbosity=2).run(suite).wasSuccessful())
