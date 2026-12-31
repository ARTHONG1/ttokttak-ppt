"""Install into a fresh user directory, without a global Python or admin access."""
import argparse
from concurrent.futures import ThreadPoolExecutor
import hashlib
import json
import os
from pathlib import Path
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import tomllib
import urllib.request

SOURCE = Path(__file__).resolve().parents[1]
NAME = "ttokttak-ppt"
WINDOWS = sys.platform == "win32"
EXE = Path("python/python.exe" if WINDOWS else "python/bin/python3")


def fetch(info, directory):
    url, digest = info
    file = directory / url.rsplit("/", 1)[-1]
    if not url.startswith("https://files.pythonhosted.org/") or not file.name.endswith(".whl"):
        raise ValueError("Invalid wheel address")
    for attempt in range(3):
        try:
            with urllib.request.urlopen(url, timeout=90) as stream, file.open("wb") as out:
                shutil.copyfileobj(stream, out)
            break
        except OSError:
            if attempt == 2:
                raise
    with file.open("rb") as data:
        if hashlib.file_digest(data, "sha256").hexdigest() != digest:
            raise ValueError("Checksum failed: " + file.name)
    return file


def runtime(stage, cli):
    original = Path(sys.executable).parent if WINDOWS else Path(sys.executable).parent.parent
    dest = stage / "python"
    shutil.copytree(original, dest, symlinks=True)
    target = dest / ("Lib/site-packages" if WINDOWS else "lib/python3.14/site-packages")
    if WINDOWS:
        (dest / "python314._pth").write_text("python314.zip\n.\nLib\\site-packages\n..\nimport site\n", encoding="ascii")
    arch = "win" if WINDOWS else platform.machine()
    if sys.platform == "linux":
        arch = "linux-" + arch
    if arch not in ("win", "arm64", "x86_64", "linux-x86_64", "linux-aarch64"):
        raise ValueError("Unsupported architecture")
    lock = json.loads((SOURCE / "setup/packages.json").read_text(encoding="utf8"))
    if cli:
        # No transport, server or authentication stack is needed for the CLI.
        lock = {key: lock[key] for key in ("pip", "defusedxml", "et_xmlfile", "lxml", "numpy",
                "openpyxl", "pillow", "pypdfium2", "python_pptx", "typing_extensions", "xlsxwriter")}
    entries = [v.get("all") or v[arch] for k, v in lock.items()
               if k not in ({"pypdfium2"} if WINDOWS else {"pywin32", "colorama"})]
    print(f"{arch} · Python 패키지 {len(entries)}개 설치 및 SHA-256 확인", flush=True)
    with tempfile.TemporaryDirectory() as tmp, ThreadPoolExecutor(6) as pool:
        wheels = list(pool.map(lambda info: fetch(info, Path(tmp)), entries))
        installer = next(f for f in wheels if f.name.startswith("pip-"))
        if not WINDOWS:
            # The standalone Unix distribution already ships pip.
            wheels.remove(installer)
        code = "import sys,runpy;sys.path.insert(0,sys.argv.pop(1));runpy.run_module('pip',run_name='__main__')"
        subprocess.run([sys.executable, "-I", "-X", "utf8", "-c", code, installer, "--isolated",
                        "--disable-pip-version-check", "install", "--no-index", "--no-deps",
                        "--no-compile", "--quiet", "--target", target, *wheels], check=True, cwd=tmp)
    subprocess.run([stage / EXE, "-I", "-X", "utf8", "-m", "pip", "--isolated", "check"], check=True)


def codex_config(path, command):
    if path.is_symlink() or (path.exists() and not path.is_file()):
        raise FileExistsError(path)
    old = path.read_bytes() if path.exists() else None
    content = (old or b"").decode("utf-8-sig")
    servers = tomllib.loads(content).get("mcp_servers", {})
    if NAME in servers:
        raise FileExistsError(f"{path} · mcp_servers.{NAME}")
    quote = lambda obj: json.dumps(obj, ensure_ascii=False)
    block = (f"\n[mcp_servers.{NAME}]\ncommand = {quote(command[0])}\n"
             f"args = {quote(command[1:])}\nstartup_timeout_sec = 45\ntool_timeout_sec = 600\n")
    tomllib.loads(content + block)
    return old, block.encode("utf8")


def desktop_dir(home):
    if sys.platform != "linux":
        return home / "Desktop"
    # Read the freedesktop value as data, including paths with spaces.
    config = Path(os.getenv("XDG_CONFIG_HOME") or home / ".config")
    if not config.is_absolute():
        config = home / ".config"
    dirs = config / "user-dirs.dirs"
    if dirs.is_file():
        for line in dirs.read_text(encoding="utf-8").splitlines():
            match = re.fullmatch(r'\s*XDG_DESKTOP_DIR\s*=\s*"((?:[^"\\]|\\.)*)"\s*(?:#.*)?', line)
            if not match:
                continue
            raw = match.group(1)
            path = re.sub(r'\\(["\\$\x60])', r'\1', raw)
            if raw.startswith("$HOME/"):
                candidate = home / path[6:].lstrip("/")
            elif path.startswith("/"):
                candidate = Path(path)
            else:
                continue
            if candidate.resolve() != home.resolve():
                return candidate
    if (home / "바탕화면").is_dir() and not (home / "Desktop").exists():
        return home / "바탕화면"
    return home / "Desktop"


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--desktop", type=Path)
    parser.add_argument("--test-root", type=Path)
    parser.add_argument("--agent", choices=["codex", "claude", "cli"], default="codex")
    parser.add_argument("--workspace", type=Path)
    parser.add_argument("--portable-office", action="store_true")
    opt = parser.parse_args()
    cli = opt.agent == "cli"
    if cli and sys.platform != "linux":
        parser.error("CLI-only installation requires Linux")
    if (opt.workspace or opt.portable_office) and not cli:
        parser.error("--workspace and --portable-office require --agent cli")
    if opt.workspace and (opt.test_root or not opt.workspace.is_absolute()):
        parser.error("Specify an absolute workspace without --test-root")
    test = opt.test_root
    home = (test or opt.workspace or Path.home()).resolve()
    desktop = home / "Desktop" if test else (opt.desktop or (home if cli else desktop_dir(home)))
    if not desktop.is_absolute():
        raise ValueError("Desktop path must be absolute")
    folder = desktop / "PPT 편집"
    app = home / ".ttokttak-ppt"
    codex = opt.agent == "codex"
    skill = home / (".agents" if codex else ".claude") / "skills" / NAME
    config = (home / ".codex" if test else Path(os.getenv("CODEX_HOME") or home / ".codex").expanduser()) / "config.toml"
    command = [str(app / EXE), "-I", "-X", "utf8", str(app / "mcp/ppt_studio_mcp.py")]
    check_paths = [app, folder] if cli else [app, folder, skill]
    if codex:
        check_paths.append(config.parent / "skills" / NAME)
    collisions = [str(p) for p in check_paths if os.path.lexists(p)]
    if collisions:
        raise FileExistsError("기존 항목을 보존하고 중지했습니다.\n" + "\n".join(collisions))
    if codex:
        old, block = codex_config(config, command)
    elif not cli and not test and not shutil.which("claude"):
        raise RuntimeError("Claude Code CLI를 찾을 수 없습니다. 설치 경로를 확인하세요.")
    elif not cli and not test:
        claude_file = home / ".claude.json"
        if claude_file.exists() and NAME in json.loads(claude_file.read_text(encoding="utf8")).get("mcpServers", {}):
            raise FileExistsError("Claude MCP: " + NAME)

    home.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=home, prefix=".ppt-", ignore_cleanup_errors=True) as tmp:
        stage = Path(tmp) / "app"
        stage.mkdir()
        parts = ("engine", "tools", "references") if cli else ("engine", "mcp", "tools", "tests")
        for part in parts:
            shutil.copytree(SOURCE / part, stage / part, ignore=shutil.ignore_patterns("__pycache__", "*.pyc"))
        if cli:
            shutil.copyfile(SOURCE / "SKILL.md", stage / "SKILL.md")
            (stage / "tmp").mkdir(mode=0o700)
        runtime(stage, cli)
        if opt.portable_office and not (shutil.which("libreoffice") or shutil.which("soffice")):
            sys.path.insert(0, str(stage))
            from engine import portable_office
            try:
                portable_office.install(stage)
            except (OSError, RuntimeError, subprocess.SubprocessError) as error:
                print("화면 검수 준비 실패. 구조 검사만 진행합니다.", error, file=sys.stderr)
        (stage / "settings.json").write_text(json.dumps({"desktop_folder": str(folder), "cli_only": cli}, ensure_ascii=False), encoding="utf8")
        renderer = "LibreOffice" if sys.platform == "linux" else "PowerPoint"
        print(f"문서 생성·수정, Open XML SDK, {renderer} 점검 중", flush=True)
        subprocess.run([stage / EXE, "-I", "-X", "utf8", stage / "engine/cli.py", "check"], check=True, cwd=stage)
        if codex and (config.read_bytes() if config.exists() else None) != old:
            raise RuntimeError("설정이 변경되어 중지했습니다.")
        if WINDOWS:
            shutil.copytree(stage, app, symlinks=True)
        else:
            # Both folders are under the same home. Avoid a second SDK copy.
            app.mkdir()
            for item in stage.iterdir():
                item.rename(app / item.name)
    folder.mkdir(parents=True)
    for part in ("INPUT", "OUTPUT"):
        (folder / part).mkdir()
    if cli:
        print(f"CLI 설치 완료 · MCP 등록 생략\n{app / 'tools/ppt-studio.sh'}\n{folder / 'INPUT'}\n{folder / 'OUTPUT'}")
        return
    skill.mkdir(parents=True)
    for part in ("references", "agents"):
        shutil.copytree(SOURCE / part, skill / part)
    shutil.copyfile(SOURCE / "SKILL.md", skill / "SKILL.md")
    if codex:
        config.parent.mkdir(parents=True, exist_ok=True)
        with config.open("a+b" if old is not None else "xb") as stream:
            if old is not None:
                stream.seek(0)
                if stream.read() != old:
                    raise RuntimeError("설정이 변경되어 MCP 추가를 중지했습니다.")
            stream.write(block)
    elif not cli and not test:
        subprocess.run(["claude", "mcp", "add", "--transport", "stdio", "--scope", "user", NAME, "--", *command], check=True)
    print(f"설치 완료 · {opt.agent}\n{skill}\n{app}\n{folder / 'INPUT'}\n{folder / 'OUTPUT'}")
    print("앱을 다시 열고 새 대화에서 똑딱PPT를 요청하세요.")


if __name__ == "__main__":
    try:
        main()
    except (FileExistsError, PermissionError, tomllib.TOMLDecodeError) as exc:
        raise SystemExit(str(exc))
