"""Private, download-only Debian 13 Impress installation for disposable workspaces."""
import os
from pathlib import Path
import platform
import shutil
import subprocess
import tempfile

PROGRAM = Path("usr/lib/libreoffice/program")
KEYS = Path("/usr/share/keyrings/debian-archive-keyring.gpg")


def install(app):
    if platform.freedesktop_os_release().get("VERSION_CODENAME") != "trixie":
        raise RuntimeError("전용 LibreOffice는 Debian 13 trixie에서 지원합니다.")
    if platform.machine() != "x86_64" or not KEYS.is_file():
        raise RuntimeError("Debian amd64 및 Debian 공식 저장소 키가 필요합니다.")
    for tool in ("apt-get", "dpkg-deb"):
        if not shutil.which(tool):
            raise RuntimeError(f"{tool} 명령이 없습니다.")
    print("Debian 공식 저장소에서 사용자 전용 LibreOffice 준비 중", flush=True)
    with tempfile.TemporaryDirectory(dir=app) as tmp:
        temp = Path(tmp)
        for part in ("lists/partial", "archives/partial", "empty", "log"):
            (temp / part).mkdir(parents=True)
        # Do not run system apt hooks, use third-party sources or install .deb scripts.
        (temp / "apt.conf").write_text(
            'Dir::Etc::Parts "-";\nDir::Etc::Main "-";\n', encoding="ascii")
        (temp / "sources.list").write_text(
            f"deb [signed-by={KEYS}] https://deb.debian.org/debian trixie main\n"
            f"deb [signed-by={KEYS}] https://deb.debian.org/debian-security trixie-security main\n")
        shutil.copyfile("/var/lib/dpkg/status", temp / "status")
        opts = {"Dir::Etc::sourcelist": "sources.list", "Dir::Etc::sourceparts": "empty",
                "Dir::State": ".", "Dir::State::lists": "lists", "Dir::State::status": "status",
                "Dir::Cache": ".", "Dir::Cache::archives": "archives", "Dir::Log": "log"}
        cmd = ["apt-get", "-q", "-o", "Acquire::Languages=none", "-o", "Acquire::Retries=2",
               "-o", "Acquire::https::Timeout=35", "-o", "APT::Update::Error-Mode=any"]
        for key, part in opts.items():
            cmd.extend(["-o", f"{key}={temp / part}"])
        env = dict(os.environ, APT_CONFIG=str(temp / "apt.conf"), TMPDIR=tmp, HOME=tmp)
        packages = ["libreoffice-impress-nogui", "libreoffice-calc-nogui"]
        if not shutil.which("fc-match") or "Noto Sans CJK KR" not in subprocess.check_output(
                ["fc-match", "--format=%{family}", "Noto Sans CJK KR"], text=True):
            packages.append("fonts-noto-cjk")
        for args in (["update"], ["--no-install-recommends", "--download-only", "--no-remove",
                                   "-y", "install", *packages]):
            proc = subprocess.run(cmd + args, env=env, cwd=temp, capture_output=True, text=True, timeout=360)
            if proc.returncode:
                raise RuntimeError("Debian 다운로드 실패. " + (proc.stderr or proc.stdout)[-800:])
        office = temp / "libreoffice"
        office.mkdir()
        for deb in sorted((temp / "archives").glob("*.deb")):
            subprocess.run(["dpkg-deb", "--extract", deb, office], env=env, check=True, timeout=90)
        if not (office / PROGRAM / "soffice").is_file():
            raise RuntimeError("LibreOffice 실행 파일을 찾지 못했습니다.")
        # Debian's absolute links and registry paths must survive the final directory rename.
        for link in office.rglob("*"):
            if not link.is_symlink():
                continue
            target = link.readlink()
            if target.is_absolute():
                link.unlink()
                link.symlink_to(os.path.relpath(office / target.relative_to("/"), link.parent))
        # dpkg normally populates /etc via ucf. Link the vendor defaults locally.
        defaults = office / "usr/lib/libreoffice/share/.registry"
        registry = office / "etc/libreoffice/registry"
        registry.mkdir(parents=True, exist_ok=True)
        for source in defaults.glob("*.xcd"):
            target = registry / source.name
            if not target.exists():
                target.symlink_to(os.path.relpath(source, registry))
        if not (office / "usr/lib/libreoffice/share/registry/main.xcd").is_file():
            raise RuntimeError("LibreOffice 기본 설정을 찾지 못했습니다.")
        for name in ("fundamentalrc", "sofficerc"):
            rc = office / PROGRAM / name
            if rc.is_file() and not rc.is_symlink():
                text = rc.read_text().replace("file:///usr/lib/libreoffice", "${ORIGIN}/..")
                text = text.replace("file:///etc/libreoffice", "${ORIGIN}/../../../../etc/libreoffice")
                rc.write_text(text)
        office.rename(app / "libreoffice")


def office_env(binary, tmp):
    env = dict(os.environ, TMPDIR=str(tmp))
    if len(Path(binary).parents) < 5:
        return env
    root = Path(binary).parents[4]
    if root != Path(__file__).resolve().parents[1] / "libreoffice":
        return env
    # Restrict package library lookup to this subprocess, never the parent or the SDK.
    libs = [root / PROGRAM, root / "usr/lib/x86_64-linux-gnu", root / "usr/lib"]
    env.update(LD_LIBRARY_PATH=os.pathsep.join(map(str, libs)), HOME=str(tmp),
               XDG_CACHE_HOME=str(tmp / "cache"), XDG_CONFIG_HOME=str(tmp / "config"),
               SAL_USE_VCLPLUGIN="svp")
    from xml.etree import ElementTree as ET
    fonts = ET.Element("fontconfig")
    for directory in (Path("/usr/share/fonts"), Path("/usr/local/share/fonts"),
                      Path.home() / ".local/share/fonts", Path.home() / ".fonts", root / "usr/share/fonts"):
        ET.SubElement(fonts, "dir").text = str(directory)
    ET.SubElement(fonts, "cachedir").text = str(tmp / "fonts-cache")
    config = tmp / "fonts.conf"
    ET.ElementTree(fonts).write(config, encoding="utf-8", xml_declaration=True)
    env["FONTCONFIG_FILE"] = str(config)
    return env
