"""Build the platform-specific Open XML validator locally."""
from __future__ import annotations

import hashlib
import io
import json
import os
import sys
import tarfile
import subprocess
import tempfile
import urllib.request
import zipfile
from collections import Counter
from pathlib import Path

VERSION = "3.5.1"
PACKAGES = {
    "DocumentFormat.OpenXml": "71375a11a53eeb554005477ce6ca127909aebed474900e92298360b49a68307f",
    "DocumentFormat.OpenXml.Framework": "d317d974986a90d8f6de1832a48fb1052d771ea475a37a2f4e3be85c497fa9c5",
}
SOURCE = Path(__file__).with_name("OpenXmlCheck.cs")
HOME = SOURCE.resolve().parents[1] / ".venv" / "openxml" / VERSION


def ensure_validator() -> Path:
    key = hashlib.sha256(SOURCE.read_bytes()).hexdigest()[:16]
    if sys.platform in ("darwin", "linux"):
        from .unix_validator import build
        return build(HOME, SOURCE, key, PACKAGES, VERSION)
    exe = HOME / key / "OpenXmlCheck.exe"
    if exe.is_file() and all(exe.with_name(name + ".dll").is_file() for name in PACKAGES):
        return exe
    compiler = Path(os.environ["WINDIR"]) / "Microsoft.NET/Framework64/v4.0.30319/csc.exe"
    HOME.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=HOME, ignore_cleanup_errors=True) as tmp:
        stage = Path(tmp)
        references = []
        for name, digest in PACKAGES.items():
            filename = name.lower() + "." + VERSION + ".nupkg"
            cache = HOME / filename
            if cache.is_file() and hashlib.sha256(cache.read_bytes()).hexdigest() == digest:
                data = cache.read_bytes()
            else:
                url = f"https://api.nuget.org/v3-flatcontainer/{name.lower()}/{VERSION}/{filename}"
                with urllib.request.urlopen(url, timeout=45) as response:
                    data = response.read()
                if hashlib.sha256(data).hexdigest() != digest:
                    raise ValueError("Unexpected NuGet package hash: " + name)
                (stage / filename).write_bytes(data)
                (stage / filename).replace(cache)
            with zipfile.ZipFile(io.BytesIO(data)) as package:
                dll = name + ".dll"
                (stage / dll).write_bytes(package.read("lib/net46/" + dll))
                references.append("/reference:" + dll)
        result = subprocess.run([compiler, "/nologo", "/utf8output", "/reference:System.Web.Extensions.dll",
                                 "/reference:" + str(compiler.parent / "WPF/WindowsBase.dll"),
                                 *references, str(SOURCE.resolve())],
                                cwd=stage, capture_output=True, encoding="utf-8", timeout=60)
        if result.returncode:
            raise RuntimeError(result.stdout + result.stderr)
        exe.parent.mkdir(exist_ok=True)
        for artifact in [*(name + ".dll" for name in PACKAGES), exe.name]:
            (stage / artifact).replace(exe.parent / artifact)
    return exe


def compare_errors(current: list[dict], previous: list[dict]) -> dict:
    def signature(item):
        return tuple(item[k] for k in ("id", "part", "xpath", "description"))

    counts = Counter(signature(item) for item in previous)
    new = []
    for item in current:
        key = signature(item)
        if counts[key]:
            counts[key] -= 1
        else:
            new.append(item)
    return {"version": VERSION, "target": "Microsoft365", "completed": True,
            "baseline_count": len(previous), "total": len(current), "errors": current,
            "new_errors": new, "resolved_count": sum(counts.values())}


def validate_schema(path: Path, baseline: Path | None = None) -> dict:
    try:
        files = [path] + ([baseline] if baseline else [])
        checker = ensure_validator()
        cmd = [checker]
        env = None
        if sys.platform in ("darwin", "linux"):
            from .unix_validator import SDK, validator_env
            env = validator_env()
            cmd.insert(0, HOME / SDK / "dotnet")
        result = subprocess.run([*cmd, *files], env=env, encoding="utf-8", capture_output=True, timeout=120)
        if result.returncode:
            raise RuntimeError(result.stderr.strip() or f"exit {result.returncode}")
        reports = [json.loads(line) for line in result.stdout.split("\n") if line.strip()]
        if len(reports) != len(files):
            raise ValueError("Incomplete validator output")
        return compare_errors(reports[0], reports[1] if baseline else [])
    except (OSError, ValueError, RuntimeError, subprocess.SubprocessError, zipfile.BadZipFile, tarfile.TarError) as exc:
        return {"version": VERSION, "completed": False, "failure": str(exc), "new_errors": []}
