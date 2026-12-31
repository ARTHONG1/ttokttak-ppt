"""Private .NET SDK and pinned NuGet references for the macOS validator."""
import hashlib
import os
import platform
import shutil
import subprocess
import tarfile
import tempfile
import urllib.request
import zipfile
from pathlib import Path

SDK = "10.0.405"
DIGESTS = {
    "arm64": "4930fde3d05c805ea811953d18fdad639dc5b06d865a24a5cbfa19552ec136b5cd30795d73c9cac5df4ec7e3f8c9236df154d2edb3ee3adbee0156f674cf4543",
    "x64": "7bfabbb3225bf94932bbc22e2bd736b4198c4411845de25e0f20c890acc018d3748932e243110a378d328e4fef46869e484d74078b180fbf596f5ded22db77e5",
}


def fetch(url, dest, digest, algo="sha256"):
    with urllib.request.urlopen(url, timeout=120) as stream, dest.open("xb") as out:
        shutil.copyfileobj(stream, out)
    with dest.open("rb") as data:
        if hashlib.file_digest(data, algo).hexdigest() != digest:
            raise ValueError("Checksum failed: " + dest.name)


def build(home, source, key, packages, version):
    dotnet = home / SDK / "dotnet"
    target = home / key / "OpenXmlCheck.dll"
    if dotnet.exists() and target.exists():
        return target
    home.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=home) as temp:
        stage = Path(temp)
        if not dotnet.exists():
            arch = "arm64" if platform.machine() == "arm64" else "x64"
            url = f"https://builds.dotnet.microsoft.com/dotnet/Sdk/{SDK}/dotnet-sdk-{SDK}-osx-{arch}.tar.gz"
            fetch(url, stage / "sdk.tgz", DIGESTS[arch], "sha512")
            with tarfile.open(stage / "sdk.tgz") as archive:
                archive.extractall(stage / "sdk", filter="data")
            (stage / "sdk").rename(dotnet.parent)
        refs = []
        for name, digest in {**packages, "System.IO.Packaging":
                "d75d169bff3840871dfd41f1141bfdd6c6a319a2a53620bdef69106be084f5e9"}.items():
            v = "10.0.2" if name == "System.IO.Packaging" else version
            url = f"https://api.nuget.org/v3-flatcontainer/{name.lower()}/{v}/{name.lower()}.{v}.nupkg"
            package = stage / (name + ".nupkg")
            fetch(url, package, digest)
            with zipfile.ZipFile(package) as archive:
                (stage / (name + ".dll")).write_bytes(archive.read(f"lib/net10.0/{name}.dll"))
            refs.append(f'<Reference Include="{name}"><HintPath>{name}.dll</HintPath></Reference>')
        shutil.copyfile(source, stage / source.name)
        (stage / "offline").mkdir()
        (stage / "OpenXmlCheck.csproj").write_text(
            '<Project Sdk="Microsoft.NET.Sdk"><PropertyGroup><OutputType>Exe</OutputType>'
            '<TargetFramework>net10.0</TargetFramework><UseAppHost>false</UseAppHost>'
            '<RestoreSources>$(MSBuildProjectDirectory)/offline</RestoreSources>'
            '<NuGetAudit>false</NuGetAudit></PropertyGroup><ItemGroup>'
            + "".join(refs) + '</ItemGroup></Project>')
        env = dict(os.environ, DOTNET_ROOT=str(dotnet.parent), DOTNET_CLI_HOME=temp, NUGET_PACKAGES=str(stage/"cache"),
                   DOTNET_CLI_TELEMETRY_OPTOUT="1", DOTNET_NOLOGO="1", DOTNET_GENERATE_ASPNET_CERTIFICATE="false")
        result = subprocess.run([dotnet, "build", "--disable-build-servers", "-o", "out"], cwd=stage,
                                env=env, capture_output=True, text=True, timeout=180)
        if result.returncode:
            raise RuntimeError(result.stdout + result.stderr)
        (stage / "out").rename(target.parent)
        return target
