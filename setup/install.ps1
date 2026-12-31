param([ValidateSet("codex","claude")][string]$Agent="codex",[string]$TestRoot="")
$ErrorActionPreference = "Stop"
if (-not [Environment]::Is64BitOperatingSystem -or $env:PROCESSOR_ARCHITECTURE -eq "ARM64") { throw "Requires Windows x64" }
$desktop = [Environment]::GetFolderPath("DesktopDirectory")
$base = [IO.Path]::GetTempPath()
$tmp = Join-Path $base ("ttokttak-" + [Guid]::NewGuid().ToString("N"))
New-Item -Path $tmp -ItemType Directory | Out-Null
try {
    $zip = Join-Path $tmp "python.zip"
    curl.exe --fail --location --silent --show-error --retry 2 -o $zip "https://www.python.org/ftp/python/3.14.11/python-3.14.11-embed-amd64.zip"
    if ($LASTEXITCODE -ne 0 -or [BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash([IO.File]::ReadAllBytes($zip))).Replace('-','') -ne "52B9775FE08EB7344068FB2EA161482CD78FDCCBBE921603271CD60AAAEC5964") { throw "Python download or checksum failed" }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $runtime = Join-Path $tmp "python"
    [IO.Compression.ZipFile]::ExtractToDirectory($zip, $runtime)
    Set-Content -Encoding Ascii -LiteralPath (Join-Path $runtime "python314._pth") -Value @("python314.zip",".","Lib\site-packages","import site")
    $options = @("--desktop",$desktop,"--agent",$Agent)
    if ($TestRoot) { $options += @("--test-root",$TestRoot) }
    & (Join-Path $runtime "python.exe") -X utf8 (Join-Path $PSScriptRoot "install.py") @options
    if ($LASTEXITCODE -ne 0) { throw "Installation stopped. See message above." }
} finally {
    $actual = (Resolve-Path -LiteralPath $tmp).Path
    if ((Split-Path -Parent $actual) -eq $base.TrimEnd('\') -and (Split-Path -Leaf $actual) -match '^ttokttak-[0-9a-f]{32}$') {
        Remove-Item -LiteralPath $actual -Recurse -Force
    }
}
