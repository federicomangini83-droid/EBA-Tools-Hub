[CmdletBinding()]
param([string]$Python = "python", [string]$Version)

$ErrorActionPreference = "Stop"
$toolRoot = Split-Path $PSScriptRoot -Parent
$build = Join-Path $PSScriptRoot ".build"
$dist = Join-Path $PSScriptRoot "dist"
$projectVersion = (Get-Content -LiteralPath (Join-Path $PSScriptRoot "VERSION") -Raw).Trim()
if (!$Version) { $Version = $projectVersion }

function Check-Exit($step) {
    if ($LASTEXITCODE -ne 0) { throw "$step failed (exit code $LASTEXITCODE)" }
}

function Get-VerifiedFile($url, $path, $expected) {
    if (!(Test-Path -LiteralPath $path)) {
        & curl.exe --fail --location --silent --show-error --retry 2 --max-time 150 --output "$path.part" $url
        Check-Exit "Downloading $url"
        if ((Get-FileHash -LiteralPath "$path.part" -Algorithm SHA256).Hash -ne $expected) {
            throw "SHA-256 mismatch: $path.part"
        }
        Move-Item -LiteralPath "$path.part" -Destination $path
    } elseif ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ne $expected) {
        throw "SHA-256 mismatch: $path"
    }
}

$bytecode = $env:PYTHONDONTWRITEBYTECODE
Push-Location $toolRoot
try {
    $env:PYTHONDONTWRITEBYTECODE = "1"
    if ($env:OS -ne "Windows_NT") { throw "Build the Windows installer on Windows." }
    & $Python -c "import platform,sys,tkinter; sys.exit(0 if platform.machine()=='AMD64' and sys.maxsize>2**32 and sys.version_info[:2]==(3,14) else 1)"
    Check-Exit "Checking for 64-bit CPython 3.14 with Tcl/Tk"
    if ($projectVersion -notmatch '^\d+\.\d+\.\d+$') {
        throw "VERSION must use the X.Y.Z format."
    }
    if ($Version -cne $projectVersion) {
        throw "Requested version '$Version' must match VERSION '$projectVersion'."
    }

    New-Item -ItemType Directory -Force -Path $build,$dist | Out-Null
    $venv = Join-Path $build "venv"
    $py = Join-Path $venv "Scripts\python.exe"
    if (!(Test-Path -LiteralPath $py)) {
        & $Python -m venv $venv
        Check-Exit "Creating the build environment"
    }

    & $py -B -m pip --disable-pip-version-check install --only-binary=:all: -q `
        -r "$toolRoot\python\requirements.txt" -r "$PSScriptRoot\requirements-build.txt"
    Check-Exit "Installing build dependencies"

    & $py -B -m unittest discover -s "$toolRoot\python" -p "test_*.py" -v
    Check-Exit "Running processor tests"

    $bundle = Join-Path $build "bundle"
    & $py -B -m PyInstaller --noconfirm --clean --onefile --windowed --noupx `
        --name FlatDataModelCreator --paths "$toolRoot\python" `
        --workpath "$build\pyinstaller" --specpath $build --distpath $bundle `
        "$PSScriptRoot\launcher.py"
    Check-Exit "Building the desktop executable"

    $exe = Join-Path $bundle "FlatDataModelCreator.exe"
    & $exe --self-test
    Check-Exit "Testing the bundled executable"

    $nsisVersion = "3.12"
    $nsisHash = "56581f90db321581c5381193d796fffcf2d24b2f8fed2160a6c6a3baa67f2c4f"
    $tools = New-Item -ItemType Directory -Force -Path (Join-Path $build "tools")
    $nsisZip = Join-Path $tools.FullName "nsis-$nsisVersion.zip"
    Get-VerifiedFile `
        "https://downloads.sourceforge.net/project/nsis/NSIS%203/$nsisVersion/nsis-$nsisVersion.zip" `
        $nsisZip $nsisHash
    Expand-Archive -LiteralPath $nsisZip -DestinationPath $tools.FullName -Force
    $nsis = Join-Path $tools.FullName "nsis-$nsisVersion"

    & $py -B "$PSScriptRoot\notices.py" (Join-Path $nsis "COPYING") `
        (Join-Path $bundle "THIRD-PARTY-NOTICES.txt")
    Check-Exit "Collecting third-party notices"

    $setup = Join-Path $dist "FlatDataModelCreator-$Version-windows-x64-Setup.exe"
    & (Join-Path $nsis "makensis.exe") /V2 "/DAPP_VERSION=$Version" `
        "/DBUNDLE=$bundle" "/DARTIFACT=$setup" "$PSScriptRoot\setup.nsi"
    Check-Exit "Building the Windows installer"

    $sha = (Get-FileHash -LiteralPath $setup -Algorithm SHA256).Hash.ToLowerInvariant()
    "$sha  $(Split-Path $setup -Leaf)" |
        Set-Content -LiteralPath "$setup.sha256" -Encoding ascii
    $stableSetup = Join-Path $dist "FlatDataModelCreator-windows-x64-Setup.exe"
    Copy-Item -LiteralPath $setup -Destination $stableSetup -Force
    $stableSha = (Get-FileHash -LiteralPath $stableSetup -Algorithm SHA256).Hash.ToLowerInvariant()
    "$stableSha  $(Split-Path $stableSetup -Leaf)" |
        Set-Content -LiteralPath "$stableSetup.sha256" -Encoding ascii
    Write-Output "Installer: $setup`nStable installer: $stableSetup`nSHA-256: $sha"
} finally {
    $env:PYTHONDONTWRITEBYTECODE = $bytecode
    Pop-Location
}
