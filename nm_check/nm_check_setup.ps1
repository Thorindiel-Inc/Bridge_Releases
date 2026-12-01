# N-M kontrolu (structuralcodes) - setup for one Windows user, no admin rights needed.
#
# What it does (docs/global-input/nm-check-plan.md, owner decision D8, 2026-12-01):
#   1. finds Python 3.12 or newer (py launcher or python on PATH); if none, asks and installs
#      Python 3.12 for this user with winget (owner 2026-12-01), else stops with a message;
#   2. downloads the tool files listed in files.txt from the Bridge macro feed and checks each sha256;
#   3. creates a Python environment (.venv) in the tool folder and installs requirements.lock from PyPI;
#   4. saves the tool folder where the Excel button NM_KONTROL looks for it
#      (HKCU\Software\VB and VBA Program Settings\BridgeMacros\NmCheck\Home).
# Run it again to update the tool. Started by the Excel button (N-M kontrolu) or by nm_check_setup.cmd.
#
# Options (tests): -FeedUrl only http://127.0.0.1:<port>/... or http://localhost:<port>/...;
#                  -ToolHome <folder> (default %LOCALAPPDATA%\nm_check\tool); -NoRegistry; -NoPause.
param(
    [string]$FeedUrl = "",
    [string]$ToolHome = "",
    [switch]$NoRegistry,
    [switch]$NoPause
)

$ErrorActionPreference = "Stop"
$Feed = "https://raw.githubusercontent.com/Thorindiel-Inc/Bridge_Releases/main/nm_check"
if ($FeedUrl) {
    if ($FeedUrl -notmatch '^http://(127\.0\.0\.1|localhost):\d+(/.*)?$') { throw "FeedUrl only for http://127.0.0.1 or http://localhost" }
    $Feed = $FeedUrl.TrimEnd('/')
}
if (-not $ToolHome) { $ToolHome = Join-Path $env:LOCALAPPDATA "nm_check\tool" }

function Say([string]$t) { Write-Host $t }
function Done([int]$code) {
    if (-not $NoPause) { Write-Host ""; Read-Host "Kapatmak icin Enter" | Out-Null }
    exit $code
}

function Get-PyVersion([string]$exe, [string[]]$pre) {
    try {
        $v = & $exe @pre -c "import sys; print('%d.%d' % sys.version_info[:2])" 2>$null
        if ($LASTEXITCODE -eq 0 -and $v -match '^(\d+)\.(\d+)$') { return [version]$v }
    } catch { }
    return $null
}

function Find-Python {
    # py launcher first (it knows every per-user / all-user install), then python on PATH (not the Store stub)
    $cands = New-Object System.Collections.ArrayList
    if (Get-Command py -ErrorAction SilentlyContinue) {
        foreach ($m in @("-3.14", "-3.13", "-3.12", "-3")) { [void]$cands.Add([pscustomobject]@{ Exe = "py"; Pre = [string[]]@($m) }) }
    }
    $p = Get-Command python -ErrorAction SilentlyContinue
    if ($p -and $p.Source -notmatch 'WindowsApps') { [void]$cands.Add([pscustomobject]@{ Exe = $p.Source; Pre = [string[]]@() }) }
    foreach ($d in @("Python314", "Python313", "Python312")) {
        $f = Join-Path $env:LOCALAPPDATA "Programs\Python\$d\python.exe"
        if (Test-Path $f) { [void]$cands.Add([pscustomobject]@{ Exe = $f; Pre = [string[]]@() }) }
    }
    foreach ($c in $cands) {
        $v = Get-PyVersion $c.Exe $c.Pre
        if ($v -and $v -ge [version]"3.12") { return [pscustomobject]@{ Exe = $c.Exe; Pre = $c.Pre; Version = $v } }
    }
    return $null
}

try {
    Say "N-M kontrolu kurulumu"
    Say "  arac klasoru : $ToolHome"
    Say "  kaynak       : $Feed"
    Say ""

    # 1. Python
    $py = Find-Python
    if (-not $py) {
        Say "Bu bilgisayarda Python 3.12 veya ustu bulunamadi."
        if (Get-Command winget -ErrorAction SilentlyContinue) {
            $a = Read-Host "Python 3.12 bu kullanici icin winget ile kurulsun mu? (E/H)"
            if ($a -notmatch '^[EeYy]') { Say "Kurulum durduruldu. Python 3.12+ kurun (python.org, 'Add to PATH'), sonra tekrar deneyin."; Done 2 }
            winget install --id Python.Python.3.12 -e --scope user --accept-package-agreements --accept-source-agreements
            $py = Find-Python
        }
        if (-not $py) { Say "Python bulunamadi. python.org'dan Python 3.12+ kurun ('Add to PATH' secili), sonra tekrar deneyin."; Done 2 }
    }
    Say ("Python {0}: {1} {2}" -f $py.Version, $py.Exe, ($py.Pre -join ' '))

    # 2. tool files
    New-Item -ItemType Directory -Force -Path $ToolHome | Out-Null
    $ProgressPreference = "SilentlyContinue"
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $nocache = "?t=" + [DateTime]::UtcNow.Ticks
    $list = (Invoke-WebRequest -UseBasicParsing -Uri "$Feed/files.txt$nocache").Content
    $n = 0
    foreach ($line in ($list -split "`r?`n")) {
        if ($line -notmatch '^([0-9a-f]{64})\s+(\S+)$') { continue }
        $hash = $Matches[1]; $rel = $Matches[2]
        if ($rel -match '\.\.' -or $rel -match '^[\\/]' -or $rel -match ':') { throw "bad path in files.txt: $rel" }
        $dst = Join-Path $ToolHome ($rel -replace '/', '\')
        New-Item -ItemType Directory -Force -Path (Split-Path $dst) | Out-Null
        $tmp = "$dst.download"
        Invoke-WebRequest -UseBasicParsing -Uri "$Feed/$rel$nocache" -OutFile $tmp
        $got = (Get-FileHash -Algorithm SHA256 -LiteralPath $tmp).Hash.ToLower()
        if ($got -ne $hash) { Remove-Item -LiteralPath $tmp; throw "sha256 mismatch: $rel (the feed may still be updating; try again in 5 minutes)" }
        Move-Item -LiteralPath $tmp -Destination $dst -Force
        $n++
    }
    if ($n -eq 0) { throw "files.txt is empty" }
    Say "$n dosya indirildi ve dogrulandi."

    # 3. environment
    $venvPy = Join-Path $ToolHome ".venv\Scripts\python.exe"
    if (-not (Test-Path $venvPy)) {
        Say "Python ortami kuruluyor (.venv)..."
        $vargs = @($py.Pre) + @("-m", "venv", (Join-Path $ToolHome ".venv"))
        & $py.Exe @vargs
        if ($LASTEXITCODE -ne 0) { throw "venv could not be created" }
    }
    Say "Paketler kuruluyor (PyPI, birkac dakika surebilir)..."
    & $venvPy -m pip install --disable-pip-version-check -q -r (Join-Path $ToolHome "requirements.lock")
    if ($LASTEXITCODE -ne 0) { throw "pip install failed (internet / proxy?)" }
    & $venvPy -c "import structuralcodes, webview, openpyxl, scipy, shapely; print('paketler tamam, structuralcodes', structuralcodes.__version__)"
    if ($LASTEXITCODE -ne 0) { throw "packages do not import" }

    # WebView2 (the window) ships with Windows 11 and current Edge; only a warning when it is not found
    $wv = "{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
    $keys = @("HKLM:\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\$wv", "HKLM:\SOFTWARE\Microsoft\EdgeUpdate\Clients\$wv", "HKCU:\Software\Microsoft\EdgeUpdate\Clients\$wv")
    if (-not ($keys | Where-Object { Test-Path $_ })) { Say "UYARI: Microsoft Edge WebView2 Runtime bulunamadi; pencere acilmazsa Microsoft'tan kurun." }

    # 4. where the Excel button looks
    if (-not $NoRegistry) {
        $rk = "HKCU:\Software\VB and VBA Program Settings\BridgeMacros\NmCheck"
        New-Item -Path $rk -Force | Out-Null
        Set-ItemProperty -Path $rk -Name "Home" -Value $ToolHome
        Say "Excel dugmesi bu klasoru kullanacak: $ToolHome"
    }
    $ver = Get-Content -LiteralPath (Join-Path $ToolHome "version.txt") -ErrorAction SilentlyContinue
    Say ""
    Say "Kurulum tamam (arac $ver). Excel'de MAKROLAR > MIDAS sonuclari > N-M kontrolu ile acin."
    Done 0
} catch {
    Say ""
    Say ("HATA: " + $_.Exception.Message)
    Done 1
}
