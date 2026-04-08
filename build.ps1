#Requires -Version 5.1
<#
.SYNOPSIS
    Build Browser History Analyzer into a standalone EXE
.DESCRIPTION
    Installs PyInstaller if needed, builds a single-file EXE with
    optional code-signing. Place in the same folder as history_analyzer.py.
.NOTES
    Author  : Prakhar Sinha
    GitHub  : https://github.com/prakhar3125
    Run     : powershell -ExecutionPolicy Bypass -File .\build.ps1
#>

$ScriptDir  = Split-Path -Parent $MyInvocation.MyCommand.Definition
$PythonFile = Join-Path $ScriptDir "history_analyzer.py"
$ExeName    = "HistoryAnalyzer"
$IconFile   = Join-Path $ScriptDir "icon.ico"

# ===========================================================
#  HELPERS
# ===========================================================
function Write-Step {
    param([string]$Icon, [string]$Message, [string]$Color = "White")
    Write-Host "  [$Icon] " -ForegroundColor DarkGray -NoNewline
    Write-Host $Message -ForegroundColor $Color
}
function Write-OK   { param([string]$Msg) Write-Step "+" $Msg "Green"  }
function Write-Info { param([string]$Msg) Write-Step "*" $Msg "Cyan"   }
function Write-Warn { param([string]$Msg) Write-Step "!" $Msg "Yellow" }
function Write-Fail { param([string]$Msg) Write-Step "x" $Msg "Red"   }

# ===========================================================
#  BANNER
# ===========================================================
Write-Host ""
Write-Host "  +--------------------------------------------------+" -ForegroundColor Cyan
Write-Host "  |  Browser History Analyzer - EXE Builder          |" -ForegroundColor Cyan
Write-Host "  |  github.com/prakhar3125                          |" -ForegroundColor Cyan
Write-Host "  +--------------------------------------------------+" -ForegroundColor Cyan
Write-Host ""

# ===========================================================
#  1. VERIFY SOURCE
# ===========================================================
if (-not (Test-Path $PythonFile)) {
    Write-Fail "history_analyzer.py not found in: $ScriptDir"
    Read-Host "  Press Enter to exit"; exit 1
}
Write-OK "Source found: history_analyzer.py"

# ===========================================================
#  2. FIND PYTHON
# ===========================================================
$PythonCmd = $null
foreach ($candidate in @("python", "python3", "py")) {
    try {
        $ver = & $candidate --version 2>&1
        if ($ver -match "Python\s+(\d+)\.(\d+)" -and [int]$Matches[1] -ge 3 -and [int]$Matches[2] -ge 8) {
            $PythonCmd = $candidate; break
        }
    } catch {}
}
if (-not $PythonCmd) {
    try {
        $ver = & py -3 --version 2>&1
        if ($ver -match "Python\s+3\.(\d+)" -and [int]$Matches[1] -ge 8) { $PythonCmd = "py -3" }
    } catch {}
}
if (-not $PythonCmd) {
    Write-Fail "Python 3.8+ not found."; Read-Host "  Press Enter to exit"; exit 1
}
$pyParts  = $PythonCmd -split " "
$pyBin    = $pyParts[0]
$pyExtra  = if ($pyParts.Count -gt 1) { $pyParts[1..($pyParts.Count - 1)] } else { @() }
$pyVerOut = & $pyBin $pyExtra --version 2>&1
Write-OK "Python: $pyVerOut"

# ===========================================================
#  3. INSTALL BUILD DEPS
# ===========================================================
if ($PythonCmd -eq "py -3") { $PyExe = "py"; $PipArgs = @("-3", "-m", "pip") } else { $PyExe = $PythonCmd; $PipArgs = @("-m", "pip") }
$installedRaw = & $PyExe @PipArgs list --format=columns 2>&1 | Out-String
$needed = @("flask", "openpyxl", "pyinstaller")
foreach ($pkg in $needed) {
    if ($installedRaw.ToLower() -notmatch "(?m)^$pkg\s") {
        Write-Info "Installing $pkg..."
        & $PyExe @PipArgs install $pkg --quiet --disable-pip-version-check 2>&1 | Out-Null
        if ($LASTEXITCODE -ne 0) {
            & $PyExe @PipArgs install $pkg --user --quiet --disable-pip-version-check 2>&1 | Out-Null
        }
        if ($LASTEXITCODE -ne 0) {
            Write-Fail "Failed to install $pkg"; Read-Host "  Press Enter to exit"; exit 1
        }
        Write-OK "$pkg installed"
    } else {
        Write-OK "$pkg already installed"
    }
}

# ===========================================================
#  4. BUILD EXE
# ===========================================================
Write-Host ""
Write-Info "Building EXE with PyInstaller..."
Write-Host "  This may take 1-3 minutes on first build." -ForegroundColor DarkGray
Write-Host ""
Set-Location $ScriptDir
$pyiArgs = @(
    "-m", "PyInstaller",
    "--onefile",
    "--noconsole",
    "--name", $ExeName,
    "--clean",
    "--noconfirm"
)
if (Test-Path $IconFile) {
    $pyiArgs += @("--icon", $IconFile)
    Write-OK "Using custom icon: icon.ico"
} else {
    Write-Warn "No icon.ico found - building without custom icon"
    Write-Host "    Tip: place icon.ico in $ScriptDir to brand the EXE" -ForegroundColor DarkGray
}
# ===========================================================
#  VERSION INFO
# ===========================================================
$versionFile = Join-Path $ScriptDir "version_info.txt"
$vLines = @(
    "VSVersionInfo(",
    "  ffi=FixedFileInfo(",
    "    filevers=(1, 0, 0, 0),",
    "    prodvers=(1, 0, 0, 0),",
    "    mask=0x3f,",
    "    flags=0x0,",
    "    OS=0x40004,",
    "    fileType=0x1,",
    "    subtype=0x0,",
    "    date=(0, 0)",
    "  ),",
    "  kids=[",
    "    StringFileInfo(",
    "      [",
    "        StringTable(",
    "          u'040904B0',",
    "          [",
    "            StringStruct(u'CompanyName',      u'Prakhar Sinha'),",
    "            StringStruct(u'FileDescription',  u'Browser History Analyzer'),",
    "            StringStruct(u'FileVersion',      u'1.0.0.0'),",
    "            StringStruct(u'InternalName',     u'HistoryAnalyzer'),",
    "            StringStruct(u'LegalCopyright',   u'Prakhar Sinha - github.com/prakhar3125'),",
    "            StringStruct(u'OriginalFilename', u'HistoryAnalyzer.exe'),",
    "            StringStruct(u'ProductName',      u'Browser History Analyzer'),",
    "            StringStruct(u'ProductVersion',   u'1.0.0.0'),",
    "          ]",
    "        )",
    "      ]",
    "    ),",
    "    VarFileInfo([VarStruct(u'Translation', [1033, 1200])])",
    "  ]",
    ")"
)
$versionContent = $vLines -join "`r`n"
[System.IO.File]::WriteAllText($versionFile, $versionContent, [System.Text.Encoding]::UTF8)
$pyiArgs += @("--version-file", $versionFile)
Write-OK "Version info embedded: Prakhar Sinha"
$pyiArgs += $PythonFile
& $PyExe @pyiArgs
$buildExit = $LASTEXITCODE
foreach ($item in @("build", "__pycache__", "$ExeName.spec", "version_info.txt")) {
    $path = Join-Path $ScriptDir $item
    if (Test-Path $path) { Remove-Item -Recurse -Force $path -ErrorAction SilentlyContinue }
}
if ($buildExit -ne 0) {
    Write-Fail "PyInstaller build failed (exit code: $buildExit)"
    Read-Host "  Press Enter to exit"; exit 1
}
$exePath = Join-Path $ScriptDir "dist\$ExeName.exe"
if (-not (Test-Path $exePath)) {
    Write-Fail "EXE not found at expected path: $exePath"
    Read-Host "  Press Enter to exit"; exit 1
}
$exeSize = [math]::Round((Get-Item $exePath).Length / 1MB, 1)
Write-OK "Build successful: dist\$ExeName.exe ($exeSize MB)"
# ===========================================================
#  5. CODE SIGNING
# ===========================================================
Write-Host ""
Write-Info "Checking for code signing certificate..."
$cert = Get-ChildItem -Path Cert:\CurrentUser\My -CodeSigningCert -ErrorAction SilentlyContinue |
        Where-Object { $_.Subject -match "Prakhar" } |
        Select-Object -First 1
if (-not $cert) {
    $cert = Get-ChildItem -Path Cert:\LocalMachine\My -CodeSigningCert -ErrorAction SilentlyContinue |
            Where-Object { $_.Subject -match "Prakhar" } |
            Select-Object -First 1
}
if ($cert) {
    Write-OK "Found signing cert: $($cert.Subject)"
    Write-Info "Signing EXE..."
    try {
        Set-AuthenticodeSignature -FilePath $exePath -Certificate $cert -TimestampServer "http://timestamp.digicert.com" -ErrorAction Stop
        Write-OK "EXE signed successfully!"
    } catch {
        Write-Warn "Signing failed: $($_.Exception.Message)"
        Write-Host "    The EXE is still usable, just unsigned." -ForegroundColor DarkGray
    }
} else {
    Write-Warn "No code-signing certificate found."
    Write-Host "  To create a self-signed cert (run once as Admin):" -ForegroundColor DarkGray
    Write-Host "  New-SelfSignedCertificate -Subject CN=PrakharSinha -Type CodeSigningCert -CertStoreLocation Cert:\CurrentUser\My" -ForegroundColor Yellow
}
# ===========================================================
#  6. SUMMARY
# ===========================================================
Write-Host ""
Write-Host "  +--------------------------------------------------+" -ForegroundColor Green
Write-Host "  |  BUILD COMPLETE                                  |" -ForegroundColor Green
Write-Host "  +--------------------------------------------------+" -ForegroundColor Green
Write-Host "  |  Output : dist\$ExeName.exe       |" -ForegroundColor Green
$szLabel = "  |  Size   : $exeSize MB"
$szPad   = " " * (51 - $szLabel.Length)
Write-Host "$szLabel$szPad|" -ForegroundColor Green
Write-Host "  |  - Double-click to run (opens browser)           |" -ForegroundColor Green
Write-Host "  |  - No console window (--noconsole)               |" -ForegroundColor Green
Write-Host "  |  - Author : Prakhar Sinha                        |" -ForegroundColor Green
Write-Host "  |  - GitHub : github.com/prakhar3125              |" -ForegroundColor Green
Write-Host "  +--------------------------------------------------+" -ForegroundColor Green
$finalPath = Join-Path $ScriptDir "$ExeName.exe"
Copy-Item $exePath $finalPath -Force
Remove-Item (Join-Path $ScriptDir "dist") -Recurse -Force -ErrorAction SilentlyContinue
Write-Host ""
Write-OK "EXE copied to: $finalPath"
Write-Host "  To distribute: share $ExeName.exe only." -ForegroundColor DarkGray
Write-Host ""
Read-Host "  Press Enter to close"
