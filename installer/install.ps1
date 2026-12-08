param(
    [string]$PackagePath = "",
    [switch]$InstallSkills
)

$ErrorActionPreference = "Stop"

function Write-Step {
    param([string]$Message)
    Write-Host "[doc2txt-install] $Message" -ForegroundColor Cyan
}

function Find-Python310Plus {
    $candidates = New-Object System.Collections.Generic.List[string]

    foreach ($cmdName in @("python", "python3")) {
        $cmd = Get-Command $cmdName -ErrorAction SilentlyContinue
        if ($cmd -and $cmd.Source) {
            $candidates.Add($cmd.Source)
        }
    }

    $pyLauncher = Get-Command "py" -ErrorAction SilentlyContinue
    if ($pyLauncher -and $pyLauncher.Source) {
        try {
            $pyPath = & $pyLauncher.Source -3 -c "import sys; print(sys.executable)" 2>$null
            if ($LASTEXITCODE -eq 0 -and $pyPath -and (Test-Path $pyPath.Trim())) {
                $candidates.Add($pyPath.Trim())
            }
        } catch {
        }
    }

    foreach ($root in @(
        "$env:LOCALAPPDATA\Programs\Python",
        "C:\Program Files"
    )) {
        if (Test-Path $root) {
            $dirs = Get-ChildItem -Path $root -Directory -Filter "Python3*" -ErrorAction SilentlyContinue | Sort-Object Name -Descending
            foreach ($d in $dirs) {
                $exe = Join-Path $d.FullName "python.exe"
                if (Test-Path $exe) {
                    $candidates.Add($exe)
                }
            }
        }
    }

    foreach ($exe in ($candidates | Select-Object -Unique)) {
        try {
            $verText = & $exe -c "import sys; print(f'{sys.version_info[0]}.{sys.version_info[1]}')" 2>$null
            if ($LASTEXITCODE -eq 0 -and $verText) {
                $parts = $verText.Trim().Split(".")
                if ($parts.Count -ge 2) {
                    $major = [int]$parts[0]
                    $minor = [int]$parts[1]
                    if ($major -gt 3 -or ($major -eq 3 -and $minor -ge 10)) {
                        return $exe
                    }
                }
            }
        } catch {
        }
    }

    return $null
}

function Test-WebView2Installed {
    $regPaths = @(
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}",
        "HKLM:\SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}",
        "HKCU:\Software\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
    )
    foreach ($rp in $regPaths) {
        if (Test-Path $rp) {
            $pv = (Get-ItemProperty -Path $rp -Name "pv" -ErrorAction SilentlyContinue).pv
            if ($pv -and $pv -ne "0.0.0.0") {
                return $true
            }
        }
    }
    return $false
}

Write-Step "doc2txt kurulumu baslatiliyor..."

# 1. Resolve Python >= 3.10 (auto-install via winget if missing)
$pythonExe = Find-Python310Plus
if (-not $pythonExe) {
    Write-Step "Python >= 3.10 bulunamadi. winget ile Python 3.12 kuruluyor..."
    $wingetCmd = Get-Command "winget" -ErrorAction SilentlyContinue
    if (-not $wingetCmd) {
        throw "Python >= 3.10 ve winget bulunamadi. Lutfen https://www.python.org/downloads/ adresinden Python 3.10+ kurup tekrar deneyin."
    }
    & $wingetCmd.Source install --id Python.Python.3.12 -e --accept-source-agreements --accept-package-agreements --scope user
    $pythonExe = Find-Python310Plus
    if (-not $pythonExe) {
        throw "Python 3.12 kuruldu ancak python.exe otomatik bulunamadi. Yeni bir terminal acip install.bat dosyasini tekrar calistirin."
    }
}
Write-Step "Python bulundu: $pythonExe"

# 2. Ensure Edge WebView2 Runtime (non-fatal if already present via Edge or offline)
if (-not (Test-WebView2Installed)) {
    $wingetCmd = Get-Command "winget" -ErrorAction SilentlyContinue
    if ($wingetCmd) {
        Write-Step "Edge WebView2 Runtime kontrol ediliyor / kuruluyor..."
        try {
            & $wingetCmd.Source install --id Microsoft.EdgeWebView2Runtime -e --accept-source-agreements --accept-package-agreements
        } catch {
            Write-Warning "WebView2 otomatik kurulamadi; GUI acilmazsa tkinter yedegi kullanilacaktir."
        }
    }
}

# 3. Resolve package source (local wheel -> local repo -> GitHub repo)
$installTarget = $PackagePath
if (-not $installTarget) {
    $wheel = Get-ChildItem -Path $PSScriptRoot -Filter "doc2txt-*.whl" -ErrorAction SilentlyContinue | Sort-Object Name -Descending | Select-Object -First 1
    if ($wheel) {
        $installTarget = $wheel.FullName
    } else {
        $repoRoot = Split-Path -Path $PSScriptRoot -Parent
        $pyproject = Join-Path $repoRoot "pyproject.toml"
        if (Test-Path $pyproject) {
            $installTarget = $repoRoot
        } else {
            $installTarget = "git+https://github.com/erengunduzvar/doc2txt.git"
        }
    }
}
Write-Step "Kurulacak paket kaynagi: $installTarget"

# 4. Create isolated venv under %LOCALAPPDATA%\doc2txt\venv
$appRoot = Join-Path $env:LOCALAPPDATA "doc2txt"
$venvDir = Join-Path $appRoot "venv"
$binDir = Join-Path $appRoot "bin"

if (-not (Test-Path $appRoot)) {
    New-Item -ItemType Directory -Path $appRoot -Force | Out-Null
}
if (-not (Test-Path (Join-Path $venvDir "Scripts\python.exe"))) {
    Write-Step "Sanal ortam olusturuluyor: $venvDir"
    & $pythonExe -m venv $venvDir
    if ($LASTEXITCODE -ne 0) {
        throw "Sanal ortam olusturulamadi (exit code $LASTEXITCODE)."
    }
}

$venvPython = Join-Path $venvDir "Scripts\python.exe"
$venvExe = Join-Path $venvDir "Scripts\doc2txt.exe"

Write-Step "pip guncelleniyor..."
& $venvPython -m pip install --upgrade pip
if ($LASTEXITCODE -ne 0) {
    throw "pip guncellenemedi."
}

Write-Step "doc2txt ve tum bagimliliklar kuruluyor..."
& $venvPython -m pip install --upgrade $installTarget
if ($LASTEXITCODE -ne 0) {
    throw "doc2txt kurulumu basarisiz oldu (exit code $LASTEXITCODE)."
}

# 5. Create CLI wrapper shims in %LOCALAPPDATA%\doc2txt\bin
if (-not (Test-Path $binDir)) {
    New-Item -ItemType Directory -Path $binDir -Force | Out-Null
}

$shimContent = "@echo off`r`n`"$venvExe`" %*`r`n"
Set-Content -Path (Join-Path $binDir "doc2txt.cmd") -Value $shimContent -Encoding Ascii
Set-Content -Path (Join-Path $binDir "d2t.cmd") -Value $shimContent -Encoding Ascii

# 6. Add %LOCALAPPDATA%\doc2txt\bin to User PATH idempotently
$userPath = [Environment]::GetEnvironmentVariable("Path", "User")
$pathParts = @()
if ($userPath) {
    $pathParts = $userPath.Split(";") | Where-Object { $_ -and $_.Trim() -ne "" }
}
$alreadyInPath = $false
foreach ($part in $pathParts) {
    if ($part.TrimEnd("\").Equals($binDir.TrimEnd("\"), [System.StringComparison]::OrdinalIgnoreCase)) {
        $alreadyInPath = $true
        break
    }
}
if (-not $alreadyInPath) {
    $newUserPath = (($pathParts + $binDir) -join ";")
    [Environment]::SetEnvironmentVariable("Path", $newUserPath, "User")
    Write-Step "Kullanici PATH'ine eklendi: $binDir"
}

if ($env:Path -notlike "*$binDir*") {
    $env:Path = "$binDir;$env:Path"
}

# 7. Optional AI agent skill installation (-InstallSkills)
if ($InstallSkills) {
    $skillSrc = $null
    foreach ($candidate in @(
        (Join-Path $PSScriptRoot "skills\doc2txt-flatten"),
        (Join-Path (Split-Path -Path $PSScriptRoot -Parent) "skills\doc2txt-flatten")
    )) {
        if (Test-Path (Join-Path $candidate "SKILL.md")) {
            $skillSrc = $candidate
            break
        }
    }

    if ($skillSrc) {
        foreach ($targetRoot in @(
            (Join-Path $env:USERPROFILE ".agents\skills"),
            (Join-Path $env:USERPROFILE ".claude\skills")
        )) {
            $destSkill = Join-Path $targetRoot "doc2txt-flatten"
            New-Item -ItemType Directory -Path $destSkill -Force | Out-Null
            Copy-Item -Path (Join-Path $skillSrc "*") -Destination $destSkill -Recurse -Force
            Write-Step "AI Agent skill yuklendi: $destSkill"
        }
    } else {
        Write-Warning "skills\doc2txt-flatten bulunamadi; skill kurulumu atlandi."
    }
}

# 8. Verify installation
$installedVer = & $venvExe --version
if ($LASTEXITCODE -ne 0) {
    throw "Kurulum dogrulamasi basarisiz oldu."
}

Write-Host ""
Write-Step "Kurulum basariyla tamamlandi: $installedVer"
Write-Host "Yeni bir CMD/PowerShell penceresi acip 'doc2txt' veya 'd2t' yazarak kullanabilirsiniz." -ForegroundColor Green
