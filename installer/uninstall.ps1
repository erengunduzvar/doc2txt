$ErrorActionPreference = "Stop"

$appRoot = Join-Path $env:LOCALAPPDATA "doc2txt"
$binDir = Join-Path $appRoot "bin"

$userPath = [Environment]::GetEnvironmentVariable("Path", "User")
if ($userPath) {
    $filtered = $userPath.Split(";") | Where-Object {
        $_ -and ($_.Trim().TrimEnd("\") -ine $binDir.TrimEnd("\"))
    }
    [Environment]::SetEnvironmentVariable("Path", ($filtered -join ";"), "User")
    Write-Host "[doc2txt-uninstall] Kullanici PATH girdisi temizlendi." -ForegroundColor Cyan
}

if (Test-Path $appRoot) {
    Remove-Item -Path $appRoot -Recurse -Force
    Write-Host "[doc2txt-uninstall] Kaldirildi: $appRoot" -ForegroundColor Green
} else {
    Write-Host "[doc2txt-uninstall] Kurulu bir doc2txt dizini bulunamadi." -ForegroundColor Yellow
}
