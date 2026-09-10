<#
.SYNOPSIS
    Builda o executável do CSInfo via PyInstaller.

.DESCRIPTION
    Usa o Python/PyInstaller do ambiente virtual deste projeto (.venv) e gera
    dist\csinfo.exe a partir de csinfo.spec (entrypoint: csinfo_gui.py).

    Por padrão builda só o app principal (csinfo.exe). Use -Launcher para
    também reconstruir o csinfo_launcher.exe (o wrapper de splash screen que
    fica em dist\csinfo_launcher\).

.PARAMETER Launcher
    Também reconstrói o csinfo_launcher.exe.

.PARAMETER Clean
    Remove as pastas build\ e dist\ antes de compilar (build limpo, do zero).

.EXAMPLE
    .\build.ps1
    Builda só o csinfo.exe (app principal), incremental.

.EXAMPLE
    .\build.ps1 -Clean
    Remove build\ e dist\ e builda o csinfo.exe do zero.

.EXAMPLE
    .\build.ps1 -Launcher
    Builda o csinfo.exe e também o csinfo_launcher.exe.
#>
param(
    [switch]$Launcher,
    [switch]$Clean
)

$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
Set-Location $root

$pyinstaller = Join-Path $root '.venv\Scripts\pyinstaller.exe'

if (-not (Test-Path $pyinstaller)) {
    Write-Error "PyInstaller não encontrado em '$pyinstaller'. Crie/ative o venv e rode: pip install -r requirements.txt pyinstaller"
    exit 1
}

if ($Clean) {
    Write-Host "Limpando build\ e dist\..." -ForegroundColor Yellow
    Remove-Item -Recurse -Force (Join-Path $root 'build') -ErrorAction SilentlyContinue
    Remove-Item -Recurse -Force (Join-Path $root 'dist') -ErrorAction SilentlyContinue
}

function Invoke-Build {
    param([string]$SpecFile, [string]$Label)

    Write-Host ""
    Write-Host "Build: $Label ($SpecFile)..." -ForegroundColor Cyan
    & $pyinstaller $SpecFile --noconfirm
    if ($LASTEXITCODE -ne 0) {
        Write-Error "Falha ao compilar $SpecFile (exit code $LASTEXITCODE)"
        exit $LASTEXITCODE
    }
}

Invoke-Build -SpecFile 'csinfo.spec' -Label 'csinfo.exe (app principal)'

if ($Launcher) {
    Invoke-Build -SpecFile 'csinfo_launcher.spec' -Label 'csinfo_launcher.exe (splash)'
}

Write-Host ""
$exePath = Join-Path $root 'dist\csinfo.exe'
if (Test-Path $exePath) {
    $info = Get-Item $exePath
    Write-Host "Build concluído: $exePath" -ForegroundColor Green
    Write-Host ("Tamanho: {0:N1} MB | Modificado: {1}" -f ($info.Length / 1MB), $info.LastWriteTime)
} else {
    Write-Warning "csinfo.exe não encontrado em dist\ após o build."
}

if ($Launcher) {
    $launcherExe = Join-Path $root 'dist\csinfo_launcher\csinfo_launcher.exe'
    if (Test-Path $launcherExe) {
        Write-Host "Launcher: $launcherExe" -ForegroundColor Green
    }
}
