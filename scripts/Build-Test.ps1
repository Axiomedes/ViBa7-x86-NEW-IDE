<#
.SYNOPSIS
    Compila y sincroniza los binarios actualizados de ViBa7-x86 IDE y el compilador vb7c.exe en la carpeta TEST\.
.PARAMETER RebuildCompiler
    Recompila vb7c.exe en modo Release desde el repositorio del compilador antes de copiarlo.
.PARAMETER CompilerRepo
    Ruta al repositorio del compilador Rust (por defecto C:\Programming\Compiler VB6 x64).
.PARAMETER Configuration
    Configuración de dotnet publish para el IDE (por defecto Release).
#>
[CmdletBinding()]
param(
    [switch]$RebuildCompiler,
    [string]$CompilerRepo = "C:\Programming\Compiler VB6 x64",
    [string]$Configuration = "Release"
)

$ErrorActionPreference = "Stop"

$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$TestDir = Join-Path $RepoRoot "TEST"
$IdeProject = Join-Path $RepoRoot "src\ViBa7.IDE\ViBa7.IDE.csproj"
$IdeToolsDir = Join-Path $RepoRoot "src\ViBa7.IDE\Tools"
$IdeToolsExe = Join-Path $IdeToolsDir "vb7c.exe"
$IdeToolsLicense = Join-Path $IdeToolsDir "vb7c-LICENSE.txt"
$CompilerBin = Join-Path $CompilerRepo "target\release\vb7c.exe"
$CompilerLicense = Join-Path $CompilerRepo "LICENSE"

Write-Host "=== ViBa7-x86 TEST Build & Sync ===" -ForegroundColor Cyan
Write-Host "IDE Repo:      $RepoRoot"
Write-Host "Compiler Repo: $CompilerRepo"
Write-Host "TEST Dir:      $TestDir"

# 1. Verificar que TEST\ViBa7.IDE.exe no esté en ejecución
$runningProcs = Get-Process -Name "ViBa7.IDE" -ErrorAction SilentlyContinue
if ($runningProcs) {
    foreach ($p in $runningProcs) {
        try {
            if ($p.Path -and $p.Path.StartsWith($TestDir, [System.StringComparison]::OrdinalIgnoreCase)) {
                throw "El IDE se está ejecutando desde '$($p.Path)' (PID $($p.Id)). Cierra TEST\ViBa7.IDE.exe antes de volver a ejecutar Build-Test.ps1."
            }
        }
        catch [System.ComponentModel.Win32Exception] {
            # Proceso sin permiso de lectura de ruta; ignorar si no es accesible
        }
    }
}

# 2. Compilar vb7c.exe si se solicitó o si no existe
if ($RebuildCompiler -or -not (Test-Path $CompilerBin)) {
    if (-not (Test-Path $CompilerRepo)) {
        throw "No se encontró el repositorio del compilador en '$CompilerRepo'."
    }
    Write-Host "`n[1/4] Compilando vb7c (Release) en $CompilerRepo..." -ForegroundColor Yellow
    Push-Location $CompilerRepo
    try {
        & cargo build --release -p vb7c
        if ($LASTEXITCODE -ne 0) {
            throw "cargo build --release -p vb7c falló con código $LASTEXITCODE."
        }
    }
    finally {
        Pop-Location
    }
}
else {
    Write-Host "`n[1/4] Usando vb7c.exe existente: $CompilerBin" -ForegroundColor Gray
}

if (-not (Test-Path $CompilerBin)) {
    throw "No se encontró el binario del compilador en '$CompilerBin'."
}

# 3. Copiar vb7c.exe (y licencia) a src\ViBa7.IDE\Tools
Write-Host "`n[2/4] Sincronizando vb7c.exe hacia src\ViBa7.IDE\Tools..." -ForegroundColor Yellow
if (-not (Test-Path $IdeToolsDir)) {
    New-Item -ItemType Directory -Path $IdeToolsDir -Force | Out-Null
}
Copy-Item -Path $CompilerBin -Destination $IdeToolsExe -Force
if (Test-Path $CompilerLicense) {
    Copy-Item -Path $CompilerLicense -Destination $IdeToolsLicense -Force
}

# 4. Publicar IDE hacia TEST\
Write-Host "`n[3/4] Publicando ViBa7.IDE ($Configuration, win-x86, self-contained) en TEST\..." -ForegroundColor Yellow
if (-not (Test-Path $TestDir)) {
    New-Item -ItemType Directory -Path $TestDir -Force | Out-Null
}

& dotnet publish $IdeProject -c $Configuration -r win-x86 --self-contained true -o $TestDir
if ($LASTEXITCODE -ne 0) {
    throw "dotnet publish falló con código $LASTEXITCODE."
}

# 5. Forzar copia de vb7c.exe (y licencia) en TEST\Tools y verificar hashes SHA-256
Write-Host "`n[4/4] Verificando integridad SHA-256 y generando TEST\BUILD_INFO.txt..." -ForegroundColor Yellow
$TestToolsDir = Join-Path $TestDir "Tools"
if (-not (Test-Path $TestToolsDir)) {
    New-Item -ItemType Directory -Path $TestToolsDir -Force | Out-Null
}
$TestVb7cExe = Join-Path $TestToolsDir "vb7c.exe"
$TestVb7cLicense = Join-Path $TestToolsDir "vb7c-LICENSE.txt"
Copy-Item -Path $CompilerBin -Destination $TestVb7cExe -Force
if (Test-Path $CompilerLicense) {
    Copy-Item -Path $CompilerLicense -Destination $TestVb7cLicense -Force
}

$hashSource = (Get-FileHash -Path $CompilerBin -Algorithm SHA256).Hash
$hashIdeTools = (Get-FileHash -Path $IdeToolsExe -Algorithm SHA256).Hash
$hashTestTools = (Get-FileHash -Path $TestVb7cExe -Algorithm SHA256).Hash

if (($hashSource -ne $hashIdeTools) -or ($hashSource -ne $hashTestTools)) {
    throw "Mismatch de SHA-256 en vb7c.exe: Source=$hashSource | IdeTools=$hashIdeTools | TestTools=$hashTestTools"
}

$TestIdeExe = Join-Path $TestDir "ViBa7.IDE.exe"
if (-not (Test-Path $TestIdeExe)) {
    throw "No se generó '$TestIdeExe' tras dotnet publish."
}

$ideItem = Get-Item $TestIdeExe
$vb7cItem = Get-Item $TestVb7cExe
$vb7cVersionLines = & $TestVb7cExe version 2>&1
$vb7cVersionText = ($vb7cVersionLines -join "`r`n").Trim()

$ideCommit = (& git -C $RepoRoot rev-parse --short HEAD 2>$null)
if ($LASTEXITCODE -ne 0 -or -not $ideCommit) { $ideCommit = "desconocido" } else { $ideCommit = $ideCommit.Trim() }

$compilerCommit = (& git -C $CompilerRepo rev-parse --short HEAD 2>$null)
if ($LASTEXITCODE -ne 0 -or -not $compilerCommit) { $compilerCommit = "desconocido" } else { $compilerCommit = $compilerCommit.Trim() }

$timestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss zzz")

$manifest = @"
ViBa7-x86 TEST Build Manifest
=============================
Generated:       $timestamp
Configuration:   $Configuration (win-x86, self-contained)

[IDE]
Commit:          $ideCommit
Executable:      $TestIdeExe
Size (bytes):    $($ideItem.Length)
LastWriteTime:   $($ideItem.LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss"))

[Compiler: vb7c]
Commit:          $compilerCommit
Executable:      $TestVb7cExe
Size (bytes):    $($vb7cItem.Length)
LastWriteTime:   $($vb7cItem.LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss"))
SHA-256:         $hashTestTools
Version Output:
$vb7cVersionText
"@

$BuildInfoPath = Join-Path $TestDir "BUILD_INFO.txt"
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText($BuildInfoPath, $manifest, $utf8NoBom)

Write-Host "`n[OK] Carpeta TEST actualizada y verificada." -ForegroundColor Green
Write-Host "  IDE:      $TestIdeExe ($($ideItem.Length) bytes, commit $ideCommit)"
Write-Host "  vb7c:     $TestVb7cExe ($($vb7cItem.Length) bytes, commit $compilerCommit)"
Write-Host "  SHA-256:  $hashTestTools"
Write-Host "  Manifest: $BuildInfoPath"
