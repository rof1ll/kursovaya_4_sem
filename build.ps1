$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$candidates = @(
    "C:\Program Files\JetBrains\IntelliJ IDEA Community Edition 2025.2.4\plugins\Kotlin\kotlinc\bin\kotlinc.bat",
    "C:\Program Files\Android\Android Studio\plugins\Kotlin\kotlinc\bin\kotlinc.bat"
)

$kotlinc = $candidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $kotlinc) {
    throw "Kotlin compiler was not found. Install IntelliJ IDEA or Kotlin compiler and update build.ps1."
}

$outDir = Join-Path $projectRoot "out"
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

& $kotlinc (Join-Path $projectRoot "src\main\kotlin\Main.kt") -include-runtime -d (Join-Path $outDir "evacuation-tech-system.jar")
Write-Host "Built: $outDir\evacuation-tech-system.jar"

