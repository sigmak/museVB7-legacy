# VB7 release package (roadmap phase 5), Windows version of
# package-release.sh: build the IDE + vb7c + runtime
# (framework-dependent win-x64 publish, the default deployment
# form) and zip it with the 10 samples and the docs.
#
#   .\package-release.ps1 [-Version 0.2.0]
#
# Output: release\VB7-v<version>-win-x64.zip
# The zip runs on Windows with the .NET 10 Desktop Runtime
# installed; see DEPLOYMENT.md for the other deployment forms.
param([string]$Version = "0.2.0")
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

$Name = "VB7-v$Version-win-x64"
$Stage = Join-Path "release" $Name
$Zip = Join-Path "release" "$Name.zip"

if (Test-Path $Stage) { Remove-Item $Stage -Recurse -Force }
if (Test-Path $Zip) { Remove-Item $Zip -Force }
New-Item -ItemType Directory -Force $Stage | Out-Null

# IDE publish folder already contains vb7c.dll (+deps/runtimeconfig)
# and VB7.Runtime.dll / VB7.WinForms.dll next to it.
dotnet publish src/VB7.IDE -c Release -r win-x64 `
    --self-contained false -o $Stage
if ($LASTEXITCODE -ne 0) { throw "dotnet publish failed" }

# Samples (the same 10 projects the conformance harness compiles).
$samplesDir = Join-Path $Stage "samples"
New-Item -ItemType Directory -Force $samplesDir | Out-Null
$examplesDir = "..\examples"   # fresh-clone layout (repo root)
if (-not (Test-Path (Join-Path $examplesDir "01-Calculator"))) {
    $examplesDir = "..\fork\examples"   # local workspace layout
}
Get-ChildItem $examplesDir -Directory | ForEach-Object {
    Copy-Item $_.FullName $samplesDir -Recurse
}

# Docs that ship with the tool.
Copy-Item DEPLOYMENT.md, WINDOWS-CHECKLIST.md $Stage
Copy-Item README.md (Join-Path $Stage "README-compiler.md")

Compress-Archive -Path $Stage -DestinationPath $Zip
$files = (Get-ChildItem $Stage -Recurse -File).Count
$zipBytes = (Get-Item $Zip).Length
Write-Host "package: $Zip"
Write-Host "files:   $files"
Write-Host "zip:     $zipBytes bytes"
