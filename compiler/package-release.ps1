# VB7 release package (roadmap phase 5), Windows version of
# package-release.sh: build the IDE + vb7c + runtime for BOTH
# win-x64 and win-x86 (framework-dependent, the default
# deployment form) and zip them with the 10 samples and the docs.
# Both IDE builds ship because most legacy OCX are 32-bit:
# designing with a real 32-bit OCX needs the win-x86 IDE,
# everything else uses win-x64. The x64 IDE offers one-click
# relaunch into the sibling win-x86 folder when a project
# references a 32-bit OCX.
#
#   .\package-release.ps1 [-Version 0.2.0]
#
# Output: release\VB7-v<version>.zip containing win-x64\ and
# win-x86\ IDE folders. Needs the matching .NET 10 Desktop
# Runtime on Windows (x86 runtime for the win-x86 IDE / made
# 32-bit OCX programs); see DEPLOYMENT.md.
param([string]$Version = "0.2.0")
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

$Name = "VB7-v$Version"
$Stage = Join-Path "release" $Name
$Zip = Join-Path "release" "$Name.zip"

if (Test-Path $Stage) { Remove-Item $Stage -Recurse -Force }
if (Test-Path $Zip) { Remove-Item $Zip -Force }
New-Item -ItemType Directory -Force $Stage | Out-Null

# IDE publish folders already contain vb7c.dll (+deps/
# runtimeconfig), VB7.TypeLibHelper.dll, and VB7.Runtime.dll /
# VB7.WinForms.dll next to the IDE exe.
dotnet publish src/VB7.IDE -c Release -r win-x64 `
    --self-contained false -o (Join-Path $Stage "win-x64")
if ($LASTEXITCODE -ne 0) { throw "dotnet publish win-x64 failed" }
dotnet publish src/VB7.IDE -c Release -r win-x86 `
    --self-contained false -o (Join-Path $Stage "win-x86")
if ($LASTEXITCODE -ne 0) { throw "dotnet publish win-x86 failed" }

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
