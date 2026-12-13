#!/usr/bin/env bash
# VB7 release package (roadmap phase 5): build the IDE + vb7c +
# runtime for BOTH win-x64 and win-x86 (framework-dependent, the
# default deployment form) and zip them with the 10 samples and
# the docs. Both IDE builds ship because most legacy OCX are
# 32-bit: designing with a real 32-bit OCX needs the win-x86 IDE,
# everything else uses win-x64. The x64 IDE offers one-click
# relaunch into the sibling win-x86 folder when a project
# references a 32-bit OCX.
#
#   ./package-release.sh [version]     # default: 0.2.0
#
# Output: release/VB7-v<version>.zip containing win-x64/ and
# win-x86/ IDE folders. Needs the matching .NET 10 Desktop
# Runtime on Windows (x86 runtime for the win-x86 IDE / made
# 32-bit OCX programs); see DEPLOYMENT.md.
# Windows equivalent: package-release.ps1
set -euo pipefail
cd "$(dirname "$0")"
export PATH="$HOME/.dotnet:$PATH"
export DOTNET_SYSTEM_NET_DISABLEIPV6=true

VERSION="${1:-0.2.0}"
NAME="VB7-v${VERSION}"
STAGE="release/${NAME}"
ZIP="release/${NAME}.zip"

rm -rf "$STAGE" "$ZIP"
mkdir -p "$STAGE"

# IDE publish folders already contain vb7c.dll (+deps/
# runtimeconfig), VB7.TypeLibHelper.dll, and VB7.Runtime.dll /
# VB7.WinForms.dll next to the IDE exe.
dotnet publish src/VB7.IDE -c Release -r win-x64 \
    --self-contained false -o "$STAGE/win-x64"
dotnet publish src/VB7.IDE -c Release -r win-x86 \
    --self-contained false -o "$STAGE/win-x86"

# Samples (the same 10 projects the conformance harness compiles).
mkdir -p "$STAGE/samples"
EXAMPLES="../examples"          # fresh-clone layout (repo root)
[ -d "$EXAMPLES/01-Calculator" ] || EXAMPLES="../fork/examples"  # local layout
for sample in "$EXAMPLES"/*/; do
    cp -r "$sample" "$STAGE/samples/"
done

# Docs that ship with the tool.
cp DEPLOYMENT.md WINDOWS-CHECKLIST.md "$STAGE/"
cp README.md "$STAGE/README-compiler.md"

(cd release && zip -qr "${NAME}.zip" "$NAME")
echo "package: $ZIP"
find "$STAGE" -type f | wc -l | xargs echo "files:  "
stat -c "zip:     %s bytes" "$ZIP"
du -sb "$STAGE" | awk '{print "staged:  " $1 " bytes"}'
