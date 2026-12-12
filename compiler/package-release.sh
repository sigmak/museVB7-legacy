#!/usr/bin/env bash
# VB7 release package (roadmap phase 5): build the IDE + vb7c +
# runtime (framework-dependent win-x64 publish, the default
# deployment form) and zip it with the 10 samples and the docs.
#
#   ./package-release.sh [version]     # default: 0.2.0
#
# Output: release/VB7-v<version>-win-x64.zip
# The zip runs on Windows with the .NET 10 Desktop Runtime
# installed; see DEPLOYMENT.md for the other deployment forms.
# Windows equivalent: package-release.ps1
set -euo pipefail
cd "$(dirname "$0")"
export PATH="$HOME/.dotnet:$PATH"
export DOTNET_SYSTEM_NET_DISABLEIPV6=true

VERSION="${1:-0.2.0}"
NAME="VB7-v${VERSION}-win-x64"
STAGE="release/${NAME}"
ZIP="release/${NAME}.zip"

rm -rf "$STAGE" "$ZIP"
mkdir -p "$STAGE"

# IDE publish folder already contains vb7c.dll (+deps/runtimeconfig)
# and VB7.Runtime.dll / VB7.WinForms.dll next to it.
dotnet publish src/VB7.IDE -c Release -r win-x64 \
    --self-contained false -o "$STAGE"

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
