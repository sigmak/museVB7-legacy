#!/usr/bin/env bash
# Roadmap acceptance check: build the compiler, run the conformance
# harness (VB6 snippets compiled + executed + compared), the
# 10-sample project harness (headless stubs), and the phase-3A
# WinForms check (.frm round-trip + sample WinForms compiles), and
# the phase-3B designer-core check (.frm round-trip through the
# designer session, edit operations, handler stubs, compile command),
# and the phase-4A IDE-core check (.vbp round-trip, project editing,
# template compile, tokenizer/procedures/find-replace, build output
# parsing, recent projects, build command, deployment
# mode plumbing).
set -euo pipefail
cd "$(dirname "$0")"
export PATH="$HOME/.dotnet:$PATH"
export DOTNET_SYSTEM_NET_DISABLEIPV6=true

dotnet build VB7.slnx -c Release
dotnet tests/VB7.Conformance/bin/Release/net10.0/VB7.Conformance.dll
dotnet tests/VB7.Samples/bin/Release/net10.0/VB7.Samples.dll
dotnet tests/VB7.WinFormsCheck/bin/Release/net10.0/VB7.WinFormsCheck.dll
dotnet tests/VB7.DesignerCheck/bin/Release/net10.0/VB7.DesignerCheck.dll
dotnet tests/VB7.IdeCheck/bin/Release/net10.0/VB7.IdeCheck.dll
