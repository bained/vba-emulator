#!/usr/bin/env bash
# scripts/mkrelease.sh — build the release ZIP + SHA256 for the current version
#
# Usage: scripts/mkrelease.sh
#
# Produces, under .tmp/dist/:
#   vba-emulator-<ver>-windows-x86_64/          the unpacked folder
#   vba-emulator-<ver>-windows-x86_64.zip       the archive
#   vba-emulator-<ver>-windows-x86_64.zip.sha256
#
# Notes (learned the hard way, see HANDOVER):
#   * `zip` is NOT in Git Bash -> falls back to PowerShell Compress-Archive,
#     called by absolute path.
#   * empty directories must be removed first (they end up in the ZIP).
#   * ZIP entries on Windows use `\`, so any check must normalise them.
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:/c/Users/nedik/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

VER=$(grep -m1 '^version' Cargo.toml | sed 's/.*"\(.*\)".*/\1/')
NAME="vba-emulator-${VER}-windows-x86_64"
OUT=".tmp/dist"

echo "=== version: $VER ==="
[ -n "$VER" ] || { echo "cannot read version from Cargo.toml"; exit 1; }

echo "=== build release ==="
cargo build --release --locked --message-format short || exit 1
./target/release/vba-emulator.exe --version || exit 1

echo "=== assemble $NAME ==="
rm -rf "$OUT/$NAME" "$OUT/$NAME.zip" "$OUT/$NAME.zip.sha256"
mkdir -p "$OUT/$NAME"

cp target/release/vba-emulator.exe "$OUT/$NAME/"
cp README.md README_BG.md LICENSE CHANGELOG.md "$OUT/$NAME/"
cp -r docs examples "$OUT/$NAME/"

# empty dirs would be packaged as broken entries
find "$OUT/$NAME" -type d -empty -delete

echo "=== files in package ==="
find "$OUT/$NAME" -type f | wc -l

echo "=== zip ==="
if command -v zip >/dev/null 2>&1; then
  ( cd "$OUT" && zip -qr "$NAME.zip" "$NAME" )
else
  /c/Windows/system32/WindowsPowerShell/v1.0/powershell.exe \
    -NoProfile -Command "Compress-Archive -Path '$(cygpath -w "$OUT/$NAME" 2>/dev/null || echo "$OUT/$NAME")' -DestinationPath '$(cygpath -w "$OUT/$NAME.zip" 2>/dev/null || echo "$OUT/$NAME.zip")' -Force"
fi
[ -f "$OUT/$NAME.zip" ] || { echo "ZIP MISSING"; exit 1; }

echo "=== sha256 ==="
( cd "$OUT" && sha256sum "$NAME.zip" > "$NAME.zip.sha256" && cat "$NAME.zip.sha256" )

echo "=== size ==="
ls -lh "$OUT/$NAME.zip"
echo "ALL OK: $OUT/$NAME.zip"
