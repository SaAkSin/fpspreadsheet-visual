#!/bin/sh
# Replaces the units that come from FPSpreadsheet with those of a release.
# Usage: scripts/update.sh 2.0.0
# Then look at the changes with git diff, run tests/run.sh, and change the version in README.md.
# When arti.patch no longer fits, look at each change again.
set -e
if [ $# -ne 1 ]; then
  echo "Usage: $0 <version of FPSpreadsheet>" >&2
  exit 2
fi
VERSION=$1
cd "$(dirname "$0")/.."
PATCH=$(pwd)/scripts/arti.patch
WORK=$(mktemp -d)
trap 'rm -rf "$WORK"' EXIT
trap 'exit 1' HUP INT TERM
curl -fsSL -o "$WORK/fps.zip" "https://downloads.sourceforge.net/project/lazarus-ccr/FPSpreadsheet/fpspreadsheet-$VERSION.zip"
unzip -q "$WORK/fps.zip" -d "$WORK"
FROM=$WORK/FPSpreadsheet
mkdir -p "$WORK/new/src"
# fpsStockSeries is left out, because TAChart has its candlesticks by now. The other units in
# src are new, and have nothing to replace.
for file in fpsactions.pas fpspreadsheetchart.pas fpspreadsheetctrls.pas fpspreadsheetgrid.pas \
  fpsvisualutils.pas; do
  tr -d '\r' < "$FROM/source/visual/$file" > "$WORK/new/src/$file"
done
(cd "$WORK/new" && GIT_CEILING_DIRECTORIES="$WORK" git apply --whitespace=nowarn "$PATCH")
cp "$WORK/new/src/"*.pas src/
find src -type f -exec chmod 644 {} +
echo "src has the controls of FPSpreadsheet $VERSION."
