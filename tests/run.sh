#!/bin/sh
# Compiles all units with the options of Arti Studio, and runs the tests without a screen.
# ARTI_STUDIO is the folder of the sources of Arti Studio, when it is not next to this one.
# LCL_COMPAT, LAZUTILS, FPSPREADSHEET and TACHART are the folders of the packages that this one
# needs, in the same way.
# Set FPC to the compiler to choose another one.
set -e
cd "$(dirname "$0")/.."
ARTI_STUDIO=${ARTI_STUDIO:-$(cd .. && pwd)/arti-studio}
if [ ! -f "$ARTI_STUDIO/src/vcl/Vcl.Controls.pas" ]; then
  echo "There is no Arti Studio in $ARTI_STUDIO. Set ARTI_STUDIO." >&2
  exit 1
fi
LCL_COMPAT=${LCL_COMPAT:-$(cd .. && pwd)/lcl-compat}
LAZUTILS=${LAZUTILS:-$(cd .. && pwd)/lazutils}
FPSPREADSHEET=${FPSPREADSHEET:-$(cd .. && pwd)/fpspreadsheet}
TACHART=${TACHART:-$(cd .. && pwd)/tachart}
for package in "$LCL_COMPAT" "$LAZUTILS" "$FPSPREADSHEET" "$TACHART"; do
  if [ ! -f "$package/arti.json" ]; then
    echo "There is no package in $package. Set LCL_COMPAT, LAZUTILS, FPSPREADSHEET and TACHART." >&2
    exit 1
  fi
done
SHEET=$FPSPREADSHEET/source
PACKAGE_PATHS="-dVCL_HEADLESS -Fusrc -Fudesign -Fu$TACHART/src -Fu$TACHART/design
  -Fu$LCL_COMPAT/src -Fu$LAZUTILS/src -Fi$LAZUTILS/src
  -Fi$SHEET -Fu$SHEET -Fu$SHEET/common -Fu$SHEET/export -Fu$SHEET/crypto
  -Fu$SHEET/crypto/3rdParty/aes -Fu$SHEET/crypto/3rdParty/fcl-hash
  -Fu$ARTI_STUDIO/src/vcl
  -Fu$ARTI_STUDIO/src/vcl/lnet -Fi$ARTI_STUDIO/src/vcl/lnet"
. scripts/fpc.sh
OUT=build/tests
rm -rf "$OUT"
mkdir -p "$OUT/design"
# The package for the palette has to name every unit.
sed -n "s|.* in '\.\./\(.*\)'.*|\1|p" packages/FPSpreadsheetVisual.dpk | sort > "$OUT/listed"
find src design -name '*.pas' | sort > "$OUT/found"
diff "$OUT/listed" "$OUT/found"
compile -v0e -gl "-FU$OUT" "-FE$OUT" tests/VisualTests.dpr
"$OUT/VisualTests"
PACKAGE_PATHS="$PACKAGE_PATHS -Fu$ARTI_STUDIO/src/ide -Fu$ARTI_STUDIO/src/packages
  -Fu$ARTI_STUDIO/src/terminal -Fu$ARTI_STUDIO/src/sql -Fu$ARTI_STUDIO/src/uml
  -Fu$ARTI_STUDIO/src/paravel/src"
compile -v0e -gl "-FU$OUT/design" "-FE$OUT" tests/DesignTests.dpr
"$OUT/DesignTests" "$(pwd)/packages/FPSpreadsheetVisual.dpk"
