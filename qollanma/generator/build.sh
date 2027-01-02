#!/bin/bash
# To'liq yig'ish: DOCX (1-o'tish) → PDF → ko'rsatkich → DOCX (2-o'tish) → yakuniy PDF
set -e
G=$(cd "$(dirname "$0")" && pwd)
W=${WORK:-/tmp/qollanma-build}
OUT=${1:-$G/../Ozbekiston-tarixi-DTM-qollanma.pdf}
mkdir -p "$W"
node "$G/build.js" "$W/p1.docx"
python3 "$G/finalize.py" "$W/p1.docx" "$W/p1f.docx" "$W/p1.pdf" >/dev/null 2>&1
python3 "$G/index.py" "$W/p1.pdf" "$G/index-terms.json" "$W/idx.json"
node "$G/build.js" "$W/p2.docx" "$W/idx.json"
python3 "$G/finalize.py" "$W/p2.docx" "$W/p2f.docx" "$W/p2.pdf" >/dev/null 2>&1
python3 "$G/index.py" "$W/p2.pdf" "$G/index-terms.json" "$W/idx2.json"
cp "$W/p2.pdf" "$OUT"
pdfinfo "$OUT" | grep Pages
