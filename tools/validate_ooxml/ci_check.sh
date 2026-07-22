#!/usr/bin/env bash
# CI gate: generate a real pptxgenjs deck and validate it against the raw XSD
# schemas. Run from repo root (or anywhere). Requires: node, python+lxml.
#
# validate.py itself stays fully UNFILTERED (prints every violation). The gate
# below applies ONE documented allowance so it can be used as an automated pass/
# fail check: it PASSES when the only finding is a single known-benign one, and
# FAILS on anything new.
#
# ALLOWED (known-benign) findings — keep this list tiny and each entry justified:
#   * presentation.xml / notesMasterIdLst ordering:
#       pptxgenjs emits <p:notesMasterIdLst> after <p:sldIdLst>, which the XSD
#       (CT_Presentation) rejects, but a real deck with this ordering opens
#       CLEAN in real PowerPoint (verified 2026-07-22). pptxgenjs orders it this
#       way on purpose. This is an XSD-vs-PowerPoint false positive, not a bug.
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
PY="${PYTHON:-python3}"
DECK="$(mktemp -t ci_deck_XXXXXX.pptx)"
trap 'rm -f "$DECK"' EXIT

node "$ROOT/tools/validate_ooxml/make_fixture.js" "$DECK"

# Run the unfiltered validator; capture its findings (stdout) and exit code.
set +e
OUT="$("$PY" "$ROOT/tools/validate_ooxml/validate.py" "$DECK")"
CODE=$?
set -e

# Always show the full, unfiltered report.
printf '%s\n' "$OUT"

if [ "$CODE" -eq 0 ]; then
  echo "GATE PASS: no schema violations."
  exit 0
fi
if [ "$CODE" -ne 1 ]; then
  # 2 = usage/missing-file/bad-zip etc. — a tooling error, not a clean/dirty verdict.
  echo "GATE ERROR: validator exited $CODE (not a violation result)." >&2
  exit "$CODE"
fi

# Exit 1 = violations found. Strip the allowed known-benign finding(s) and any
# blank lines; if anything remains, those are NEW/unexpected violations -> fail.
UNEXPECTED="$(printf '%s\n' "$OUT" \
  | grep -vE 'presentation\.xml:.*notesMasterIdLst' \
  | grep -vE '^[[:space:]]*$' || true)"

if [ -n "$UNEXPECTED" ]; then
  echo "GATE FAIL: unexpected schema violation(s) beyond the known allowlist:" >&2
  printf '%s\n' "$UNEXPECTED" >&2
  exit 1
fi

echo "GATE PASS: only the known-benign notesMasterIdLst ordering present (see header)."
exit 0
