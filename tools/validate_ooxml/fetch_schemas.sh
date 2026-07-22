#!/usr/bin/env bash
# Vendors the ISO/IEC 29500-4:2016 Transitional schema bundle from anthropics/skills.
set -euo pipefail
cd "$(dirname "$0")"
mkdir -p schemas
BASE="https://raw.githubusercontent.com/anthropics/skills/main/skills/pptx/scripts/office/schemas/ISO-IEC29500-4_2016"
FILES=(
  dml-chart.xsd dml-chartDrawing.xsd dml-diagram.xsd dml-lockedCanvas.xsd
  dml-main.xsd dml-picture.xsd dml-spreadsheetDrawing.xsd dml-wordprocessingDrawing.xsd
  pml.xsd shared-additionalCharacteristics.xsd shared-bibliography.xsd
  shared-commonSimpleTypes.xsd shared-customXmlDataProperties.xsd
  shared-customXmlSchemaProperties.xsd shared-documentPropertiesCustom.xsd
  shared-documentPropertiesExtended.xsd shared-documentPropertiesVariantTypes.xsd
  shared-math.xsd shared-relationshipReference.xsd sml.xsd
  vml-main.xsd vml-officeDrawing.xsd vml-presentationDrawing.xsd
  vml-spreadsheetDrawing.xsd vml-wordprocessingDrawing.xsd wml.xsd xml.xsd
)
for f in "${FILES[@]}"; do
  echo "fetching $f"
  curl -fsSL "$BASE/$f" -o "schemas/$f"
done
echo "done: ${#FILES[@]} files"
