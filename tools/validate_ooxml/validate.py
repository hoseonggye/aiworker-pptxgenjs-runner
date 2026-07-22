#!/usr/bin/env python3
"""Raw, unfiltered XSD validation of a .pptx against the ISO/IEC 29500-4:2016
Transitional schemas. Selects a schema per part by its root element; parts with
an unrecognized root are skipped (we cannot validate what we have no schema for).
Exit 0 when every recognized part validates, 1 otherwise (printing every error)."""
import os
import sys
import zipfile
from lxml import etree

SCHEMA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "schemas")

_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"

# root element (namespace-qualified) -> schema file
ROOT_SCHEMA = {
    f"{{{_P}}}sld": "pml.xsd",
    f"{{{_P}}}sldLayout": "pml.xsd",
    f"{{{_P}}}sldMaster": "pml.xsd",
    f"{{{_P}}}notes": "pml.xsd",
    f"{{{_P}}}notesMaster": "pml.xsd",
    f"{{{_P}}}handoutMaster": "pml.xsd",
    f"{{{_P}}}presentation": "pml.xsd",
    f"{{{_A}}}theme": "dml-main.xsd",
    f"{{{_A}}}themeOverride": "dml-main.xsd",
    f"{{{_C}}}chartSpace": "dml-chart.xsd",
}

_cache = {}


def _schema(name):
    if name not in _cache:
        # Parsing from the file path lets lxml resolve the schema's relative
        # <xsd:include>/<xsd:import> schemaLocation refs within SCHEMA_DIR.
        _cache[name] = etree.XMLSchema(etree.parse(os.path.join(SCHEMA_DIR, name)))
    return _cache[name]


def validate_part(name, data):
    """Return a list of error strings for one XML part (empty == valid/skipped)."""
    try:
        doc = etree.fromstring(data)
    except etree.XMLSyntaxError as e:
        return [f"{name}: XML syntax error: {e}"]
    schema_file = ROOT_SCHEMA.get(doc.tag)
    if not schema_file:
        return []  # ponytail: no mc:AlternateContent preprocessing yet; add
        # Choice->Fallback resolution here only if a real deck trips on mc:.
    schema = _schema(schema_file)
    if schema.validate(doc):
        return []
    return [f"{name}: {e.message} (line {e.line})" for e in schema.error_log]


def validate_pptx(path):
    errors = []
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.endswith(".xml"):
                errors.extend(validate_part(n, z.read(n)))
    return errors


def main(argv):
    if len(argv) != 2:
        print("usage: validate.py <deck.pptx>", file=sys.stderr)
        return 2
    if not os.path.isfile(argv[1]):
        print(f"error: file not found: {argv[1]}", file=sys.stderr)
        return 2
    try:
        errors = validate_pptx(argv[1])
    except zipfile.BadZipFile:
        print(f"error: not a valid .pptx (zip): {argv[1]}", file=sys.stderr)
        return 2
    for e in errors:
        print(e)
    if errors:
        print(f"\nFAIL: {len(errors)} schema violation(s)", file=sys.stderr)
        return 1
    print("OK: no schema violations")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
