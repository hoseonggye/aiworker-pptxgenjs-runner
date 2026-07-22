import os, sys
import zipfile, tempfile
sys.path.insert(0, os.path.dirname(__file__))
from validate import validate_part, validate_pptx, main  # noqa: E402

PART = "ppt/slides/slide1.xml"

VALID_SLIDE = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    ' xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
    '<p:cSld><p:spTree>'
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr/>'
    '<p:sp>'
    '<p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
    '<p:spPr><a:effectLst>'
    '<a:outerShdw blurRad="50000" dist="38000" dir="2700000" rotWithShape="0">'
    '<a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr>'
    '</a:outerShdw></a:effectLst></p:spPr>'
    '<p:txBody><a:bodyPr/>'
    '<a:p><a:pPr algn="l"/><a:r><a:rPr lang="en-US"/><a:t>Hello</a:t></a:r></a:p>'
    '</p:txBody>'
    '</p:sp>'
    '</p:spTree></p:cSld>'
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
    '</p:sld>'
)


def test_valid_slide_passes():
    assert validate_part(PART, VALID_SLIDE.encode("utf-8")) == []


def test_duplicate_ppr_is_flagged():
    bad = VALID_SLIDE.replace('<a:r>', '<a:pPr algn="l"/><a:r>', 1)  # 2nd pPr
    errs = validate_part(PART, bad.encode("utf-8"))
    assert errs, "expected a schema violation for duplicate pPr"
    assert any("pPr" in e for e in errs), errs


def test_invalid_dir_is_flagged():
    bad = VALID_SLIDE.replace('dir="2700000"', 'dir="21600000"')
    errs = validate_part(PART, bad.encode("utf-8"))
    assert errs, "expected a schema violation for dir == 21600000"
    assert any("21600000" in e or "dir" in e for e in errs), errs


def test_unknown_root_is_skipped():
    assert validate_part("docProps/app.xml", b"<Properties/>") == []


# Fix 1 regression: a notes part must now be RECOGNIZED (not silently skipped).
# An incomplete <p:notes> (missing required cSld) must therefore produce errors.
def test_notes_part_is_recognized_and_validated():
    notes = (
        '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
        ' xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"></p:notes>'
    )
    errs = validate_part("ppt/notesSlides/notesSlide1.xml", notes.encode("utf-8"))
    assert errs, "an incomplete <p:notes> must be flagged (proves the root is recognized, not skipped)"


# Fix 2: a missing file returns usage/error exit code 2, NOT 1 (which means violations).
def test_missing_file_returns_2():
    assert main(["validate.py", "does-not-exist-12345.pptx"]) == 2


# Fix 3: validate_pptx aggregates across parts and the CLI exit codes are correct.
def _write_pptx(tmpdir, slide_xml):
    p = os.path.join(tmpdir, "deck.pptx")
    with zipfile.ZipFile(p, "w") as z:
        z.writestr("ppt/slides/slide1.xml", slide_xml)
    return p


def test_validate_pptx_clean_then_dirty():
    with tempfile.TemporaryDirectory() as d:
        clean = _write_pptx(d, VALID_SLIDE)
        assert validate_pptx(clean) == []
        assert main(["validate.py", clean]) == 0
        dirty = _write_pptx(d, VALID_SLIDE.replace('dir="2700000"', 'dir="21600000"'))
        assert validate_pptx(dirty), "dir=21600000 must be reported"
        assert main(["validate.py", dirty]) == 1
