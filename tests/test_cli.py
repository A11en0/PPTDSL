"""Tests for CLI."""

import json
import sys
import pytest
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches
from pptdsl.cli import main
from pptdsl.builder.pptx_builder import PPTXBuilder


MINIMAL_DSL = {
    "title": "CLI Test",
    "author": "",
    "subject": "",
    "keywords": "",
    "comments": "",
    "slide_size": {"width": 10.0, "height": 7.5},
    "slides": [
        {
            "slide_id": 0,
            "layout": {"name": "Blank", "layout_id": 0},
            "shapes": [],
            "notes": "",
        }
    ],
}


def make_pptx(tmp_path: Path) -> Path:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text_frame.text = "CLI"
    path = tmp_path / "input.pptx"
    prs.save(str(path))
    return path


def test_cli_no_args(capsys):
    """CLI with no args returns non-zero and prints help."""
    result = main.__wrapped__() if hasattr(main, '__wrapped__') else None
    # Just verify main() is callable and returns int
    import sys
    old_argv = sys.argv
    sys.argv = ["pptdsl"]
    try:
        ret = main()
        assert ret == 1
    except SystemExit as e:
        assert e.code != 0
    finally:
        sys.argv = old_argv


def test_convert_to_json(tmp_path):
    """Convert command produces a valid JSON file."""
    pptx = make_pptx(tmp_path)
    out_json = tmp_path / "out.json"

    import sys
    old_argv = sys.argv
    sys.argv = ["pptdsl", "convert", str(pptx), str(out_json)]
    try:
        ret = main()
        assert ret == 0
    finally:
        sys.argv = old_argv

    assert out_json.exists()
    data = json.loads(out_json.read_text())
    assert "slides" in data
    assert len(data["slides"]) == 1


def test_build_from_json(tmp_path):
    """Build command produces a valid PPTX from JSON."""
    json_path = tmp_path / "input.json"
    json_path.write_text(json.dumps(MINIMAL_DSL))
    out_pptx = tmp_path / "out.pptx"

    import sys
    old_argv = sys.argv
    sys.argv = ["pptdsl", "build", str(json_path), str(out_pptx)]
    try:
        ret = main()
        assert ret == 0
    finally:
        sys.argv = old_argv

    assert out_pptx.exists()
    prs = Presentation(str(out_pptx))
    assert len(prs.slides) == 1
