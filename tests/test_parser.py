"""Tests for PPTX parser."""

import json
import pytest
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptdsl.parser.pptx_parser import PPTXParser
from pptdsl.builder.pptx_builder import PPTXBuilder


def make_simple_pptx(tmp_path: Path) -> Path:
    """Create a minimal PPTX for testing."""
    prs = Presentation()
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)
    txBox = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
    txBox.text_frame.text = "Hello World"
    path = tmp_path / "test.pptx"
    prs.save(str(path))
    return path


def test_parser_file_not_found():
    """Parser raises FileNotFoundError for missing file."""
    with pytest.raises(FileNotFoundError):
        PPTXParser("/nonexistent/path.pptx")


def test_parse_basic_presentation(tmp_path):
    """Parsing returns a dict with expected top-level keys."""
    pptx_path = make_simple_pptx(tmp_path)
    parser = PPTXParser(pptx_path)
    data = parser.parse()

    assert "slides" in data
    assert "slide_size" in data
    assert isinstance(data["slides"], list)
    assert len(data["slides"]) == 1


def test_parse_slide_size(tmp_path):
    """Slide size is parsed as inches."""
    pptx_path = make_simple_pptx(tmp_path)
    parser = PPTXParser(pptx_path)
    data = parser.parse()

    size = data["slide_size"]
    assert size["width"] > 0
    assert size["height"] > 0


def test_parse_text_content(tmp_path):
    """Text content is correctly extracted from shapes."""
    pptx_path = make_simple_pptx(tmp_path)
    parser = PPTXParser(pptx_path)
    data = parser.parse()

    slide = data["slides"][0]
    assert len(slide["shapes"]) >= 1

    # Find the text box shape
    texts = []
    for shape in slide["shapes"]:
        tf = shape.get("text_frame") or shape.get("shape", {}).get("text_frame")
        if tf:
            for para in tf.get("paragraphs", []):
                for run in para.get("runs", []):
                    texts.append(run["text"])

    assert "Hello World" in texts


def test_parse_shapes_have_position(tmp_path):
    """All shapes have position data."""
    pptx_path = make_simple_pptx(tmp_path)
    parser = PPTXParser(pptx_path)
    data = parser.parse()

    for shape in data["slides"][0]["shapes"]:
        pos = shape.get("position") or shape.get("shape", {}).get("position")
        assert pos is not None
        assert "left" in pos
        assert "top" in pos
        assert "width" in pos
        assert "height" in pos


def test_parse_layout_name(tmp_path):
    """Slide layout name is captured."""
    pptx_path = make_simple_pptx(tmp_path)
    parser = PPTXParser(pptx_path)
    data = parser.parse()

    layout = data["slides"][0]["layout"]
    assert "name" in layout
    assert isinstance(layout["name"], str)


def test_parse_notes(tmp_path):
    """Notes field is present (empty for slides without notes)."""
    pptx_path = make_simple_pptx(tmp_path)
    parser = PPTXParser(pptx_path)
    data = parser.parse()

    assert "notes" in data["slides"][0]
