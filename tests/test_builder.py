"""Tests for PPTX builder."""

import json
import pytest
from pathlib import Path
from pptx import Presentation
from pptdsl.builder.pptx_builder import PPTXBuilder
from pptdsl.parser.pptx_parser import PPTXParser


MINIMAL_DSL = {
    "title": "Test",
    "author": "Tester",
    "subject": "",
    "keywords": "",
    "comments": "",
    "slide_size": {"width": 10.0, "height": 7.5},
    "slides": [
        {
            "slide_id": 0,
            "layout": {"name": "Blank", "layout_id": 0},
            "shapes": [
                {
                    "shape_id": 1,
                    "name": "Box",
                    "shape_type": "text_box",
                    "position": {"left": 1.0, "top": 1.0, "width": 4.0, "height": 1.0},
                    "rotation": 0.0,
                    "text_frame": {
                        "paragraphs": [
                            {
                                "runs": [{"text": "Hello", "font": {"name": "Calibri", "size": 18.0, "bold": False, "italic": False, "underline": False}}],
                                "alignment": "left",
                                "level": 0,
                                "space_before": 0.0,
                                "space_after": 0.0,
                                "line_spacing": 1.0,
                            }
                        ],
                        "margin_left": 0.0,
                        "margin_right": 0.0,
                        "margin_top": 0.0,
                        "margin_bottom": 0.0,
                        "word_wrap": True,
                        "auto_size": False,
                    },
                }
            ],
            "notes": "",
        }
    ],
}


def test_builder_initialization():
    """Builder can be initialized with DSL data."""
    builder = PPTXBuilder(MINIMAL_DSL)
    assert builder.dsl_data == MINIMAL_DSL


def test_build_creates_file(tmp_path):
    """Build produces a valid .pptx file."""
    out = tmp_path / "out.pptx"
    builder = PPTXBuilder(MINIMAL_DSL)
    builder.build(str(out))
    assert out.exists()
    assert out.stat().st_size > 0


def test_build_slide_count(tmp_path):
    """Built PPTX has the correct number of slides."""
    out = tmp_path / "out.pptx"
    builder = PPTXBuilder(MINIMAL_DSL)
    builder.build(str(out))
    prs = Presentation(str(out))
    assert len(prs.slides) == 1


def test_build_text_content(tmp_path):
    """Text content is preserved in the built PPTX."""
    out = tmp_path / "out.pptx"
    builder = PPTXBuilder(MINIMAL_DSL)
    builder.build(str(out))
    prs = Presentation(str(out))
    texts = [shape.text for shape in prs.slides[0].shapes if shape.has_text_frame]
    assert any("Hello" in t for t in texts)


def test_build_slide_size(tmp_path):
    """Slide size is set correctly."""
    out = tmp_path / "out.pptx"
    builder = PPTXBuilder(MINIMAL_DSL)
    builder.build(str(out))
    prs = Presentation(str(out))
    width_inches = prs.slide_width / 914400
    height_inches = prs.slide_height / 914400
    assert abs(width_inches - 10.0) < 0.01
    assert abs(height_inches - 7.5) < 0.01


def test_roundtrip_text_preserved(tmp_path):
    """Text survives a full PPTX → DSL → PPTX roundtrip."""
    # Build original
    orig = tmp_path / "orig.pptx"
    PPTXBuilder(MINIMAL_DSL).build(str(orig))

    # Parse back
    data = PPTXParser(orig).parse()

    # Rebuild
    rebuilt = tmp_path / "rebuilt.pptx"
    PPTXBuilder(data).build(str(rebuilt))

    # Verify text in rebuilt
    prs = Presentation(str(rebuilt))
    texts = [shape.text for shape in prs.slides[0].shapes if shape.has_text_frame]
    assert any("Hello" in t for t in texts)
