"""Example: Create a simple presentation programmatically."""

from pptdsl.builder.pptx_builder import PPTXBuilder

# Define a simple presentation in DSL format
dsl_data = {
    "title": "Example Presentation",
    "author": "PPTDSL",
    "subject": "Demo",
    "slide_size": {
        "width": 10.0,
        "height": 7.5
    },
    "slides": [
        {
            "slide_id": 0,
            "layout": {
                "name": "Blank",
                "layout_id": 6
            },
            "shapes": [
                {
                    "shape_id": 1,
                    "name": "Title",
                    "shape_type": "text_box",
                    "position": {
                        "left": 1.0,
                        "top": 1.0,
                        "width": 8.0,
                        "height": 1.5
                    },
                    "rotation": 0.0,
                    "text_frame": {
                        "paragraphs": [
                            {
                                "runs": [
                                    {
                                        "text": "Welcome to PPTDSL",
                                        "font": {
                                            "name": "Arial",
                                            "size": 44.0,
                                            "bold": True,
                                            "italic": False,
                                            "underline": False,
                                            "color": {
                                                "rgb": "#1F4E78"
                                            }
                                        }
                                    }
                                ],
                                "alignment": "center",
                                "level": 0
                            }
                        ],
                        "margin_left": 0.1,
                        "margin_right": 0.1,
                        "margin_top": 0.1,
                        "margin_bottom": 0.1,
                        "word_wrap": True
                    }
                },
                {
                    "shape_id": 2,
                    "name": "Content",
                    "shape_type": "text_box",
                    "position": {
                        "left": 1.5,
                        "top": 3.0,
                        "width": 7.0,
                        "height": 3.0
                    },
                    "rotation": 0.0,
                    "text_frame": {
                        "paragraphs": [
                            {
                                "runs": [
                                    {
                                        "text": "A DSL for bidirectional PowerPoint conversion",
                                        "font": {
                                            "name": "Calibri",
                                            "size": 24.0,
                                            "bold": True,
                                            "italic": False,
                                            "underline": False
                                        }
                                    }
                                ],
                                "alignment": "center",
                                "level": 0
                            },
                            {
                                "runs": [
                                    {
                                        "text": "• Parse PPTX to JSON/YAML",
                                        "font": {
                                            "name": "Calibri",
                                            "size": 18.0,
                                            "bold": True
                                        }
                                    }
                                ],
                                "alignment": "left",
                                "level": 0,
                                "space_before": 12.0
                            },
                            {
                                "runs": [
                                    {
                                        "text": "• Build PPTX from JSON/YAML",
                                        "font": {
                                            "name": "Calibri",
                                            "size": 18.0,
                                            "bold": True
                                        }
                                    }
                                ],
                                "alignment": "left",
                                "level": 0
                            },
                            {
                                "runs": [
                                    {
                                        "text": "• Full fidelity conversion",
                                        "font": {
                                            "name": "Calibri",
                                            "size": 18.0,
                                            "bold": True
                                        }
                                    }
                                ],
                                "alignment": "left",
                                "level": 0
                            }
                        ],
                        "margin_left": 0.1,
                        "margin_right": 0.1,
                        "margin_top": 0.1,
                        "margin_bottom": 0.1,
                        "word_wrap": True
                    }
                }
            ],
            "notes": "This is an example slide created with PPTDSL"
        }
    ]
}

if __name__ == "__main__":
    # Build the presentation
    builder = PPTXBuilder(dsl_data)
    builder.build("example_output.pptx")
    print("✓ Created example_output.pptx")
