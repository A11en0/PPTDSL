"""DSL schema definitions for PowerPoint elements.

This module defines the data structures that represent PowerPoint presentations
in a structured, serializable format (JSON/YAML compatible).
"""

from dataclasses import dataclass, field, asdict
from typing import Any, Dict, List, Optional, Union
from enum import Enum


class ShapeType(str, Enum):
    TEXT_BOX = "text_box"
    PICTURE = "picture"
    TABLE = "table"
    CHART = "chart"
    GROUP = "group"
    AUTO_SHAPE = "auto_shape"
    PLACEHOLDER = "placeholder"


class TextAlignment(str, Enum):
    LEFT = "left"
    CENTER = "center"
    RIGHT = "right"
    JUSTIFY = "justify"


@dataclass
class DSLColor:
    rgb: Optional[str] = None  # "#RRGGBB"
    theme_color: Optional[str] = None
    brightness: float = 0.0


@dataclass
class DSLFont:
    name: str = "Calibri"
    size: float = 18.0
    bold: bool = False
    italic: bool = False
    underline: bool = False
    color: Optional[DSLColor] = None


@dataclass
class DSLRun:
    text: str
    font: DSLFont = field(default_factory=DSLFont)
    hyperlink: Optional[str] = None


@dataclass
class DSLParagraph:
    runs: List[DSLRun] = field(default_factory=list)
    alignment: TextAlignment = TextAlignment.LEFT
    level: int = 0
    space_before: float = 0.0
    space_after: float = 0.0
    line_spacing: float = 1.0


@dataclass
class DSLTextFrame:
    paragraphs: List[DSLParagraph] = field(default_factory=list)
    margin_left: int = 0  # EMU
    margin_right: int = 0  # EMU
    margin_top: int = 0  # EMU
    margin_bottom: int = 0  # EMU
    word_wrap: bool = True
    auto_size: bool = False
    vertical_anchor: Optional[str] = None  # "top" | "middle" | "bottom", 垂直对齐（居中即 middle）


@dataclass
class DSLPosition:
    """Position in EMU (English Metric Units) for lossless precision.
    1 inch = 914400 EMU
    """
    left: int  # EMU
    top: int   # EMU
    width: int  # EMU
    height: int  # EMU


@dataclass
class DSLShape:
    shape_id: int
    name: str
    shape_type: ShapeType
    position: DSLPosition
    rotation: float = 0.0
    text_frame: Optional[DSLTextFrame] = None
    fill_color: Optional[DSLColor] = None
    line_color: Optional[DSLColor] = None
    line_width: float = 0.0
    shadow: bool = False
    hidden: bool = False


@dataclass
class DSLPicture:
    shape: DSLShape
    image_data: str  # Base64 encoded
    image_format: str  # "png", "jpg", etc.
    crop_left: float = 0.0
    crop_right: float = 0.0
    crop_top: float = 0.0
    crop_bottom: float = 0.0


@dataclass
class DSLTableCell:
    text_frame: DSLTextFrame
    fill_color: Optional[DSLColor] = None
    border_color: Optional[DSLColor] = None
    border_width: float = 0.0
    vertical_anchor: str = "top"
    margin_left: float = 0.1
    margin_right: float = 0.1
    margin_top: float = 0.05
    margin_bottom: float = 0.05


@dataclass
class DSLTable:
    shape: DSLShape
    rows: int
    cols: int
    cells: List[List[DSLTableCell]] = field(default_factory=list)
    first_row_header: bool = False
    first_col_header: bool = False


@dataclass
class DSLChart:
    shape: DSLShape
    chart_type: str
    chart_data: Dict[str, Any] = field(default_factory=dict)
    has_legend: bool = True
    has_title: bool = True
    title: str = ""
    # Enhanced chart properties
    legend_position: Optional[str] = None
    legend_font: Optional[DSLFont] = None
    axis_titles: Dict[str, str] = field(default_factory=dict)  # {"category": "X Axis", "value": "Y Axis"}
    axis_properties: Dict[str, Any] = field(default_factory=dict)  # min, max, scale, etc.
    data_labels_visible: bool = False
    data_labels_position: Optional[str] = None
    chart_style: Optional[int] = None
    series_colors: List[Optional[DSLColor]] = field(default_factory=list)


@dataclass
class DSLGroupShape:
    shape: DSLShape
    shapes: List[Union[DSLShape, 'DSLPicture', 'DSLTable', 'DSLChart', 'DSLGroupShape']] = field(default_factory=list)
    # Child coordinate system (OOXML chOff/chExt). If present, builder uses these for exact alignment.
    ch_off: Optional[Dict[str, int]] = None  # {"x": EMU, "y": EMU}
    ch_ext: Optional[Dict[str, int]] = None  # {"cx": EMU, "cy": EMU}


@dataclass
class DSLSlideLayout:
    name: str
    layout_id: int


@dataclass
class DSLSlide:
    slide_id: int
    layout: DSLSlideLayout
    shapes: List[Union[DSLShape, DSLPicture, DSLTable, DSLChart, DSLGroupShape]] = field(default_factory=list)
    notes: str = ""
    background_color: Optional[DSLColor] = None
    background_image: Optional[str] = None


@dataclass
class DSLSlideSize:
    width: float
    height: float
    # Optional EMU values for lossless round-trip (1 inch = 914400 EMU)
    width_emu: Optional[int] = None
    height_emu: Optional[int] = None


@dataclass
class DSLPresentation:
    slides: List[DSLSlide] = field(default_factory=list)
    slide_size: DSLSlideSize = field(default_factory=lambda: DSLSlideSize(10.0, 7.5))
    title: str = ""
    author: str = ""
    subject: str = ""
    keywords: str = ""
    comments: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "DSLPresentation":
        return cls(**data)
