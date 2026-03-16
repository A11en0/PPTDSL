"""PPTX Parser - Extract PowerPoint content to DSL format.

This module provides the main parser class that converts .pptx files
into structured DSL format using python-pptx and direct XML parsing.
"""

from pathlib import Path
from typing import Any, Dict, List, Optional, Union
import base64
import logging
from io import BytesIO

from pptx import Presentation
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.enum.text import PP_ALIGN
from pptx.enum.dml import MSO_COLOR_TYPE
from pptx.oxml.ns import qn

from pptdsl.schema.dsl_schema import (
    DSLPresentation,
    DSLSlide,
    DSLSlideLayout,
    DSLSlideSize,
    DSLShape,
    DSLPosition,
    DSLTextFrame,
    DSLParagraph,
    DSLRun,
    DSLFont,
    DSLColor,
    DSLPicture,
    DSLTable,
    DSLTableCell,
    DSLChart,
    DSLGroupShape,
    ShapeType,
    TextAlignment,
)
from pptdsl.xml_parser.xml_extractor import XMLExtractor


class PPTXParser:
    """Parse PowerPoint files into DSL format."""

    def __init__(self, pptx_path: Union[str, Path]):
        """Initialize parser with a PPTX file path.

        Args:
            pptx_path: Path to the .pptx file to parse
        """
        self.pptx_path = Path(pptx_path)
        if not self.pptx_path.exists():
            raise FileNotFoundError(f"PPTX file not found: {pptx_path}")

        self.presentation = Presentation(str(self.pptx_path))
        self.xml_extractor = XMLExtractor(str(self.pptx_path))

    def parse(self) -> Dict[str, Any]:
        """Parse the entire presentation into DSL format.

        Returns:
            Dictionary representation of the presentation
        """
        dsl_pres = DSLPresentation(
            title=self._get_core_property("title") or "",
            author=self._get_core_property("author") or "",
            subject=self._get_core_property("subject") or "",
            keywords=self._get_core_property("keywords") or "",
            comments=self._get_core_property("comments") or "",
            slide_size=self._parse_slide_size(),
            slides=[self._parse_slide(slide, idx) for idx, slide in enumerate(self.presentation.slides)]
        )

        return dsl_pres.to_dict()

    def _get_core_property(self, prop_name: str) -> Optional[str]:
        """Get core document property."""
        try:
            return getattr(self.presentation.core_properties, prop_name, None)
        except Exception:
            return None

    def _parse_slide_size(self) -> DSLSlideSize:
        """Parse slide dimensions (inches + EMU for lossless round-trip)."""
        width_emu = int(self.presentation.slide_width)
        height_emu = int(self.presentation.slide_height)
        width = width_emu / 914400  # EMU to inches
        height = height_emu / 914400
        return DSLSlideSize(width=width, height=height, width_emu=width_emu, height_emu=height_emu)

    def _parse_slide(self, slide: Any, slide_id: int) -> DSLSlide:
        """Parse a single slide."""
        layout_name = slide.slide_layout.name
        # slide_layout_id is not always available; use index as fallback
        try:
            layout_id = slide.slide_layout.slide_layout_id
        except AttributeError:
            layout_id = 0

        layout = DSLSlideLayout(name=layout_name, layout_id=layout_id)

        shapes = []
        for shape in slide.shapes:
            parsed_shape = self._parse_shape(shape, slide=slide)
            if parsed_shape:
                shapes.append(parsed_shape)

        # Get notes
        notes_text = ""
        if slide.has_notes_slide:
            notes_text = slide.notes_slide.notes_text_frame.text

        return DSLSlide(
            slide_id=slide_id,
            layout=layout,
            shapes=shapes,
            notes=notes_text
        )

    def _parse_shape(
        self,
        shape: Any,
        parent_chOff: Optional[tuple] = None,
        slide: Any = None,
    ) -> Optional[Union[DSLShape, DSLPicture, DSLTable, DSLChart, DSLGroupShape]]:
        """Parse a shape based on its type.

        When shape is inside a group, pass parent_chOff=(x, y) so position is stored
        relative to the group's child coordinate system (correct for rebuild).
        """
        try:
            left, top = shape.left, shape.top
            if parent_chOff is not None:
                left = left - parent_chOff[0]
                top = top - parent_chOff[1]
            position = DSLPosition(
                left=left,
                top=top,
                width=shape.width,
                height=shape.height,
            )

            # Determine shape type and parse accordingly
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                return self._parse_group_shape(shape, position, slide=slide)
            elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                return self._parse_picture(shape, position)
            elif shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                return self._parse_table(shape, position)
            elif shape.shape_type == MSO_SHAPE_TYPE.CHART:
                return self._parse_chart(shape, position)
            else:
                return self._parse_basic_shape(shape, position, slide=slide)
        except Exception as e:
            # Log error and continue
            print(f"Warning: Failed to parse shape {shape.name}: {e}")
            return None

    def _parse_basic_shape(self, shape: Any, position: DSLPosition, slide: Any = None) -> DSLShape:
        """Parse a basic shape (text box, auto shape, etc.)."""
        shape_type = self._determine_shape_type(shape)

        text_frame = None
        if shape.has_text_frame:
            text_frame = self._parse_text_frame(shape.text_frame, shape=shape, slide=slide)

        fill_color = self._parse_fill_color(shape)
        line_color = self._parse_line_color(shape)

        return DSLShape(
            shape_id=shape.shape_id,
            name=shape.name,
            shape_type=shape_type,
            position=position,
            rotation=shape.rotation,
            text_frame=text_frame,
            fill_color=fill_color,
            line_color=line_color,
            line_width=shape.line.width / 12700 if hasattr(shape, 'line') and shape.line and shape.line.width else 0.0,
            shadow=hasattr(shape, 'shadow') and shape.shadow.inherit,
            hidden=False
        )

    def _parse_text_frame(self, text_frame: Any, shape: Any = None, slide: Any = None) -> DSLTextFrame:
        """Parse text frame with paragraphs. If shape is a placeholder (e.g. ctrTitle), use its default alignment when paragraph has no algn."""
        default_alignment = self._get_placeholder_default_alignment(shape)
        paragraphs = [
            self._parse_paragraph(p, default_alignment=default_alignment, shape=shape, slide=slide)
            for p in text_frame.paragraphs
        ]
        vertical_anchor = self._parse_vertical_anchor(
            getattr(text_frame, 'vertical_anchor', None)
        )
        return DSLTextFrame(
            paragraphs=paragraphs,
            margin_left=text_frame.margin_left if text_frame.margin_left else 0,
            margin_right=text_frame.margin_right if text_frame.margin_right else 0,
            margin_top=text_frame.margin_top if text_frame.margin_top else 0,
            margin_bottom=text_frame.margin_bottom if text_frame.margin_bottom else 0,
            word_wrap=text_frame.word_wrap,
            auto_size=text_frame.auto_size != 0,
            vertical_anchor=vertical_anchor,
        )

    def _parse_vertical_anchor(self, anchor: Any) -> Optional[str]:
        """Parse vertical_anchor to 'top' | 'middle' | 'bottom'."""
        if anchor is None:
            return None
        s = str(anchor).strip().lower()
        if 'middle' in s or 'ctr' in s or 'center' in s:
            return 'middle'
        if 'bottom' in s:
            return 'bottom'
        if 'top' in s:
            return 'top'
        return None

    def _get_placeholder_default_alignment(self, shape: Any) -> Optional[TextAlignment]:
        """For center-title placeholder, default to center when slide XML has no algn."""
        if shape is None or not getattr(shape, 'is_placeholder', False):
            return None
        try:
            ph_type = getattr(shape.placeholder_format, 'type', None)
            if ph_type == PP_PLACEHOLDER.CENTER_TITLE:
                return TextAlignment.CENTER
        except Exception:
            pass
        return None

    def _parse_paragraph(
        self,
        paragraph: Any,
        default_alignment: Optional[TextAlignment] = None,
        shape: Any = None,
        slide: Any = None,
    ) -> DSLParagraph:
        """Parse paragraph with runs. When paragraph.alignment is None (inherited), use default_alignment e.g. for ctrTitle."""
        runs = [self._parse_run(run, paragraph, shape=shape, slide=slide) for run in paragraph.runs]

        alignment_map = {
            PP_ALIGN.LEFT: TextAlignment.LEFT,
            PP_ALIGN.CENTER: TextAlignment.CENTER,
            PP_ALIGN.RIGHT: TextAlignment.RIGHT,
            PP_ALIGN.JUSTIFY: TextAlignment.JUSTIFY,
        }
        alignment = alignment_map.get(paragraph.alignment, default_alignment or TextAlignment.LEFT)

        return DSLParagraph(
            runs=runs,
            alignment=alignment,
            level=paragraph.level,
            space_before=paragraph.space_before.pt if paragraph.space_before else 0.0,
            space_after=paragraph.space_after.pt if paragraph.space_after else 0.0,
            line_spacing=paragraph.line_spacing if paragraph.line_spacing else 1.0
        )

    def _get_effective_font_bool(
        self, run: Any, paragraph: Any, attr: str, shape: Any = None, slide: Any = None
    ) -> bool:
        """Resolve bold/italic from run, paragraph defRPr, lstStyle lvl defRPr, or layout placeholder defRPr."""
        # 1) Run's rPr (read-only)
        if hasattr(run, "_r"):
            rpr_el = run._r.find(qn("a:rPr"))
            if rpr_el is not None:
                val = rpr_el.get(attr)
                if val is not None:
                    return val in ("1", "true", "True")
        # 2) Paragraph's pPr.defRPr (read-only)
        if hasattr(paragraph, "_p"):
            pPr = paragraph._p.find(qn("a:pPr"))
            if pPr is not None:
                defRPr = pPr.find(qn("a:defRPr"))
                if defRPr is not None:
                    val = defRPr.get(attr)
                    if val is not None:
                        return val in ("1", "true", "True")
            # 3) txBody lstStyle lvlNpPr.defRPr (paragraph level 0 -> lvl1pPr)
            level = getattr(paragraph, "level", 0)
            tx_body = getattr(paragraph, "parent", None) and getattr(paragraph.parent, "_txBody", None)
            if tx_body is not None:
                lst_style = tx_body.find(qn("a:lstStyle"))
                if lst_style is not None:
                    lvl_idx = min(level + 1, 9)
                    lvl_pr = lst_style.find(qn(f"a:lvl{lvl_idx}pPr"))
                    if lvl_pr is not None:
                        def_r_pr = lvl_pr.find(qn("a:defRPr"))
                        if def_r_pr is not None:
                            val = def_r_pr.get(attr)
                            if val is not None:
                                return val in ("1", "true", "True")
        # 4) Layout placeholder: 若当前 shape 是占位符，从 slide layout 同类型占位符取 defRPr
        if attr == "b" and shape is not None and slide is not None and getattr(shape, "is_placeholder", False):
            try:
                layout = slide.slide_layout
                ph_type = getattr(shape.placeholder_format, "type", None)
                if ph_type is not None and layout is not None:
                    for lo_shape in layout.shapes:
                        if not getattr(lo_shape, "is_placeholder", False):
                            continue
                        if getattr(lo_shape.placeholder_format, "type", None) != ph_type:
                            continue
                        if not getattr(lo_shape, "has_text_frame", False):
                            continue
                        tx = getattr(lo_shape, "_txBody", None) or getattr(lo_shape.text_frame, "_txBody", None)
                        if tx is None:
                            continue
                        lst = tx.find(qn("a:lstStyle"))
                        if lst is None:
                            continue
                        lvl1 = lst.find(qn("a:lvl1pPr"))
                        if lvl1 is not None:
                            def_r = lvl1.find(qn("a:defRPr"))
                            if def_r is not None:
                                val = def_r.get(attr)
                                if val is not None:
                                    return val in ("1", "true", "True")
                        break
            except Exception:
                pass
        return False

    # 常见节标题：XML 中常无显式 b="1"，按惯例视为加粗（仅当占位符且段落单 run 时应用）
    _SECTION_HEADER_TITLES = frozenset({
        "background", "table reasoning", "introduction", "related work", "method", "methods",
        "experiments", "results", "conclusion", "references", "abstract", "overview",
        "preliminaries", "approach", "framework", "discussion", "summary",
    })

    def _parse_run(self, run: Any, paragraph: Any = None, shape: Any = None, slide: Any = None) -> DSLRun:
        """Parse text run with formatting. Resolves bold/italic from run, paragraph defRPr, lstStyle, or layout."""
        bold = run.font.bold if run.font.bold is not None else (
            self._get_effective_font_bool(run, paragraph, "b", shape=shape, slide=slide) if paragraph is not None else False
        )
        italic = run.font.italic if run.font.italic is not None else (
            self._get_effective_font_bool(run, paragraph, "i", shape=shape, slide=slide) if paragraph is not None else False
        )
        # 启发式：段落仅含单 run 且内容为常见节标题时视为加粗（如 Background、Table Reasoning）
        if not bold and paragraph is not None:
            runs = list(paragraph.runs)
            if len(runs) == 1 and run.text and run.text.strip().lower() in self._SECTION_HEADER_TITLES:
                bold = True
        # Underline in OOXML is an enum (e.g. "sng"), not a boolean; we only resolve b/i from defRPr
        underline = bool(run.font.underline) if run.font.underline is not None else False
        font = DSLFont(
            name=run.font.name or "Calibri",
            size=run.font.size.pt if run.font.size else 18.0,
            bold=bold,
            italic=italic,
            underline=underline,
            color=self._parse_font_color(run.font)
        )

        hyperlink = None
        if hasattr(run, 'hyperlink') and run.hyperlink.address:
            hyperlink = run.hyperlink.address

        return DSLRun(text=run.text, font=font, hyperlink=hyperlink)

    def _parse_picture(self, shape: Any, position: DSLPosition) -> DSLPicture:
        """Parse picture shape."""
        base_shape = self._parse_basic_shape(shape, position)
        base_shape.shape_type = ShapeType.PICTURE

        # Extract image data
        image = shape.image
        image_bytes = image.blob
        image_data = base64.b64encode(image_bytes).decode('utf-8')

        return DSLPicture(
            shape=base_shape,
            image_data=image_data,
            image_format=image.ext,
            crop_left=shape.crop_left if hasattr(shape, 'crop_left') else 0.0,
            crop_right=shape.crop_right if hasattr(shape, 'crop_right') else 0.0,
            crop_top=shape.crop_top if hasattr(shape, 'crop_top') else 0.0,
            crop_bottom=shape.crop_bottom if hasattr(shape, 'crop_bottom') else 0.0
        )

    def _get_group_chOff(self, group_shape: Any) -> tuple:
        """Get group's chOff (child coordinate system origin) from XML. Returns (x, y) in EMU."""
        el = getattr(group_shape, "_element", None)
        if el is None:
            return (group_shape.left, group_shape.top)
        grp_sp_pr = el.find(qn("p:grpSpPr"))
        if grp_sp_pr is None:
            return (group_shape.left, group_shape.top)
        xfrm = grp_sp_pr.find(qn("a:xfrm"))
        if xfrm is None:
            return (group_shape.left, group_shape.top)
        ch_off = xfrm.find(qn("a:chOff"))
        if ch_off is None:
            return (group_shape.left, group_shape.top)
        try:
            x = int(ch_off.get("x", group_shape.left) or group_shape.left)
            y = int(ch_off.get("y", group_shape.top) or group_shape.top)
        except (TypeError, ValueError):
            return (group_shape.left, group_shape.top)
        return (x, y)

    def _get_group_chExt(self, group_shape: Any) -> Optional[tuple]:
        """Get group's chExt (child coordinate system extent) from XML. Returns (cx, cy) in EMU or None."""
        el = getattr(group_shape, "_element", None)
        if el is None:
            return None
        grp_sp_pr = el.find(qn("p:grpSpPr"))
        if grp_sp_pr is None:
            return None
        xfrm = grp_sp_pr.find(qn("a:xfrm"))
        if xfrm is None:
            return None
        ch_ext = xfrm.find(qn("a:chExt"))
        if ch_ext is None:
            return None
        try:
            cx = int(ch_ext.get("cx", 0) or 0)
            cy = int(ch_ext.get("cy", 0) or 0)
        except (TypeError, ValueError):
            return None
        return (cx, cy)

    def _parse_group_shape(self, shape: Any, position: DSLPosition, slide: Any = None) -> DSLGroupShape:
        """Parse group shape with recursive child parsing."""
        base_shape = self._parse_basic_shape(shape, position)
        base_shape.shape_type = ShapeType.GROUP

        ch_off = self._get_group_chOff(shape)
        ch_ext_tup = self._get_group_chExt(shape)

        # Recursively parse child shapes with position relative to group's chOff
        child_shapes = []
        for child_shape in shape.shapes:
            parsed_child = self._parse_shape(child_shape, parent_chOff=ch_off, slide=slide)
            if parsed_child:
                child_shapes.append(parsed_child)

        ch_off_dict: Optional[Dict[str, int]] = {"x": ch_off[0], "y": ch_off[1]} if ch_off else None
        ch_ext_dict: Optional[Dict[str, int]] = (
            {"cx": ch_ext_tup[0], "cy": ch_ext_tup[1]} if ch_ext_tup else None
        )
        return DSLGroupShape(
            shape=base_shape,
            shapes=child_shapes,
            ch_off=ch_off_dict,
            ch_ext=ch_ext_dict,
        )

    def _parse_table(self, shape: Any, position: DSLPosition) -> DSLTable:
        """Parse table shape."""
        base_shape = self._parse_basic_shape(shape, position)
        base_shape.shape_type = ShapeType.TABLE

        table = shape.table
        cells = []
        for row in table.rows:
            cell_row = []
            for cell in row.cells:
                cell_row.append(self._parse_table_cell(cell))
            cells.append(cell_row)

        return DSLTable(
            shape=base_shape,
            rows=len(table.rows),
            cols=len(table.columns),
            cells=cells,
            first_row_header=table.first_row if hasattr(table, 'first_row') else False,
            first_col_header=table.first_col if hasattr(table, 'first_col') else False
        )

    def _parse_table_cell(self, cell: Any) -> DSLTableCell:
        """Parse table cell."""
        text_frame = self._parse_text_frame(cell.text_frame)

        return DSLTableCell(
            text_frame=text_frame,
            fill_color=self._parse_fill_color(cell),
            vertical_anchor=cell.vertical_anchor if hasattr(cell, 'vertical_anchor') else "top"
        )

    def _parse_chart(self, shape: Any, position: DSLPosition) -> DSLChart:
        """Parse chart shape with comprehensive data extraction."""
        logger = logging.getLogger(__name__)
        base_shape = self._parse_basic_shape(shape, position)
        base_shape.shape_type = ShapeType.CHART

        chart = shape.chart
        chart_data = {
            "categories": [],
            "series": []
        }

        # Extract series data with proper error handling
        try:
            if hasattr(chart, 'plots') and chart.plots:
                for plot in chart.plots:
                    try:
                        for series in plot.series:
                            series_info = {
                                "name": series.name if hasattr(series, 'name') else "",
                                "values": []
                            }

                            # Extract values safely
                            try:
                                if hasattr(series, 'values') and series.values:
                                    series_info["values"] = list(series.values)
                            except Exception as e:
                                logger.warning(f"Failed to extract series values: {e}")

                            chart_data["series"].append(series_info)
                    except Exception as e:
                        logger.error(f"Failed to extract series from plot: {e}")

                # Extract categories
                try:
                    if hasattr(chart, 'plots') and chart.plots:
                        first_plot = chart.plots[0]
                        if hasattr(first_plot, 'categories') and first_plot.categories:
                            chart_data["categories"] = list(first_plot.categories)
                except Exception as e:
                    logger.warning(f"Failed to extract categories: {e}")

        except Exception as e:
            logger.error(f"Failed to extract chart data: {e}")

        # Extract chart title
        title = ""
        has_title = False
        try:
            if hasattr(chart, 'has_title'):
                has_title = chart.has_title
            if has_title and hasattr(chart, 'chart_title'):
                chart_title = chart.chart_title
                if hasattr(chart_title, 'text_frame') and chart_title.text_frame:
                    title = chart_title.text_frame.text
        except Exception as e:
            logger.warning(f"Failed to extract chart title: {e}")

        # Extract legend properties
        has_legend = True
        legend_position = None
        legend_font = None
        try:
            if hasattr(chart, 'has_legend'):
                has_legend = chart.has_legend
            if has_legend and hasattr(chart, 'legend'):
                legend = chart.legend
                if hasattr(legend, 'position'):
                    legend_position = str(legend.position)
                if hasattr(legend, 'font'):
                    try:
                        legend_font = self._parse_font(legend.font)
                    except Exception as e:
                        logger.warning(f"Failed to extract legend font: {e}")
        except Exception as e:
            logger.warning(f"Failed to extract legend properties: {e}")

        # Extract axis titles and properties
        axis_titles = {}
        axis_properties = {}
        try:
            if hasattr(chart, 'category_axis'):
                cat_axis = chart.category_axis
                if hasattr(cat_axis, 'has_title') and cat_axis.has_title:
                    if hasattr(cat_axis, 'axis_title') and cat_axis.axis_title:
                        if hasattr(cat_axis.axis_title, 'text_frame'):
                            axis_titles["category"] = cat_axis.axis_title.text_frame.text

                # Extract category axis properties
                cat_props = {}
                if hasattr(cat_axis, 'minimum_scale'):
                    cat_props["min"] = cat_axis.minimum_scale
                if hasattr(cat_axis, 'maximum_scale'):
                    cat_props["max"] = cat_axis.maximum_scale
                if cat_props:
                    axis_properties["category"] = cat_props

        except Exception as e:
            logger.warning(f"Failed to extract category axis: {e}")

        try:
            if hasattr(chart, 'value_axis'):
                val_axis = chart.value_axis
                if hasattr(val_axis, 'has_title') and val_axis.has_title:
                    if hasattr(val_axis, 'axis_title') and val_axis.axis_title:
                        if hasattr(val_axis.axis_title, 'text_frame'):
                            axis_titles["value"] = val_axis.axis_title.text_frame.text

                # Extract value axis properties
                val_props = {}
                if hasattr(val_axis, 'minimum_scale'):
                    val_props["min"] = val_axis.minimum_scale
                if hasattr(val_axis, 'maximum_scale'):
                    val_props["max"] = val_axis.maximum_scale
                if hasattr(val_axis, 'major_unit'):
                    val_props["major_unit"] = val_axis.major_unit
                if val_props:
                    axis_properties["value"] = val_props

        except Exception as e:
            logger.warning(f"Failed to extract value axis: {e}")

        # Extract data labels configuration
        data_labels_visible = False
        data_labels_position = None
        try:
            if hasattr(chart, 'plots') and chart.plots:
                first_plot = chart.plots[0]
                if hasattr(first_plot, 'has_data_labels'):
                    data_labels_visible = first_plot.has_data_labels
                if data_labels_visible and hasattr(first_plot, 'data_labels'):
                    data_labels = first_plot.data_labels
                    if hasattr(data_labels, 'position'):
                        data_labels_position = str(data_labels.position)
        except Exception as e:
            logger.warning(f"Failed to extract data labels: {e}")

        # Extract chart style
        chart_style = None
        try:
            if hasattr(chart, 'chart_style'):
                chart_style = chart.chart_style
        except Exception as e:
            logger.warning(f"Failed to extract chart style: {e}")

        # Extract series colors
        series_colors = []
        try:
            if hasattr(chart, 'plots') and chart.plots:
                for plot in chart.plots:
                    for series in plot.series:
                        try:
                            if hasattr(series, 'format') and hasattr(series.format, 'fill'):
                                fill = series.format.fill
                                if hasattr(fill, 'fore_color'):
                                    color = self._parse_color(fill.fore_color)
                                    series_colors.append(color)
                                else:
                                    series_colors.append(None)
                            else:
                                series_colors.append(None)
                        except Exception as e:
                            logger.warning(f"Failed to extract series color: {e}")
                            series_colors.append(None)
        except Exception as e:
            logger.warning(f"Failed to extract series colors: {e}")

        return DSLChart(
            shape=base_shape,
            chart_type=str(chart.chart_type) if hasattr(chart, 'chart_type') else "unknown",
            chart_data=chart_data,
            has_legend=has_legend,
            has_title=has_title,
            title=title,
            legend_position=legend_position,
            legend_font=legend_font,
            axis_titles=axis_titles,
            axis_properties=axis_properties,
            data_labels_visible=data_labels_visible,
            data_labels_position=data_labels_position,
            chart_style=chart_style,
            series_colors=series_colors
        )

    def _determine_shape_type(self, shape: Any) -> ShapeType:
        """Determine DSL shape type from python-pptx shape."""
        if shape.shape_type == MSO_SHAPE_TYPE.PLACEHOLDER:
            return ShapeType.PLACEHOLDER
        elif shape.shape_type == MSO_SHAPE_TYPE.TEXT_BOX:
            return ShapeType.TEXT_BOX
        elif shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            return ShapeType.GROUP
        else:
            return ShapeType.AUTO_SHAPE

    def _parse_fill_color(self, shape: Any) -> Optional[DSLColor]:
        """Parse fill color from shape."""
        try:
            if hasattr(shape, 'fill') and shape.fill.type == 1:  # SOLID
                color = shape.fill.fore_color
                return self._color_to_dsl(color)
        except Exception:
            pass
        return None

    def _parse_line_color(self, shape: Any) -> Optional[DSLColor]:
        """Parse line color from shape."""
        try:
            if hasattr(shape, 'line') and shape.line.fill.type == 1:  # SOLID
                color = shape.line.color
                return self._color_to_dsl(color)
        except Exception:
            pass
        return None

    def _parse_color(self, color: Any) -> Optional[DSLColor]:
        """Alias for _color_to_dsl for use in chart extraction."""
        return self._color_to_dsl(color)

    def _parse_font(self, font: Any) -> Optional[Dict[str, Any]]:
        """Parse a python-pptx font object into a dict of font properties."""
        try:
            result = {}
            if hasattr(font, 'name') and font.name:
                result['name'] = font.name
            if hasattr(font, 'size') and font.size:
                result['size'] = font.size.pt
            if hasattr(font, 'bold') and font.bold is not None:
                result['bold'] = font.bold
            if hasattr(font, 'italic') and font.italic is not None:
                result['italic'] = font.italic
            color = self._parse_font_color(font)
            if color:
                result['color'] = {'rgb': color.rgb} if color.rgb else {'theme_color': color.theme_color}
            return result if result else None
        except Exception:
            return None

    def _parse_font_color(self, font: Any) -> Optional[DSLColor]:
        """Parse font color (RGB or theme color + brightness)."""
        try:
            if not hasattr(font, 'color') or font.color.type is None:
                return None
            return self._color_to_dsl(font.color)
        except Exception:
            pass
        return None

    def _color_to_dsl(self, color: Any) -> DSLColor:
        """Convert python-pptx color to DSL color (RGB or theme_color + brightness)."""
        try:
            if color.type == MSO_COLOR_TYPE.RGB and hasattr(color, 'rgb') and color.rgb is not None:
                rgb = color.rgb
                return DSLColor(rgb=f"#{rgb[0]:02x}{rgb[1]:02x}{rgb[2]:02x}")
            if color.type == MSO_COLOR_TYPE.SCHEME and hasattr(color, 'theme_color'):
                brightness = getattr(color, 'brightness', 0.0) or 0.0
                return DSLColor(theme_color=str(color.theme_color), brightness=float(brightness))
        except Exception:
            pass
        return DSLColor()
