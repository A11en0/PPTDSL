"""PPTX Builder - Reconstruct PowerPoint files from DSL format.

This module provides the builder class that converts DSL format back into .pptx files.
"""

from pathlib import Path
from typing import Any, Dict, List, Optional, Union
import base64
from io import BytesIO
import copy

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_VERTICAL_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_DATA_LABEL_POSITION
from pptx.oxml.ns import qn
from lxml import etree
import logging

from pptdsl.schema.dsl_schema import (
    DSLPresentation,
    DSLSlide,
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


def _theme_color_from_string(s: str):
    """Map DSL theme color string to MSO_THEME_COLOR enum (e.g. 'ACCENT_1' -> MSO_THEME_COLOR.ACCENT_1)."""
    if not s:
        return None
    name = str(s).strip()
    if "." in name:
        name = name.split(".")[-1]
    return getattr(MSO_THEME_COLOR, name, None)


def _vertical_anchor_from_string(s: str):
    """Map DSL vertical_anchor to MSO_VERTICAL_ANCHOR ('top'|'middle'|'bottom' -> enum)."""
    if not s:
        return None
    key = str(s).strip().lower()
    return {
        "top": MSO_VERTICAL_ANCHOR.TOP,
        "middle": MSO_VERTICAL_ANCHOR.MIDDLE,
        "bottom": MSO_VERTICAL_ANCHOR.BOTTOM,
    }.get(key)


class PPTXBuilder:
    """Build PowerPoint files from DSL format."""

    def __init__(self, dsl_data: Dict[str, Any], template_path: Optional[str] = None):
        """Initialize builder with DSL data.

        Args:
            dsl_data: Dictionary representation of the presentation
            template_path: Optional path to a PPTX file to use as template (preserves master/layouts)
        """
        self.dsl_data = dsl_data
        if template_path:
            # Use template file - preserves master slides and layouts
            self.presentation = Presentation(template_path)
            # Remove all existing slides (keep only master/layouts)
            while len(self.presentation.slides) > 0:
                rId = self.presentation.slides._sldIdLst[0].rId
                self.presentation.part.drop_rel(rId)
                del self.presentation.slides._sldIdLst[0]
        else:
            self.presentation = Presentation()

    def build(self, output_path: Union[str, Path]) -> None:
        """Build the PPTX file from DSL data.

        Args:
            output_path: Path where the .pptx file will be saved
        """
        output_path = Path(output_path)

        # Set slide size (prefer EMU for lossless precision when present)
        slide_size = self.dsl_data.get('slide_size', {})
        if slide_size:
            w_emu = slide_size.get('width_emu')
            h_emu = slide_size.get('height_emu')
            if w_emu is not None and h_emu is not None:
                self.presentation.slide_width = Emu(int(w_emu))
                self.presentation.slide_height = Emu(int(h_emu))
            else:
                self.presentation.slide_width = Inches(slide_size.get('width', 10.0))
                self.presentation.slide_height = Inches(slide_size.get('height', 7.5))

        # Set core properties
        self._set_core_properties()

        # Build slides
        for slide_data in self.dsl_data.get('slides', []):
            self._build_slide(slide_data)

        # Save presentation
        self.presentation.save(str(output_path))

    def _set_core_properties(self) -> None:
        """Set core document properties."""
        props = self.presentation.core_properties
        props.title = self.dsl_data.get('title', '')
        props.author = self.dsl_data.get('author', '')
        props.subject = self.dsl_data.get('subject', '')
        props.keywords = self.dsl_data.get('keywords', '')
        props.comments = self.dsl_data.get('comments', '')

    def _find_layout(self, layout_name: str) -> Any:
        """Find slide layout by name, falling back to blank layout."""
        for layout in self.presentation.slide_layouts:
            if layout.name == layout_name:
                return layout
        # Fallback: use blank layout (index 6 in default template)
        return self.presentation.slide_layouts[min(6, len(self.presentation.slide_layouts) - 1)]

    def _build_slide(self, slide_data: Dict[str, Any]) -> None:
        """Build a single slide."""
        layout_name = slide_data.get('layout', {}).get('name', '')
        layout = self._find_layout(layout_name)
        slide = self.presentation.slides.add_slide(layout)

        # Add shapes
        for shape_data in slide_data.get('shapes', []):
            self._build_shape(slide, shape_data)

        # Add notes
        notes_text = slide_data.get('notes', '')
        if notes_text:
            notes_slide = slide.notes_slide
            notes_slide.notes_text_frame.text = notes_text

    def _build_shape(self, slide: Any, shape_data: Dict[str, Any]) -> None:
        """Build a shape based on its type."""
        # Get shape type from the data
        shape_type = shape_data.get('shape_type', shape_data.get('type', ''))
        # Also check nested shape dict
        if not shape_type:
            shape_type = shape_data.get('shape', {}).get('shape_type', '')

        # Route based on shape type
        if shape_type == 'group' or 'shapes' in shape_data:
            self._build_group_shape(slide, shape_data)
        elif shape_type == 'picture' or 'image_data' in shape_data:
            self._build_picture(slide, shape_data)
        elif shape_type == 'table' or 'cells' in shape_data:
            self._build_table(slide, shape_data)
        elif shape_type == 'chart' or 'chart_data' in shape_data:
            self._build_chart(slide, shape_data)
        elif shape_type == 'placeholder':
            self._build_placeholder(slide, shape_data)
        else:
            # Default to basic shape (text_box, auto_shape)
            self._build_basic_shape(slide, shape_data)

    def _build_placeholder(self, slide: Any, shape_data: Dict[str, Any]) -> None:
        """Build a placeholder by finding and filling existing placeholder from layout."""
        shape_info = shape_data.get('shape', shape_data)
        position = shape_info.get('position', {})

        # Try to find matching placeholder in slide by position (int for exact match)
        target_left = int(position.get('left', 0))
        target_top = int(position.get('top', 0))
        target_width = int(position.get('width', 0))
        target_height = int(position.get('height', 0))

        best_match = None
        best_distance = float('inf')

        for shape in slide.shapes:
            if shape.is_placeholder:
                # Calculate distance to find closest placeholder
                dist = abs(shape.left - target_left) + abs(shape.top - target_top)
                if dist < best_distance:
                    best_distance = dist
                    best_match = shape

        if best_match and best_distance < 914400 * 2:  # Within 2 inch tolerance
            # Fill the existing placeholder
            # Update position and size to match original
            best_match.left = target_left
            best_match.top = target_top
            best_match.width = target_width
            best_match.height = target_height

            text_frame_data = shape_info.get('text_frame')
            if text_frame_data and best_match.has_text_frame:
                self._apply_text_frame(best_match.text_frame, text_frame_data)
            # Don't create a new shape - we've filled the existing placeholder
        else:
            # Fallback: create as basic shape if no matching placeholder found
            self._build_basic_shape(slide, shape_data)

    def _build_basic_shape(self, slide: Any, shape_data: Dict[str, Any]) -> Any:
        """Build a basic shape (text box, auto shape)."""
        shape_info = shape_data.get('shape', shape_data)
        position = shape_info.get('position', {})

        # Use EMU as integers for exact alignment
        left = int(position.get('left', 0))
        top = int(position.get('top', 0))
        width = int(position.get('width', 914400))
        height = int(position.get('height', 914400))

        shape = slide.shapes.add_textbox(left, top, width, height)

        # Set rotation
        shape.rotation = shape_info.get('rotation', 0.0)

        # Apply text frame
        text_frame_data = shape_info.get('text_frame')
        if text_frame_data:
            self._apply_text_frame(shape.text_frame, text_frame_data)

        # Apply fill color
        fill_color = shape_info.get('fill_color')
        if fill_color:
            self._apply_fill_color(shape, fill_color)

        # Apply line
        line_color = shape_info.get('line_color')
        line_width = shape_info.get('line_width', 0.0)
        if line_color or line_width > 0:
            self._apply_line(shape, line_color, line_width)

        return shape

    def _build_group_shape(self, slide: Any, group_data: Dict[str, Any]) -> None:
        """Build a group shape with recursive child shapes using XML manipulation."""
        shape_info = group_data.get('shape', group_data)
        position = shape_info.get('position', {})

        # Use EMU values as integers for exact alignment
        left = int(position.get('left', 0))
        top = int(position.get('top', 0))
        width = int(position.get('width', 914400))
        height = int(position.get('height', 914400))

        # Build child shapes on a temporary slide to get their XML elements,
        # then transplant them into the group element.
        prs_tmp = Presentation()
        tmp_slide = prs_tmp.slides.add_slide(prs_tmp.slide_layouts[6])

        child_elements = []
        for child_data in group_data.get('shapes', []):
            # Count shapes before adding so we can identify the new one
            count_before = len(tmp_slide.shapes)
            self._build_shape(tmp_slide, child_data)
            # The new shape is the last one added
            if len(tmp_slide.shapes) > count_before:
                new_el = tmp_slide.shapes[-1].element
                child_elements.append(copy.deepcopy(new_el))

        # Compute a unique id BEFORE touching slide.shapes (avoids partial-element errors)
        existing_ids = []
        for el in slide.shapes._spTree:
            id_attr = el.get('id')
            if id_attr is None:
                # Try cNvPr child
                for child in el:
                    for grandchild in child:
                        gid = grandchild.get('id')
                        if gid is not None:
                            existing_ids.append(int(gid))
        new_id = max(existing_ids, default=0) + 1

        # Build the grpSp XML element
        grp_sp = etree.SubElement(slide.shapes._spTree, qn('p:grpSp'))

        # nvGrpSpPr
        nv_grp = etree.SubElement(grp_sp, qn('p:nvGrpSpPr'))
        c_nv_pr = etree.SubElement(nv_grp, qn('p:cNvPr'))
        c_nv_pr.set('id', str(new_id))
        c_nv_pr.set('name', shape_info.get('name', f'Group {new_id}'))
        etree.SubElement(nv_grp, qn('p:cNvGrpSpPr'))
        etree.SubElement(nv_grp, qn('p:nvPr'))

        # grpSpPr with transform (off/ext = group position and size; chOff/chExt = child coordinate system)
        grp_sp_pr = etree.SubElement(grp_sp, qn('p:grpSpPr'))
        xfrm = etree.SubElement(grp_sp_pr, qn('a:xfrm'))
        off = etree.SubElement(xfrm, qn('a:off'))
        off.set('x', str(int(left)))
        off.set('y', str(int(top)))
        ext = etree.SubElement(xfrm, qn('a:ext'))
        ext.set('cx', str(int(width)))
        ext.set('cy', str(int(height)))
        # Use ch_off/ch_ext from DSL for pixel-perfect alignment; default to group bounds
        dsl_ch_off = group_data.get('ch_off')
        dsl_ch_ext = group_data.get('ch_ext')
        if dsl_ch_off:
            co_x = int(dsl_ch_off.get('x', left))
            co_y = int(dsl_ch_off.get('y', top))
        else:
            co_x, co_y = left, top
        if dsl_ch_ext:
            ce_cx = int(dsl_ch_ext.get('cx', width))
            ce_cy = int(dsl_ch_ext.get('cy', height))
        else:
            ce_cx, ce_cy = width, height
        ch_off_el = etree.SubElement(xfrm, qn('a:chOff'))
        ch_off_el.set('x', str(co_x))
        ch_off_el.set('y', str(co_y))
        ch_ext_el = etree.SubElement(xfrm, qn('a:chExt'))
        ch_ext_el.set('cx', str(ce_cx))
        ch_ext_el.set('cy', str(ce_cy))

        # In OOXML, child shapes inside a group use coordinates *relative* to the
        # group's chOff. The parser stores group-child positions already relative
        # to the group's chOff, so the child elements we built have the correct
        # relative (left, top). Append as-is.
        for child_el in child_elements:
            grp_sp.append(child_el)

    def _apply_text_frame(self, text_frame: Any, text_frame_data: Dict[str, Any]) -> None:
        """Apply text frame formatting."""
        # Set margins (use EMU values directly, ensure int type)
        text_frame.margin_left = int(text_frame_data.get('margin_left', 0))
        text_frame.margin_right = int(text_frame_data.get('margin_right', 0))
        text_frame.margin_top = int(text_frame_data.get('margin_top', 0))
        text_frame.margin_bottom = int(text_frame_data.get('margin_bottom', 0))

        text_frame.word_wrap = text_frame_data.get('word_wrap', True)

        # 垂直对齐（居中 = middle）
        va = text_frame_data.get('vertical_anchor')
        if va is not None and str(va).strip():
            anchor_enum = _vertical_anchor_from_string(str(va))
            if anchor_enum is not None:
                text_frame.vertical_anchor = anchor_enum

        # Clear existing paragraphs (leaves one empty paragraph behind)
        text_frame.clear()

        # Add paragraphs - reuse the first existing paragraph, add the rest
        paragraphs_data = text_frame_data.get('paragraphs', [])
        for idx, para_data in enumerate(paragraphs_data):
            if idx == 0:
                self._fill_paragraph(text_frame.paragraphs[0], para_data)
            else:
                self._add_paragraph(text_frame, para_data)

    def _fill_paragraph(self, paragraph: Any, para_data: Dict[str, Any]) -> None:
        """Fill an existing paragraph with data."""
        # Set alignment
        alignment_map = {
            'left': PP_ALIGN.LEFT,
            'center': PP_ALIGN.CENTER,
            'right': PP_ALIGN.RIGHT,
            'justify': PP_ALIGN.JUSTIFY,
        }
        align_key = str(para_data.get('alignment', 'left')).strip().lower()
        paragraph.alignment = alignment_map.get(align_key, PP_ALIGN.LEFT)

        # Set level
        paragraph.level = para_data.get('level', 0)

        # Set spacing
        paragraph.space_before = Pt(para_data.get('space_before', 0.0))
        paragraph.space_after = Pt(para_data.get('space_after', 0.0))
        paragraph.line_spacing = para_data.get('line_spacing', 1.0)

        # Add runs
        for run_data in para_data.get('runs', []):
            self._add_run(paragraph, run_data)

    def _add_paragraph(self, text_frame: Any, para_data: Dict[str, Any]) -> None:
        """Add a paragraph to text frame."""
        p = text_frame.add_paragraph()
        self._fill_paragraph(p, para_data)

    def _add_run(self, paragraph: Any, run_data: Dict[str, Any]) -> None:
        """Add a text run to paragraph. Set font (including bold) before text so rPr is written correctly."""
        run = paragraph.add_run()
        font_data = run_data.get('font', {})
        font = run.font
        # 先设置字体，再设置文本，确保 rPr 含 b/i/u 等属性
        font.name = font_data.get('name', 'Calibri')
        font.size = Pt(font_data.get('size', 18.0))
        font.bold = bool(font_data.get('bold', False))
        font.italic = bool(font_data.get('italic', False))
        font.underline = bool(font_data.get('underline', False))
        # Apply color
        color_data = font_data.get('color')
        if color_data:
            self._apply_font_color(font, color_data)
        run.text = run_data.get('text', '')
        # Apply hyperlink
        hyperlink = run_data.get('hyperlink')
        if hyperlink:
            run.hyperlink.address = hyperlink

    def _build_picture(self, slide: Any, picture_data: Dict[str, Any]) -> None:
        """Build a picture shape."""
        shape_info = picture_data.get('shape', {})
        position = shape_info.get('position', {})

        # Decode image data
        image_data = picture_data.get('image_data', '')
        image_bytes = base64.b64decode(image_data)
        image_stream = BytesIO(image_bytes)

        # Use EMU values as integers for exact alignment (JSON may have floats)
        left = int(position.get('left', 0))
        top = int(position.get('top', 0))
        width = int(position.get('width', 914400))
        height = int(position.get('height', 914400))

        picture = slide.shapes.add_picture(image_stream, left, top, width, height)

        # Set rotation
        picture.rotation = shape_info.get('rotation', 0.0)

    def _build_table(self, slide: Any, table_data: Dict[str, Any]) -> None:
        """Build a table shape."""
        shape_info = table_data.get('shape', {})
        position = shape_info.get('position', {})

        rows = table_data.get('rows', 1)
        cols = table_data.get('cols', 1)

        left = int(position.get('left', 0))
        top = int(position.get('top', 0))
        width = int(position.get('width', 914400))
        height = int(position.get('height', 914400))

        table_shape = slide.shapes.add_table(rows, cols, left, top, width, height)
        table = table_shape.table

        # Fill cells
        cells_data = table_data.get('cells', [])
        for row_idx, row_data in enumerate(cells_data):
            for col_idx, cell_data in enumerate(row_data):
                if row_idx < rows and col_idx < cols:
                    cell = table.cell(row_idx, col_idx)
                    self._apply_table_cell(cell, cell_data)

    def _apply_table_cell(self, cell: Any, cell_data: Dict[str, Any]) -> None:
        """Apply formatting to a table cell."""
        text_frame_data = cell_data.get('text_frame')
        if text_frame_data:
            self._apply_text_frame(cell.text_frame, text_frame_data)

        # Apply fill color
        fill_color = cell_data.get('fill_color')
        if fill_color:
            self._apply_fill_color(cell, fill_color)

    def _build_chart(self, slide: Any, chart_data: Dict[str, Any]) -> None:
        """Build a chart shape with full chart reconstruction."""
        logger = logging.getLogger(__name__)

        shape_info = chart_data.get('shape', {})
        position = shape_info.get('position', {})

        left = int(position.get('left', 0))
        top = int(position.get('top', 0))
        width = int(position.get('width', 914400))
        height = int(position.get('height', 914400))

        # Get chart type and data
        chart_type_str = chart_data.get('chart_type', 'COLUMN_CLUSTERED')
        data = chart_data.get('chart_data', {})

        # Map chart type string to enum
        chart_type = self._map_chart_type(chart_type_str)
        if chart_type is None:
            logger.warning(f"Unsupported chart type: {chart_type_str}, falling back to text box")
            shape = slide.shapes.add_textbox(left, top, width, height)
            shape.text = f"[Chart: {chart_type_str}]"
            return

        try:
            # Create chart data object
            chart_data_obj = CategoryChartData()

            # Add categories
            categories = data.get('categories', [])
            if categories:
                chart_data_obj.categories = categories

            # Add series
            series_list = data.get('series', [])
            series_colors = chart_data.get('series_colors', [])

            for series_info in series_list:
                series_name = series_info.get('name', '')
                series_values = series_info.get('values', [])
                if series_values:
                    chart_data_obj.add_series(series_name, series_values)

            # Add chart to slide
            graphic_frame = slide.shapes.add_chart(
                chart_type, left, top, width, height, chart_data_obj
            )
            chart = graphic_frame.chart

            # Set chart title
            if chart_data.get('has_title', False):
                chart.has_title = True
                title_text = chart_data.get('title', '')
                if title_text:
                    chart.chart_title.text_frame.text = title_text
            else:
                chart.has_title = False

            # Configure legend
            has_legend = chart_data.get('has_legend', True)
            chart.has_legend = has_legend
            if has_legend:
                legend_position_str = chart_data.get('legend_position')
                if legend_position_str:
                    legend_pos = self._map_legend_position(legend_position_str)
                    if legend_pos is not None:
                        chart.legend.position = legend_pos

                # Apply legend font if available
                legend_font_data = chart_data.get('legend_font')
                if legend_font_data:
                    self._apply_chart_font(chart.legend.font, legend_font_data)

            # Set axis titles
            axis_titles = chart_data.get('axis_titles', {})
            if 'category' in axis_titles and hasattr(chart, 'category_axis'):
                try:
                    chart.category_axis.has_title = True
                    chart.category_axis.axis_title.text_frame.text = axis_titles['category']
                except Exception as e:
                    logger.warning(f"Failed to set category axis title: {e}")

            if 'value' in axis_titles and hasattr(chart, 'value_axis'):
                try:
                    chart.value_axis.has_title = True
                    chart.value_axis.axis_title.text_frame.text = axis_titles['value']
                except Exception as e:
                    logger.warning(f"Failed to set value axis title: {e}")

            # Set axis properties
            axis_properties = chart_data.get('axis_properties', {})
            if 'category' in axis_properties and hasattr(chart, 'category_axis'):
                self._apply_axis_properties(chart.category_axis, axis_properties['category'])

            if 'value' in axis_properties and hasattr(chart, 'value_axis'):
                self._apply_axis_properties(chart.value_axis, axis_properties['value'])

            # Configure data labels
            data_labels_visible = chart_data.get('data_labels_visible', False)
            if data_labels_visible and hasattr(chart, 'plots') and chart.plots:
                try:
                    plot = chart.plots[0]
                    plot.has_data_labels = True

                    data_labels_position_str = chart_data.get('data_labels_position')
                    if data_labels_position_str:
                        data_label_pos = self._map_data_label_position(data_labels_position_str)
                        if data_label_pos is not None:
                            plot.data_labels.position = data_label_pos
                except Exception as e:
                    logger.warning(f"Failed to configure data labels: {e}")

            # Apply chart style
            chart_style = chart_data.get('chart_style')
            if chart_style is not None:
                try:
                    chart.chart_style = chart_style
                except Exception as e:
                    logger.warning(f"Failed to set chart style: {e}")

            # Apply series colors
            if series_colors and hasattr(chart, 'plots') and chart.plots:
                try:
                    plot = chart.plots[0]
                    for idx, (series, color_data) in enumerate(zip(plot.series, series_colors)):
                        if color_data and idx < len(series_colors):
                            self._apply_series_color(series, color_data)
                except Exception as e:
                    logger.warning(f"Failed to apply series colors: {e}")

        except Exception as e:
            logger.error(f"Failed to build chart: {e}")
            # Fallback to text box
            shape = slide.shapes.add_textbox(left, top, width, height)
            shape.text = f"[Chart: {chart_type_str}]"

    def _apply_fill_color(self, shape: Any, color_data: Dict[str, Any]) -> None:
        """Apply fill color to shape (RGB or theme_color + brightness)."""
        rgb = color_data.get('rgb')
        theme_key = color_data.get('theme_color')
        if rgb and rgb.startswith('#'):
            r = int(rgb[1:3], 16)
            g = int(rgb[3:5], 16)
            b = int(rgb[5:7], 16)
            shape.fill.solid()
            shape.fill.fore_color.rgb = RGBColor(r, g, b)
        elif theme_key:
            theme_enum = _theme_color_from_string(theme_key)
            if theme_enum is not None:
                shape.fill.solid()
                shape.fill.fore_color.theme_color = theme_enum
                b = color_data.get('brightness')
                if b is not None and b != 0:
                    shape.fill.fore_color.brightness = float(b)

    def _apply_line(self, shape: Any, color_data: Optional[Dict[str, Any]], width: float) -> None:
        """Apply line formatting to shape."""
        if width > 0:
            shape.line.width = Pt(width)

        if color_data:
            rgb = color_data.get('rgb')
            theme_key = color_data.get('theme_color')
            if rgb and rgb.startswith('#'):
                r = int(rgb[1:3], 16)
                g = int(rgb[3:5], 16)
                b = int(rgb[5:7], 16)
                shape.line.color.rgb = RGBColor(r, g, b)
            elif theme_key:
                theme_enum = _theme_color_from_string(theme_key)
                if theme_enum is not None:
                    shape.line.color.theme_color = theme_enum
                    b = color_data.get('brightness')
                    if b is not None and b != 0:
                        shape.line.color.brightness = float(b)

    def _apply_font_color(self, font: Any, color_data: Dict[str, Any]) -> None:
        """Apply color to font (RGB or theme_color + brightness)."""
        rgb = color_data.get('rgb')
        theme_key = color_data.get('theme_color')
        if rgb and rgb.startswith('#'):
            r = int(rgb[1:3], 16)
            g = int(rgb[3:5], 16)
            b = int(rgb[5:7], 16)
            font.color.rgb = RGBColor(r, g, b)
        elif theme_key:
            theme_enum = _theme_color_from_string(theme_key)
            if theme_enum is not None:
                font.color.theme_color = theme_enum
                b = color_data.get('brightness')
                if b is not None and b != 0:
                    font.color.brightness = float(b)

    def _map_chart_type(self, chart_type_str: str) -> Optional[int]:
        """Map chart type string to XL_CHART_TYPE enum."""
        # Remove 'XL_CHART_TYPE.' prefix if present
        if chart_type_str.startswith('XL_CHART_TYPE.'):
            chart_type_str = chart_type_str[14:]

        # Map common chart type strings to enum values
        chart_type_map = {
            'COLUMN_CLUSTERED': XL_CHART_TYPE.COLUMN_CLUSTERED,
            'COLUMN_STACKED': XL_CHART_TYPE.COLUMN_STACKED,
            'COLUMN_STACKED_100': XL_CHART_TYPE.COLUMN_STACKED_100,
            'BAR_CLUSTERED': XL_CHART_TYPE.BAR_CLUSTERED,
            'BAR_STACKED': XL_CHART_TYPE.BAR_STACKED,
            'BAR_STACKED_100': XL_CHART_TYPE.BAR_STACKED_100,
            'LINE': XL_CHART_TYPE.LINE,
            'LINE_MARKERS': XL_CHART_TYPE.LINE_MARKERS,
            'LINE_STACKED': XL_CHART_TYPE.LINE_STACKED,
            'LINE_STACKED_100': XL_CHART_TYPE.LINE_STACKED_100,
            'PIE': XL_CHART_TYPE.PIE,
            'PIE_EXPLODED': XL_CHART_TYPE.PIE_EXPLODED,
            'AREA': XL_CHART_TYPE.AREA,
            'AREA_STACKED': XL_CHART_TYPE.AREA_STACKED,
            'AREA_STACKED_100': XL_CHART_TYPE.AREA_STACKED_100,
            'DOUGHNUT': XL_CHART_TYPE.DOUGHNUT,
            'DOUGHNUT_EXPLODED': XL_CHART_TYPE.DOUGHNUT_EXPLODED,
            'RADAR': XL_CHART_TYPE.RADAR,
            'RADAR_MARKERS': XL_CHART_TYPE.RADAR_MARKERS,
            'RADAR_FILLED': XL_CHART_TYPE.RADAR_FILLED,
            'XY_SCATTER': XL_CHART_TYPE.XY_SCATTER,
            'XY_SCATTER_LINES': XL_CHART_TYPE.XY_SCATTER_LINES,
            'XY_SCATTER_LINES_NO_MARKERS': XL_CHART_TYPE.XY_SCATTER_LINES_NO_MARKERS,
            'XY_SCATTER_SMOOTH': XL_CHART_TYPE.XY_SCATTER_SMOOTH,
            'XY_SCATTER_SMOOTH_NO_MARKERS': XL_CHART_TYPE.XY_SCATTER_SMOOTH_NO_MARKERS,
            'BUBBLE': XL_CHART_TYPE.BUBBLE,
            'THREE_D_COLUMN': XL_CHART_TYPE.THREE_D_COLUMN,
            'THREE_D_COLUMN_CLUSTERED': XL_CHART_TYPE.THREE_D_COLUMN_CLUSTERED,
            'THREE_D_COLUMN_STACKED': XL_CHART_TYPE.THREE_D_COLUMN_STACKED,
            'THREE_D_BAR_CLUSTERED': XL_CHART_TYPE.THREE_D_BAR_CLUSTERED,
            'THREE_D_BAR_STACKED': XL_CHART_TYPE.THREE_D_BAR_STACKED,
            'THREE_D_LINE': XL_CHART_TYPE.THREE_D_LINE,
            'THREE_D_PIE': XL_CHART_TYPE.THREE_D_PIE,
            'THREE_D_AREA': XL_CHART_TYPE.THREE_D_AREA,
        }

        return chart_type_map.get(chart_type_str.upper())

    def _map_legend_position(self, position_str: str) -> Optional[int]:
        """Map legend position string to XL_LEGEND_POSITION enum."""
        # Remove 'XL_LEGEND_POSITION.' prefix if present
        if position_str.startswith('XL_LEGEND_POSITION.'):
            position_str = position_str[19:]

        position_map = {
            'BOTTOM': XL_LEGEND_POSITION.BOTTOM,
            'CORNER': XL_LEGEND_POSITION.CORNER,
            'LEFT': XL_LEGEND_POSITION.LEFT,
            'RIGHT': XL_LEGEND_POSITION.RIGHT,
            'TOP': XL_LEGEND_POSITION.TOP,
        }

        return position_map.get(position_str.upper())

    def _map_data_label_position(self, position_str: str) -> Optional[int]:
        """Map data label position string to XL_DATA_LABEL_POSITION enum."""
        # Remove 'XL_DATA_LABEL_POSITION.' prefix if present
        if position_str.startswith('XL_DATA_LABEL_POSITION.'):
            position_str = position_str[23:]

        position_map = {
            'ABOVE': XL_DATA_LABEL_POSITION.ABOVE,
            'BELOW': XL_DATA_LABEL_POSITION.BELOW,
            'BEST_FIT': XL_DATA_LABEL_POSITION.BEST_FIT,
            'CENTER': XL_DATA_LABEL_POSITION.CENTER,
            'INSIDE_BASE': XL_DATA_LABEL_POSITION.INSIDE_BASE,
            'INSIDE_END': XL_DATA_LABEL_POSITION.INSIDE_END,
            'LEFT': XL_DATA_LABEL_POSITION.LEFT,
            'OUTSIDE_END': XL_DATA_LABEL_POSITION.OUTSIDE_END,
            'RIGHT': XL_DATA_LABEL_POSITION.RIGHT,
        }

        return position_map.get(position_str.upper())

    def _apply_chart_font(self, font: Any, font_data: Dict[str, Any]) -> None:
        """Apply font formatting to chart elements."""
        try:
            if 'name' in font_data:
                font.name = font_data['name']
            if 'size' in font_data:
                font.size = Pt(font_data['size'])
            if 'bold' in font_data:
                font.bold = font_data['bold']
            if 'italic' in font_data:
                font.italic = font_data['italic']

            color_data = font_data.get('color')
            if color_data:
                self._apply_font_color(font, color_data)
        except Exception as e:
            logger = logging.getLogger(__name__)
            logger.warning(f"Failed to apply chart font: {e}")

    def _apply_axis_properties(self, axis: Any, properties: Dict[str, Any]) -> None:
        """Apply axis properties like min, max, major_unit."""
        logger = logging.getLogger(__name__)
        try:
            if 'min' in properties and properties['min'] is not None:
                axis.minimum_scale = properties['min']
            if 'max' in properties and properties['max'] is not None:
                axis.maximum_scale = properties['max']
            if 'major_unit' in properties and properties['major_unit'] is not None:
                axis.major_unit = properties['major_unit']
        except Exception as e:
            logger.warning(f"Failed to apply axis properties: {e}")

    def _apply_series_color(self, series: Any, color_data: Dict[str, Any]) -> None:
        """Apply color to a chart series."""
        logger = logging.getLogger(__name__)
        try:
            rgb = color_data.get('rgb')
            if rgb and rgb.startswith('#'):
                r = int(rgb[1:3], 16)
                g = int(rgb[3:5], 16)
                b = int(rgb[5:7], 16)
                series.format.fill.solid()
                series.format.fill.fore_color.rgb = RGBColor(r, g, b)
        except Exception as e:
            logger.warning(f"Failed to apply series color: {e}")
