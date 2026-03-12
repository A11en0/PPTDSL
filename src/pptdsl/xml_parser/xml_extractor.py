"""XML Extractor - Direct XML parsing for advanced PowerPoint features.

This module provides direct access to the underlying XML structure of PPTX files
for features not fully supported by python-pptx.
"""

from pathlib import Path
from typing import Any, Dict, List, Optional
from zipfile import ZipFile
from lxml import etree


class XMLExtractor:
    """Extract advanced features directly from PPTX XML."""

    def __init__(self, pptx_path: str):
        """Initialize XML extractor.

        Args:
            pptx_path: Path to the .pptx file
        """
        self.pptx_path = Path(pptx_path)
        self.zip_file = ZipFile(self.pptx_path, 'r')

        # XML namespaces
        self.namespaces = {
            'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
            'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
            'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
        }

    def __del__(self):
        """Clean up resources."""
        if hasattr(self, 'zip_file'):
            self.zip_file.close()

    def extract_animations(self, slide_num: int) -> List[Dict[str, Any]]:
        """Extract animation information from a slide.

        Args:
            slide_num: Slide number (0-indexed)

        Returns:
            List of animation definitions
        """
        slide_path = f'ppt/slides/slide{slide_num + 1}.xml'

        try:
            xml_content = self.zip_file.read(slide_path)
            root = etree.fromstring(xml_content)

            animations = []
            # Parse animation sequences
            for anim in root.findall('.//p:timing//p:seq', self.namespaces):
                animations.append({
                    'type': 'sequence',
                    'concurrent': anim.get('concurrent', 'disabled'),
                    'next_action': anim.get('nextAc', 'none')
                })

            return animations
        except Exception as e:
            print(f"Warning: Failed to extract animations from slide {slide_num}: {e}")
            return []

    def extract_transitions(self, slide_num: int) -> Optional[Dict[str, Any]]:
        """Extract slide transition information.

        Args:
            slide_num: Slide number (0-indexed)

        Returns:
            Transition definition or None
        """
        slide_path = f'ppt/slides/slide{slide_num + 1}.xml'

        try:
            xml_content = self.zip_file.read(slide_path)
            root = etree.fromstring(xml_content)

            transition = root.find('.//p:transition', self.namespaces)
            if transition is not None:
                return {
                    'speed': transition.get('spd', 'fast'),
                    'advance_on_click': transition.get('advClick', '1') == '1',
                    'advance_after_time': transition.get('advTm'),
                }
        except Exception as e:
            print(f"Warning: Failed to extract transitions from slide {slide_num}: {e}")

        return None

    def extract_master_slides(self) -> List[Dict[str, Any]]:
        """Extract slide master information.

        Returns:
            List of slide master definitions
        """
        masters = []

        try:
            # Read presentation.xml to get master slide references
            pres_xml = self.zip_file.read('ppt/presentation.xml')
            root = etree.fromstring(pres_xml)

            master_ids = root.findall('.//p:sldMasterId', self.namespaces)

            for idx, master_id in enumerate(master_ids):
                rel_id = master_id.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
                masters.append({
                    'id': rel_id,
                    'index': idx
                })
        except Exception as e:
            print(f"Warning: Failed to extract master slides: {e}")

        return masters

    def extract_embedded_objects(self, slide_num: int) -> List[Dict[str, Any]]:
        """Extract embedded objects (OLE objects, videos, etc.).

        Args:
            slide_num: Slide number (0-indexed)

        Returns:
            List of embedded object definitions
        """
        slide_path = f'ppt/slides/slide{slide_num + 1}.xml'

        try:
            xml_content = self.zip_file.read(slide_path)
            root = etree.fromstring(xml_content)

            objects = []

            # Find OLE objects
            for ole in root.findall('.//p:oleObj', self.namespaces):
                objects.append({
                    'type': 'ole',
                    'prog_id': ole.get('progId'),
                    'show_as_icon': ole.get('showAsIcon', '0') == '1'
                })

            # Find video/audio
            for media in root.findall('.//p:video', self.namespaces) + root.findall('.//p:audio', self.namespaces):
                objects.append({
                    'type': media.tag.split('}')[-1],  # 'video' or 'audio'
                })

            return objects
        except Exception as e:
            print(f"Warning: Failed to extract embedded objects from slide {slide_num}: {e}")
            return []

    def extract_custom_properties(self) -> Dict[str, str]:
        """Extract custom document properties.

        Returns:
            Dictionary of custom properties
        """
        try:
            custom_props_xml = self.zip_file.read('docProps/custom.xml')
            root = etree.fromstring(custom_props_xml)

            properties = {}
            for prop in root.findall('.//{http://schemas.openxmlformats.org/officeDocument/2006/custom-properties}property'):
                name = prop.get('name')
                value_elem = prop.find('.//*')
                if value_elem is not None:
                    properties[name] = value_elem.text

            return properties
        except Exception:
            return {}
