"""PPTDSL - PowerPoint DSL Converter

A tool for bidirectional conversion between PowerPoint (.pptx) files and structured data formats.
"""

from pptdsl.parser.pptx_parser import PPTXParser
from pptdsl.builder.pptx_builder import PPTXBuilder
from pptdsl.schema.dsl_schema import DSLPresentation

__version__ = "0.1.0"
__all__ = ["PPTXParser", "PPTXBuilder", "DSLPresentation"]
