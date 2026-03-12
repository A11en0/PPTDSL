"""Command-line interface for PPTDSL."""

import argparse
import json
import sys
from pathlib import Path

from pptdsl.parser.pptx_parser import PPTXParser
from pptdsl.builder.pptx_builder import PPTXBuilder


def convert_command(args: argparse.Namespace) -> int:
    """Convert PPTX to JSON format."""
    try:
        print(f"Parsing {args.input}...")
        parser = PPTXParser(args.input)
        dsl_data = parser.parse()

        output_path = Path(args.output)

        print(f"Writing JSON to {args.output}...")
        with open(output_path, 'w', encoding='utf-8') as f:
            json.dump(dsl_data, f, indent=2, ensure_ascii=False)

        print("✓ Conversion complete!")
        return 0

    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        return 1


def build_command(args: argparse.Namespace) -> int:
    """Build PPTX from JSON format."""
    try:
        input_path = Path(args.input)

        print(f"Loading {args.input}...")

        with open(input_path, 'r', encoding='utf-8') as f:
            dsl_data = json.load(f)

        template = getattr(args, 'template', None)
        if template:
            print(f"Using template: {template}")

        print(f"Building {args.output}...")
        builder = PPTXBuilder(dsl_data, template_path=template)
        builder.build(args.output)

        print("✓ Build complete!")
        return 0

    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        return 1


def main() -> int:
    """Main CLI entry point."""
    parser = argparse.ArgumentParser(
        description='PPTDSL - PowerPoint DSL Converter',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Convert PPTX to JSON
  pptdsl convert presentation.pptx output.json

  # Build PPTX from JSON
  pptdsl build input.json output.pptx
        """
    )

    subparsers = parser.add_subparsers(dest='command', help='Command to execute')

    # Convert command
    convert_parser = subparsers.add_parser('convert', help='Convert PPTX to JSON format')
    convert_parser.add_argument('input', help='Input PPTX file')
    convert_parser.add_argument('output', help='Output JSON file')

    # Build command
    build_parser = subparsers.add_parser('build', help='Build PPTX from JSON format')
    build_parser.add_argument('input', help='Input JSON file')
    build_parser.add_argument('output', help='Output PPTX file')
    build_parser.add_argument('--template', '-t', help='Template PPTX file (preserves master/layouts for perfect fidelity)')

    args = parser.parse_args()

    if not args.command:
        parser.print_help()
        return 1

    if args.command == 'convert':
        return convert_command(args)
    elif args.command == 'build':
        return build_command(args)

    return 1


if __name__ == '__main__':
    sys.exit(main())
