"""
Command-line interface for the academic-pptx-skill tool.
"""
import argparse
import sys
import os

from presentation import create_academic_presentation

def main():
    parser = argparse.ArgumentParser(
        description="Generate an academic PowerPoint presentation."
    )
    parser.add_argument(
        "-o", "--output",
        type=str,
        default="academic_presentation.pptx",
        help="Path to the output PPTX file (default: academic_presentation.pptx)"
    )
    
    args = parser.parse_args()
    output_path = args.output
    
    try:
        create_academic_presentation(output_path)
        print(f"Presentation successfully generated at: {output_path}")
    except Exception as e:
        print(f"Error generating presentation: {e}", file=sys.stderr)
        sys.exit(1)

if __name__ == "__main__":
    main()
