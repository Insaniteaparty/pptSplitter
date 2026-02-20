#!/usr/bin/env python3
"""
PowerPoint Slide Splitter
Splits a PowerPoint presentation into individual files, one slide per file.
"""

import argparse
import sys
from pathlib import Path
from pptx import Presentation
from copy import deepcopy


def split_pptx(input_file, start_slide, end_slide, output_filename):
    """
    Split a PowerPoint file into individual slides.
    
    Args:
        input_file (str): Path to the input PowerPoint file
        start_slide (int): Starting slide number (1-indexed)
        end_slide (int): Ending slide number (1-indexed, inclusive)
        output_filename (str): Base name for output files (without extension)
    """
    # Load the presentation
    try:
        prs = Presentation(input_file)
    except Exception as e:
        print(f"Error loading presentation: {e}")
        sys.exit(1)
    
    total_slides = len(prs.slides)
    
    # Validate slide numbers
    if start_slide < 1 or start_slide > total_slides:
        print(f"Error: Start slide {start_slide} is out of range (1-{total_slides})")
        sys.exit(1)
    
    if end_slide < 1 or end_slide > total_slides:
        print(f"Error: End slide {end_slide} is out of range (1-{total_slides})")
        sys.exit(1)
    
    if start_slide > end_slide:
        print(f"Error: Start slide ({start_slide}) must be less than or equal to end slide ({end_slide})")
        sys.exit(1)
    
    # Convert to 0-indexed
    start_idx = start_slide - 1
    end_idx = end_slide - 1
    
    # Calculate number of output files
    num_files = end_idx - start_idx + 1
    
    print(f"Splitting slides {start_slide} to {end_slide} ({num_files} files)...")
    
    # Create output directory in the same folder as the input file
    input_dir = Path(input_file).parent
    output_dir = input_dir / "output"
    output_dir.mkdir(parents=True, exist_ok=True)
    
    print(f"Output directory: {output_dir}")
    
    # Process each slide in the range
    for i, slide_idx in enumerate(range(start_idx, end_idx + 1), start=1):
        # Create a new presentation by loading from the original file
        # This preserves all themes, masters, and layouts
        new_prs = Presentation(input_file)
        
        # Get list of slide indices to remove (all except the one we want)
        slides_to_remove = []
        for idx in range(len(new_prs.slides)):
            if idx != slide_idx:
                slides_to_remove.append(idx)
        
        # Remove slides in reverse order to maintain correct indices
        for idx in reversed(slides_to_remove):
            rId = new_prs.slides._sldIdLst[idx].rId
            new_prs.part.drop_rel(rId)
            del new_prs.slides._sldIdLst[idx]
        
        # Generate output filename with zero-padded number in the output directory
        output_path = output_dir / f"{output_filename} {i:02d}.pptx"
        
        # Save the presentation
        try:
            new_prs.save(output_path)
            print(f"Created: {output_path} (slide {slide_idx + 1})")
        except Exception as e:
            print(f"Error saving {output_path}: {e}")
    
    print(f"\nSuccessfully created {num_files} file(s)!")


def main():
    """Main entry point for the script."""
    parser = argparse.ArgumentParser(
        description="Split a PowerPoint presentation into individual slide files."
    )
    parser.add_argument(
        "input_file",
        help="Path to the input PowerPoint file (.pptx)"
    )
    parser.add_argument(
        "start_slide",
        type=int,
        help="Starting slide number (1-indexed)"
    )
    parser.add_argument(
        "end_slide",
        type=int,
        help="Ending slide number (1-indexed, inclusive)"
    )
    parser.add_argument(
        "output_filename",
        help="Base name for output files (without extension, e.g., 'slide')"
    )
    
    args = parser.parse_args()
    
    # Check if input file exists
    if not Path(args.input_file).exists():
        print(f"Error: Input file '{args.input_file}' not found")
        sys.exit(1)
    
    # Run the splitter
    split_pptx(args.input_file, args.start_slide, args.end_slide, args.output_filename)


if __name__ == "__main__":
    main()
