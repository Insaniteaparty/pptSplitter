# PowerPoint Slide Splitter

A Python tool to split PowerPoint presentations into individual slide files. Available with both a user-friendly **GUI** and a **command-line interface**.

## Features

- ✨ **Intuitive GUI** with drag-and-drop support
- 🖥️ **CLI interface** for automation and scripting
- 📂 Split entire presentations or specific slide ranges
- 🎨 Preserves all themes, layouts, and formatting
- 📦 Build standalone executable (no Python required)

## Requirements

- Python 3.7 or higher
- Dependencies:
  - `python-pptx` - PowerPoint manipulation
  - `tkinterdnd2` - Drag-and-drop functionality (GUI only)

## Installation

1. **Clone or download this repository**

2. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

## Usage

### GUI Version (Recommended)

Launch the graphical interface:

```bash
python gui.py
```

**Features:**

- Drag and drop PPTX files
- Visual file selection
- Auto-detects total slide count
- Customize slide range and output naming
- Real-time progress feedback

### Command-Line Version

For automation or scripting:

```bash
python main.py <input_file> <start_slide> <end_slide> <output_filename>
```

**Example:**

```bash
python main.py presentation.pptx 1 10 slide
```

This splits slides 1-10 from `presentation.pptx` into files named `slide 01.pptx`, `slide 02.pptx`, etc.

**Arguments:**

- `input_file` - Path to the PowerPoint file (.pptx)
- `start_slide` - First slide to extract (1-indexed)
- `end_slide` - Last slide to extract (inclusive)
- `output_filename` - Base name for output files (without extension)

## Output

All generated files are saved in an `output` folder next to the original presentation:

```
your-presentation-folder/
├── presentation.pptx
└── output/
    ├── slide 01.pptx
    ├── slide 02.pptx
    ├── slide 03.pptx
    └── ...
```

## Building Standalone Executable

Create a portable `.exe` file that doesn't require Python:

```bash
pyinstaller -F -w --icon assets/app_icon.ico -n "pptSplitter" gui.py
```

**Flags explained:**

- `-F` - Single file executable
- `-w` - No console window (GUI mode)
- `--icon` - Custom application icon
- `-n` - Name of the executable

The executable will be created in the `dist/` folder.

## Project Structure

```
pptxsplitter/
├── gui.py              # GUI application
├── main.py             # CLI application and core logic
├── requirements.txt    # Python dependencies
├── run_gui.ps1         # PowerShell launcher script
├── assets/             # Icons and resources
└── readme.md           # This file
```

## How It Works

The tool creates new PowerPoint files by:

1. Loading the original presentation
2. Creating a copy for each desired slide
3. Removing all slides except the target slide
4. Preserving all themes, master slides, and layouts
5. Saving each single-slide presentation with zero-padded numbering

This approach ensures perfect preservation of formatting, animations, and embedded content.

## License

This project is open source and available for personal and commercial use.

## Author

Created with ❤️ for easy PowerPoint slide management

---

**Note:** Requires Microsoft PowerPoint format (.pptx) files. Does not support legacy .ppt format.
