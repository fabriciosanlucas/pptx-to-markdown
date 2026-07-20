# Document to Markdown Converter

Convert PowerPoint (`.pptx`, `.ppt`), Excel (`.xlsx`, `.xlsm`), Word (`.docx`) and PDF (`.pdf`) documents to clean Markdown format. Extracts text, tables, and maintains hierarchical structure while ignoring images, multimedia, and graphics.

## Supported Formats

| Format | Extensions | What is extracted |
|--------|-----------|-------------------|
| PowerPoint | `.pptx`, `.ppt` | Text with bullet hierarchy, tables |
| Excel | `.xlsx`, `.xlsm` | One H1 section per sheet, data as Markdown tables (computed values, not formulas) |
| Word | `.docx` | Headings (H1-H6), paragraphs, bullet/numbered lists, tables |
| PDF | `.pdf` | Text per page (H1 per page), detected tables. No OCR: scanned PDFs without text layer produce empty output |

## Features

- ✅ Extract text and maintain hierarchical structure
- ✅ Convert tables to Markdown format
- ✅ Support for bullet points and nested lists
- ✅ Automatic format detection by file extension
- ✅ Simple CLI interface + batch conversion script
- ❌ Ignores images, graphics, and multimedia
- ❌ Ignores animations and transitions
- ❌ Legacy `.doc` and `.xls` are not supported (save as `.docx` / `.xlsx` first)

## Installation

### Option 1: Development Install

```bash
git clone <repo-url>
cd pptx-to-markdown
pip install -e .
```

### Option 2: Install from Requirements

```bash
pip install -r requirements.txt
```

## Usage

### Basic CLI Usage

```bash
pptx-to-md input.pptx
```

### Specify Output File

```bash
pptx-to-md input.pptx -o output.md
```

or

```bash
pptx-to-md input.pptx --output document.md
```

### Batch Conversion (multiple files, any format)

```bash
python batch_convert.py <output_dir> file1.pptx file2.xlsx file3.docx file4.pdf
```

### Use Python Module Directly

```python
from pptx_to_markdown.factory import get_converter

converter = get_converter("document.docx")  # picks the right converter
markdown = converter.convert_to_markdown()
converter.save_to_file("output.md", markdown)
```

## How It Works

1. **Reads** the PowerPoint file using `python-pptx`
2. **Extracts** text, lists, and tables from each slide
3. **Preserves** the hierarchical structure of content
4. **Converts** to clean Markdown format
5. **Saves** to the specified output file

## Structure

```
pptx-to-markdown/
├── pptx_to_markdown/
│   ├── __init__.py
│   ├── converter.py      # Main conversion logic
│   └── cli.py           # Command-line interface
├── setup.py
├── requirements.txt
└── README.md
```

## Example

### Input (PowerPoint)
```
Slide 1:
  - Introduction
  - Overview
    - Point 1
    - Point 2

Slide 2:
  Table with data
```

### Output (Markdown)
```markdown
- Introduction
- Overview
  - Point 1
  - Point 2

| Header 1 | Header 2 |
|----------|----------|
| Data 1   | Data 2   |
```

## Requirements

- Python 3.8+
- python-pptx
- click

## Future Enhancements

- [ ] Configuration file for custom formatting options
- [ ] Support for speaker notes
- [ ] Custom heading levels per slide
- [ ] Multiple output format support
- [ ] Batch conversion of multiple files
