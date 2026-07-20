from pptx import Presentation
from pathlib import Path
from typing import List, Tuple


class PowerPointConverter:
    def __init__(self, file_path: str):
        self.file_path = Path(file_path)
        if not self.file_path.exists():
            raise FileNotFoundError(f"File not found: {file_path}")

        self.presentation = Presentation(file_path)

    def convert_to_markdown(self) -> str:
        markdown_content = []

        for slide_idx, slide in enumerate(self.presentation.slides, 1):
            slide_md = self._process_slide(slide, slide_idx)
            markdown_content.append(slide_md)

        return "\n\n".join(markdown_content)

    def _process_slide(self, slide, slide_idx: int) -> str:
        slide_parts = []

        for shape in slide.shapes:
            if shape.has_text_frame:
                text_content = self._extract_text_frame(shape.text_frame)
                if text_content.strip():
                    slide_parts.append(text_content)
            elif shape.has_table:
                table_content = self._extract_table(shape.table)
                if table_content.strip():
                    slide_parts.append(table_content)

        if slide_parts:
            slide_md = "\n\n".join(slide_parts)
        else:
            slide_md = ""

        return slide_md

    def _extract_text_frame(self, text_frame) -> str:
        """Extract text from a text frame, preserving hierarchy with bullet levels"""
        paragraphs = []

        for paragraph in text_frame.paragraphs:
            text = paragraph.text.strip()
            if not text:
                continue

            level = paragraph.level
            indent = "  " * level

            if text:
                paragraphs.append(f"{indent}- {text}")

        return "\n".join(paragraphs)

    def _extract_table(self, table) -> str:
        """Convert table to markdown format"""
        rows = []

        for row in table.rows:
            cells = []
            for cell in row.cells:
                cell_text = cell.text.strip().replace('\n', ' ')
                cells.append(cell_text)
            rows.append(cells)

        if not rows:
            return ""

        header = rows[0]
        separator = ["-" * max(3, len(cell)) for cell in header]

        md_table = []
        md_table.append("| " + " | ".join(header) + " |")
        md_table.append("| " + " | ".join(separator) + " |")

        for row in rows[1:]:
            md_table.append("| " + " | ".join(row) + " |")

        return "\n".join(md_table)

    def save_to_file(self, output_path: str, markdown_content: str = None) -> None:
        """Save markdown content to file"""
        if markdown_content is None:
            markdown_content = self.convert_to_markdown()

        output_file = Path(output_path)
        output_file.parent.mkdir(parents=True, exist_ok=True)

        with open(output_file, 'w', encoding='utf-8') as f:
            f.write(markdown_content)
