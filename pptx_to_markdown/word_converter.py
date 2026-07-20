from pathlib import Path
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph


class WordConverter:
    """Convert Word documents (.docx) to Markdown.

    Maps Word heading styles to Markdown headings, list styles to
    bullet/numbered lists, and tables to Markdown tables. Paragraphs
    and tables are processed in document order.
    """

    def __init__(self, file_path: str):
        self.file_path = Path(file_path)
        if not self.file_path.exists():
            raise FileNotFoundError(f"File not found: {file_path}")

        self.document = Document(str(self.file_path))

    def convert_to_markdown(self) -> str:
        blocks = []

        for element in self._iter_block_items():
            if isinstance(element, Paragraph):
                md = self._paragraph_to_markdown(element)
                if md:
                    blocks.append(md)
            elif isinstance(element, Table):
                md = self._table_to_markdown(element)
                if md:
                    blocks.append(md)

        return self._join_blocks(blocks)

    @staticmethod
    def _join_blocks(blocks: list) -> str:
        """Join blocks with blank lines, but keep consecutive list items together"""
        def is_list_item(block: str) -> bool:
            stripped = block.lstrip()
            return stripped.startswith("- ") or stripped[:3].rstrip(". ").isdigit()

        result = []
        for idx, block in enumerate(blocks):
            if idx == 0:
                result.append(block)
            elif is_list_item(block) and is_list_item(blocks[idx - 1]):
                result.append("\n" + block)
            else:
                result.append("\n\n" + block)

        return "".join(result)

    def _iter_block_items(self):
        """Yield paragraphs and tables in document order"""
        parent = self.document.element.body
        for child in parent.iterchildren():
            if child.tag.endswith('}p'):
                yield Paragraph(child, self.document)
            elif child.tag.endswith('}tbl'):
                yield Table(child, self.document)

    def _paragraph_to_markdown(self, paragraph: Paragraph) -> str:
        text = paragraph.text.strip()
        if not text:
            return ""

        style_name = (paragraph.style.name or "").lower()

        # Headings: "Heading 1" .. "Heading 9" (or Spanish "Título 1")
        for prefix in ("heading", "título", "titulo"):
            if style_name.startswith(prefix):
                suffix = style_name.replace(prefix, "").strip()
                if suffix.isdigit():
                    level = min(int(suffix), 6)
                    return "#" * level + " " + text

        if style_name == "title":
            return "# " + text

        # List items: detect list styles and indentation level
        if "list" in style_name or "lista" in style_name:
            level = self._list_level(paragraph)
            indent = "  " * level
            if "number" in style_name or "número" in style_name or "numero" in style_name:
                return f"{indent}1. {text}"
            return f"{indent}- {text}"

        return text

    @staticmethod
    def _list_level(paragraph: Paragraph) -> int:
        """Get nesting level from numbering properties, if present"""
        pPr = paragraph._p.pPr
        if pPr is not None and pPr.numPr is not None and pPr.numPr.ilvl is not None:
            return pPr.numPr.ilvl.val or 0
        return 0

    @staticmethod
    def _table_to_markdown(table: Table) -> str:
        rows = []
        for row in table.rows:
            cells = []
            for cell in row.cells:
                text = cell.text.strip().replace('\n', ' ').replace('|', '\\|')
                cells.append(text)
            rows.append(cells)

        if not rows:
            return ""

        num_cols = max(len(row) for row in rows)
        padded = [row + [""] * (num_cols - len(row)) for row in rows]

        lines = ["| " + " | ".join(padded[0]) + " |"]
        lines.append("| " + " | ".join(["---"] * num_cols) + " |")
        for row in padded[1:]:
            lines.append("| " + " | ".join(row) + " |")

        return "\n".join(lines)

    def save_to_file(self, output_path: str, markdown_content: str = None) -> None:
        if markdown_content is None:
            markdown_content = self.convert_to_markdown()

        output_file = Path(output_path)
        output_file.parent.mkdir(parents=True, exist_ok=True)

        with open(output_file, 'w', encoding='utf-8') as f:
            f.write(markdown_content)
