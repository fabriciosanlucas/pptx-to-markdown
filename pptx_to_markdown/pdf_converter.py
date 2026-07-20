from pathlib import Path
import pdfplumber


class PdfConverter:
    """Convert PDF documents to Markdown.

    Each page becomes an H1 section ("# Página N"). Tables detected by
    pdfplumber are rendered as Markdown tables; remaining text is kept
    as plain paragraphs. PDFs without a text layer (scanned images)
    produce empty output — OCR is out of scope.
    """

    def __init__(self, file_path: str):
        self.file_path = Path(file_path)
        if not self.file_path.exists():
            raise FileNotFoundError(f"File not found: {file_path}")

    def convert_to_markdown(self) -> str:
        sections = []

        with pdfplumber.open(str(self.file_path)) as pdf:
            for page_num, page in enumerate(pdf.pages, 1):
                parts = [f"# Página {page_num}"]

                text = page.extract_text() or ""
                text = self._clean_text(text)
                if text:
                    parts.append(text)

                for table in page.extract_tables():
                    table_md = self._table_to_markdown(table)
                    if table_md:
                        parts.append(table_md)

                sections.append("\n\n".join(parts))

        return "\n\n".join(sections)

    @staticmethod
    def _clean_text(text: str) -> str:
        """Normalize whitespace while keeping paragraph breaks"""
        lines = [line.strip() for line in text.splitlines()]
        return "\n".join(line for line in lines if line)

    @staticmethod
    def _table_to_markdown(table: list) -> str:
        rows = []
        for raw_row in table:
            cells = []
            for cell in raw_row:
                text = (cell or "").replace('\n', ' ').replace('|', '\\|').strip()
                cells.append(text)
            if any(cells):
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
