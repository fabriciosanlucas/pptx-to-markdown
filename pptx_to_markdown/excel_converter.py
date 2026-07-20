from pathlib import Path
from openpyxl import load_workbook


class ExcelConverter:
    """Convert Excel workbooks (.xlsx, .xlsm) to Markdown.

    Each sheet becomes an H1 section with its data rendered as a
    Markdown table. Empty rows/columns at the edges are trimmed.
    """

    def __init__(self, file_path: str):
        self.file_path = Path(file_path)
        if not self.file_path.exists():
            raise FileNotFoundError(f"File not found: {file_path}")

        # data_only=True returns computed values instead of formulas
        self.workbook = load_workbook(str(self.file_path), data_only=True, read_only=True)

    def convert_to_markdown(self) -> str:
        sections = []

        for sheet in self.workbook.worksheets:
            rows = self._extract_rows(sheet)
            section = f"# {sheet.title}"
            if rows:
                section += "\n\n" + self._rows_to_table(rows)
            sections.append(section)

        return "\n\n".join(sections)

    def _extract_rows(self, sheet) -> list:
        """Read all non-empty rows, converting cells to clean strings"""
        rows = []
        for row in sheet.iter_rows(values_only=True):
            cells = [self._format_cell(value) for value in row]
            if any(cell for cell in cells):
                rows.append(cells)

        if not rows:
            return []

        # Trim trailing columns that are empty in every row
        max_col = max(
            (idx + 1 for cells in rows for idx, cell in enumerate(cells) if cell),
            default=0
        )
        return [cells[:max_col] for cells in rows]

    @staticmethod
    def _format_cell(value) -> str:
        if value is None:
            return ""
        if isinstance(value, float) and value == int(value):
            return str(int(value))
        return str(value).replace('\n', ' ').replace('|', '\\|').strip()

    @staticmethod
    def _rows_to_table(rows: list) -> str:
        num_cols = max(len(row) for row in rows)
        padded = [row + [""] * (num_cols - len(row)) for row in rows]

        header = padded[0]
        separator = ["---"] * num_cols

        lines = ["| " + " | ".join(header) + " |"]
        lines.append("| " + " | ".join(separator) + " |")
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
