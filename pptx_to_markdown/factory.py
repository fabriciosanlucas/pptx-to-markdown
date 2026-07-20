from pathlib import Path

from .converter import PowerPointConverter
from .excel_converter import ExcelConverter
from .word_converter import WordConverter
from .pdf_converter import PdfConverter


CONVERTERS = {
    '.pptx': PowerPointConverter,
    '.ppt': PowerPointConverter,
    '.xlsx': ExcelConverter,
    '.xlsm': ExcelConverter,
    '.docx': WordConverter,
    '.pdf': PdfConverter,
}

SUPPORTED_EXTENSIONS = sorted(CONVERTERS.keys())


def get_converter(file_path: str):
    """Return the right converter instance for a file, based on its extension.

    Raises ValueError for unsupported extensions.
    """
    extension = Path(file_path).suffix.lower()

    converter_class = CONVERTERS.get(extension)
    if converter_class is None:
        supported = ", ".join(SUPPORTED_EXTENSIONS)
        raise ValueError(
            f"Formato no soportado: '{extension}'. Formatos validos: {supported}"
        )

    return converter_class(file_path)
