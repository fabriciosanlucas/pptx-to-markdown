#!/usr/bin/env python3
r"""
Batch conversion script for documents to Markdown.
Converts PowerPoint (.pptx, .ppt), Excel (.xlsx, .xlsm), Word (.docx)
and PDF (.pdf) files to Markdown format with custom output directory.

Usage:
    python batch_convert.py <output_directory> <file1> <file2> ...

Examples:
    python batch_convert.py ./output F:\docs\presentacion.pptx F:\docs\reporte.xlsx
    python batch_convert.py C:\Markdown\docs informe.docx manual.pdf
"""

import sys
from pathlib import Path
from pptx_to_markdown.factory import get_converter, SUPPORTED_EXTENSIONS


def batch_convert(output_dir: str, input_files: list) -> dict:
    """
    Convert multiple document files to Markdown.

    Args:
        output_dir: Output directory path
        input_files: List of document file paths (pptx, ppt, xlsx, xlsm, docx, pdf)

    Returns:
        Dictionary with conversion results
    """
    output_path = Path(output_dir)
    output_path.mkdir(parents=True, exist_ok=True)

    results = {
        'successful': [],
        'failed': [],
        'total': len(input_files)
    }

    print("[INFO] Iniciando conversión por lotes...")
    print(f"[INFO] Carpeta de salida: {output_path.absolute()}")
    print(f"[INFO] Archivos a procesar: {len(input_files)}\n")
    print("-" * 70)

    for idx, input_file in enumerate(input_files, 1):
        input_path = Path(input_file)

        print(f"\n[{idx}/{len(input_files)}] Procesando: {input_path.name}")

        try:
            if not input_path.exists():
                raise FileNotFoundError(f"Archivo no encontrado: {input_file}")

            # Convert (converter is picked by file extension)
            converter = get_converter(str(input_path))
            markdown_content = converter.convert_to_markdown()

            # Save to output directory
            output_file = output_path / f"{input_path.stem}.md"
            converter.save_to_file(str(output_file), markdown_content)

            file_size = len(markdown_content)
            print(f"    [OK] Guardado: {output_file}")
            print(f"    [INFO] Tamano: {file_size} caracteres")

            results['successful'].append({
                'input': str(input_path),
                'output': str(output_file),
                'size': file_size
            })

        except FileNotFoundError as e:
            print(f"    [ERROR] {e}")
            results['failed'].append({
                'file': str(input_path),
                'error': str(e)
            })
        except Exception as e:
            print(f"    [ERROR] Error durante conversion: {e}")
            results['failed'].append({
                'file': str(input_path),
                'error': str(e)
            })

    return results


def print_summary(results: dict):
    """Print conversion summary"""
    print("\n" + "=" * 70)
    print("[RESUMEN]")
    print("=" * 70)
    print(f"Total de archivos: {results['total']}")
    print(f"Conversiones exitosas: {len(results['successful'])}")
    print(f"Errores: {len(results['failed'])}")

    if results['successful']:
        print("\n[EXITO]")
        for item in results['successful']:
            print(f"  - {Path(item['input']).name} -> {Path(item['output']).name} ({item['size']} chars)")

    if results['failed']:
        print("\n[FALLIDAS]")
        for item in results['failed']:
            print(f"  - {Path(item['file']).name}: {item['error']}")

    print("=" * 70)


def main():
    if len(sys.argv) < 2:
        print("Uso: python batch_convert.py <carpeta_salida> <archivo1> [archivo2] ...")
        print(f"\nFormatos soportados: {', '.join(SUPPORTED_EXTENSIONS)}")
        print("\nEjemplos:")
        print("  python batch_convert.py ./output presentacion.pptx reporte.xlsx")
        print("  python batch_convert.py C:\\Markdown\\docs informe.docx manual.pdf")
        sys.exit(1)

    output_dir = sys.argv[1]
    input_files = sys.argv[2:]

    if not input_files:
        print("[ERROR] Debes proporcionar al menos un archivo para convertir")
        sys.exit(1)

    results = batch_convert(output_dir, input_files)
    print_summary(results)

    # Exit with appropriate code
    sys.exit(0 if len(results['failed']) == 0 else 1)


if __name__ == '__main__':
    main()
