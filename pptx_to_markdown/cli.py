import click
import sys
from pathlib import Path
from .factory import get_converter


@click.command()
@click.argument('input_file', type=click.Path(exists=True))
@click.option('-o', '--output', type=click.Path(),
              help='Output markdown file path (default: input_name.md)')
def convert(input_file: str, output: str):
    """
    Convert documents to Markdown format.

    Supported formats: PowerPoint (.pptx, .ppt), Excel (.xlsx, .xlsm),
    Word (.docx), and PDF (.pdf). Extracts text, tables, and hierarchical
    structure while ignoring images, multimedia, and graphics.
    """
    try:
        input_path = Path(input_file)

        if output is None:
            output = input_path.stem + ".md"

        click.echo(f"[*] Converting: {input_path.name}")

        converter = get_converter(input_file)
        markdown_content = converter.convert_to_markdown()

        converter.save_to_file(output, markdown_content)

        click.echo(f"[OK] Successfully converted to: {output}")
        click.echo(f"[INFO] File size: {len(markdown_content)} characters")

    except FileNotFoundError as e:
        click.echo(f"[ERROR] Error: {e}", err=True)
        sys.exit(1)
    except Exception as e:
        click.echo(f"[ERROR] Error during conversion: {e}", err=True)
        sys.exit(1)


def main():
    convert()


if __name__ == '__main__':
    main()
