#!/usr/bin/env python3
"""
Example usage of the PowerPointConverter module.
This demonstrates how to use the converter programmatically.
"""

from pptx_to_markdown.converter import PowerPointConverter


def main():
    # Example 1: Basic conversion
    print("=== Example 1: Basic Conversion ===")
    try:
        converter = PowerPointConverter("sample_presentation.pptx")
        markdown = converter.convert_to_markdown()
        print(markdown)
        print("\n✅ Conversion successful!\n")
    except FileNotFoundError:
        print("⚠️  sample_presentation.pptx not found. Create a test file to see this in action.\n")

    # Example 2: Save to file
    print("=== Example 2: Save to File ===")
    try:
        converter = PowerPointConverter("sample_presentation.pptx")
        converter.save_to_file("output.md")
        print("✅ Saved to output.md\n")
    except FileNotFoundError:
        print("⚠️  sample_presentation.pptx not found.\n")

    # Example 3: Custom output path
    print("=== Example 3: Custom Output Path ===")
    print("Use: pptx-to-md input.pptx -o custom_output.md\n")


if __name__ == "__main__":
    main()
