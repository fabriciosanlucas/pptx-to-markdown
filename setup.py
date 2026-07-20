from setuptools import setup, find_packages

setup(
    name="pptx-to-markdown",
    version="0.2.0",
    description="Convert PowerPoint, Excel, Word and PDF documents to Markdown format",
    author="Fabricio San Lucas",
    packages=find_packages(),
    install_requires=[
        "python-pptx==0.6.23",
        "click==8.1.7",
        "openpyxl==3.1.2",
        "python-docx==1.1.0",
        "pdfplumber==0.11.0",
    ],
    entry_points={
        'console_scripts': [
            'pptx-to-md=pptx_to_markdown.cli:main',
        ],
    },
    python_requires=">=3.8",
)
