"""
PDF Conversion Utility Interface.

Provides native Windows conversion from editable .docx/.xlsx formats to .pdf
preserving exact print layouts.
"""

from pathlib import Path


class PdfConverter:
    """
    Handles conversion of DOCX/XLSX documents to PDF format.
    On Windows, this typically uses Microsoft Word/Excel COM automation via pywin32
    to ensure 100% faithful rendering.
    """

    @staticmethod
    def convert_docx_to_pdf(docx_path: Path, pdf_output_path: Path) -> Path:
        """
        Convert a DOCX file to PDF.
        """
        raise NotImplementedError("PDF conversion will be activated when document export is implemented.")
