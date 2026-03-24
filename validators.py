"""
Document validation module for AutomatedDocxTranslator
Validates .docx files before processing to catch common issues early
"""
import os
from typing import Tuple, List
from docx import Document
from config import config


class DocumentValidator:
    """Validates documents before translation"""

    MAX_SIZE_BYTES = config.MAX_FILE_SIZE_MB * 1024 * 1024
    MIN_PARAGRAPHS = 1
    MIN_TEXT_LENGTH = 1

    @staticmethod
    def validate_docx(file_path: str) -> Tuple[bool, List[str]]:
        """
        Validate a .docx document before translation.

        Args:
            file_path: Path to the .docx file to validate

        Returns:
            Tuple of (is_valid, list_of_error_messages)
            - is_valid: True if document passes all checks
            - list_of_error_messages: List of validation errors (empty if valid)

        Example:
            >>> valid, errors = DocumentValidator.validate_docx("test.docx")
            >>> if not valid:
            ...     print("Validation failed:", errors)
        """
        errors = []

        # 1. Check file exists
        if not os.path.exists(file_path):
            errors.append("File does not exist")
            return False, errors

        # 2. Check file size
        try:
            size = os.path.getsize(file_path)

            if size == 0:
                errors.append("File is empty (0 bytes)")

            if size > DocumentValidator.MAX_SIZE_BYTES:
                size_mb = size / 1024 / 1024
                max_mb = config.MAX_FILE_SIZE_MB
                errors.append(
                    f"File too large: {size_mb:.1f}MB (maximum allowed: {max_mb}MB)"
                )

        except OSError as e:
            errors.append(f"Cannot read file: {str(e)}")
            return False, errors

        # 3. Try to open as .docx
        try:
            doc = Document(file_path)

            # 4. Check has paragraphs
            if len(doc.paragraphs) < DocumentValidator.MIN_PARAGRAPHS:
                errors.append("Document has no paragraphs")

            # 5. Check for text content
            total_text = ""
            for para in doc.paragraphs:
                total_text += para.text.strip()

            if len(total_text) < DocumentValidator.MIN_TEXT_LENGTH:
                errors.append("Document contains no text to translate")

            # 6. Check for corrupted structure
            try:
                # Try to access sections (common corruption point)
                _ = len(doc.sections)

                # Try to iterate paragraphs
                for _ in doc.paragraphs:
                    pass

            except Exception as e:
                errors.append(f"Document structure appears corrupted: {str(e)}")

        except Exception as e:
            # Catch-all for any python-docx errors
            error_msg = str(e)

            if "not a zip file" in error_msg.lower():
                errors.append("File is not a valid .docx file (not a zip archive)")
            elif "bad zip" in error_msg.lower():
                errors.append("File appears to be corrupted (bad zip structure)")
            else:
                errors.append(f"Invalid .docx file: {error_msg}")

        return len(errors) == 0, errors

    @staticmethod
    def get_document_stats(file_path: str) -> dict:
        """
        Get statistics about a document for logging/debugging.

        Args:
            file_path: Path to the .docx file

        Returns:
            Dictionary with document statistics

        Example:
            >>> stats = DocumentValidator.get_document_stats("test.docx")
            >>> print(f"Document has {stats['paragraphs']} paragraphs")
        """
        try:
            doc = Document(file_path)

            stats = {
                "file_size_mb": os.path.getsize(file_path) / 1024 / 1024,
                "paragraphs": len(doc.paragraphs),
                "tables": len(doc.tables),
                "sections": len(doc.sections),
                "total_text_length": sum(len(p.text) for p in doc.paragraphs),
                "non_empty_paragraphs": sum(1 for p in doc.paragraphs if p.text.strip()),
            }

            # Count images
            xml = doc.element.xml
            stats["images"] = xml.count("w:drawing") + xml.count("w:pict")

            return stats

        except Exception as e:
            return {"error": str(e)}


# Convenience function for quick validation
def validate_file(file_path: str) -> Tuple[bool, List[str]]:
    """
    Quick validation function - alias for DocumentValidator.validate_docx

    Args:
        file_path: Path to file to validate

    Returns:
        Tuple of (is_valid, error_messages)
    """
    return DocumentValidator.validate_docx(file_path)
