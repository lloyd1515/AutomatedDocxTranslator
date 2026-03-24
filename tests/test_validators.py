"""
Unit tests for validators.py
Tests document validation logic
"""
import pytest
import os
import sys
from docx import Document

# Add parent directory to path
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from validators import DocumentValidator, validate_file


@pytest.fixture
def temp_docx(tmp_path):
    """Create a temporary valid .docx file for testing"""
    doc = Document()
    doc.add_heading('Test Document', 0)
    doc.add_paragraph('This is a test paragraph with some content.')
    doc.add_paragraph('Another paragraph for testing.')

    path = tmp_path / "test.docx"
    doc.save(path)
    return str(path)


@pytest.fixture
def empty_docx(tmp_path):
    """Create an empty .docx file"""
    doc = Document()
    path = tmp_path / "empty.docx"
    doc.save(path)
    return str(path)


class TestDocumentValidator:
    """Test DocumentValidator class"""

    def test_validate_valid_document(self, temp_docx):
        """Valid document should pass validation"""
        is_valid, errors = DocumentValidator.validate_docx(temp_docx)

        assert is_valid is True
        assert len(errors) == 0

    def test_validate_nonexistent_file(self):
        """Non-existent file should fail validation"""
        is_valid, errors = DocumentValidator.validate_docx("nonexistent.docx")

        assert is_valid is False
        assert len(errors) > 0
        assert any("does not exist" in err.lower() for err in errors)

    def test_validate_empty_document(self, empty_docx):
        """Empty document should fail validation"""
        is_valid, errors = DocumentValidator.validate_docx(empty_docx)

        assert is_valid is False
        assert any("no text" in err.lower() for err in errors)

    def test_validate_empty_file(self, tmp_path):
        """Zero-byte file should fail validation"""
        empty_file = tmp_path / "empty_file.docx"
        empty_file.write_text("")

        is_valid, errors = DocumentValidator.validate_docx(str(empty_file))

        assert is_valid is False
        assert any("empty" in err.lower() for err in errors)

    def test_validate_invalid_format(self, tmp_path):
        """Non-docx file should fail validation"""
        text_file = tmp_path / "not_docx.docx"
        text_file.write_text("This is just plain text, not a docx")

        is_valid, errors = DocumentValidator.validate_docx(str(text_file))

        assert is_valid is False
        assert any("not a valid" in err.lower() or "invalid" in err.lower() for err in errors)

    def test_get_document_stats(self, temp_docx):
        """Should return correct document statistics"""
        stats = DocumentValidator.get_document_stats(temp_docx)

        assert 'paragraphs' in stats
        assert 'tables' in stats
        assert 'sections' in stats
        assert 'total_text_length' in stats
        assert 'images' in stats

        # Check expected values
        assert stats['paragraphs'] > 0
        assert stats['sections'] >= 1
        assert stats['total_text_length'] > 0

    def test_get_stats_invalid_file(self):
        """Stats for invalid file should return error"""
        stats = DocumentValidator.get_document_stats("nonexistent.docx")

        assert 'error' in stats

    def test_validate_file_convenience_function(self, temp_docx):
        """Convenience function should work same as class method"""
        is_valid, errors = validate_file(temp_docx)

        assert is_valid is True
        assert len(errors) == 0


class TestDocumentSize:
    """Test file size validation"""

    def test_validate_oversized_document(self, tmp_path):
        """Document larger than MAX_SIZE_MB should fail"""
        # Create a document
        doc = Document()

        # Add lots of text to make it large
        for i in range(10000):
            doc.add_paragraph("A" * 1000)  # Adds ~10KB per iteration = ~100MB total

        large_file = tmp_path / "large.docx"
        doc.save(large_file)

        # Check actual size
        size_mb = os.path.getsize(large_file) / 1024 / 1024

        # Only test if file is actually large
        if size_mb > DocumentValidator.MAX_SIZE_BYTES / 1024 / 1024:
            is_valid, errors = DocumentValidator.validate_docx(str(large_file))

            assert is_valid is False
            assert any("too large" in err.lower() for err in errors)


class TestDocumentContent:
    """Test document content validation"""

    def test_validate_document_with_only_whitespace(self, tmp_path):
        """Document with only whitespace should fail"""
        doc = Document()
        doc.add_paragraph("   ")
        doc.add_paragraph("\t\t")
        doc.add_paragraph("\n\n")

        whitespace_doc = tmp_path / "whitespace.docx"
        doc.save(whitespace_doc)

        is_valid, errors = DocumentValidator.validate_docx(str(whitespace_doc))

        assert is_valid is False
        assert any("no text" in err.lower() for err in errors)

    def test_validate_document_with_tables(self, tmp_path):
        """Document with tables should be valid"""
        doc = Document()
        doc.add_paragraph("Content before table")

        table = doc.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "Cell 1"
        table.cell(0, 1).text = "Cell 2"

        doc.add_paragraph("Content after table")

        table_doc = tmp_path / "with_table.docx"
        doc.save(table_doc)

        is_valid, errors = DocumentValidator.validate_docx(str(table_doc))

        assert is_valid is True
        assert len(errors) == 0

        # Check stats include tables
        stats = DocumentValidator.get_document_stats(str(table_doc))
        assert stats['tables'] >= 1


if __name__ == '__main__':
    pytest.main([__file__, '-v'])
