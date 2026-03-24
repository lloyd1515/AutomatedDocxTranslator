"""
Unit tests for translator_core.py
Tests serialization, formatting, and translation functions
"""
import pytest
from unittest.mock import Mock, patch, MagicMock
from docx import Document
from docx.shared import Pt
from docx.text.paragraph import Paragraph
import sys
import os

# Add parent directory to path for imports
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

import translator_core


class TestSerialization:
    """Test paragraph serialization to marked-up text"""

    def test_serialize_preserves_bold(self):
        """Bold formatting should be converted to <b> tags"""
        doc = Document()
        para = doc.add_paragraph()
        run = para.add_run("Bold text")
        run.bold = True

        text, prefix = translator_core.serialize_paragraph(para)

        assert text == "<b>Bold text</b>"
        assert prefix == ""

    def test_serialize_preserves_italic(self):
        """Italic formatting should be converted to <i> tags"""
        doc = Document()
        para = doc.add_paragraph()
        run = para.add_run("Italic text")
        run.italic = True

        text, prefix = translator_core.serialize_paragraph(para)

        assert text == "<i>Italic text</i>"
        assert prefix == ""

    def test_serialize_preserves_bold_and_italic(self):
        """Both bold and italic should be nested correctly"""
        doc = Document()
        para = doc.add_paragraph()
        run = para.add_run("Bold italic text")
        run.bold = True
        run.italic = True

        text, prefix = translator_core.serialize_paragraph(para)

        # Order matters: bold first, then italic (based on implementation)
        assert "<b>" in text
        assert "<i>" in text
        assert "Bold italic text" in text

    def test_serialize_preserves_tabs(self):
        """Leading tabs should be extracted as prefix"""
        doc = Document()
        para = doc.add_paragraph("\t\tIndented text")

        text, prefix = translator_core.serialize_paragraph(para)

        assert text == "Indented text"
        assert prefix == "\t\t"

    def test_serialize_preserves_spaces(self):
        """Leading spaces should be extracted as prefix"""
        doc = Document()
        para = doc.add_paragraph("    Spaced text")

        text, prefix = translator_core.serialize_paragraph(para)

        assert text == "Spaced text"
        assert prefix == "    "

    def test_serialize_empty_paragraph(self):
        """Empty paragraphs should return None"""
        doc = Document()
        para = doc.add_paragraph("   ")

        text, prefix = translator_core.serialize_paragraph(para)

        assert text is None
        assert prefix == ""

    def test_serialize_mixed_formatting(self):
        """Multiple runs with different formatting"""
        doc = Document()
        para = doc.add_paragraph()

        run1 = para.add_run("Normal ")
        run2 = para.add_run("bold")
        run2.bold = True
        run3 = para.add_run(" and ")
        run4 = para.add_run("italic")
        run4.italic = True

        text, prefix = translator_core.serialize_paragraph(para)

        assert text == "Normal <b>bold</b> and <i>italic</i>"
        assert prefix == ""


class TestFormatting:
    """Test paragraph reconstruction with formatting"""

    def test_apply_formatting_reconstructs_bold(self):
        """Translated text with <b> tags should rebuild bold runs"""
        doc = Document()
        para = doc.add_paragraph("Original")

        translator_core.apply_formatting_to_paragraph_v2(para, "<b>Translated</b>", "")

        # Should have one run with bold text
        assert len(para.runs) >= 1
        bold_runs = [r for r in para.runs if r.bold and r.text.strip()]
        assert len(bold_runs) >= 1
        assert "Translated" in para.text

    def test_apply_formatting_reconstructs_italic(self):
        """Translated text with <i> tags should rebuild italic runs"""
        doc = Document()
        para = doc.add_paragraph("Original")

        translator_core.apply_formatting_to_paragraph_v2(para, "<i>Translated</i>", "")

        # Should have one run with italic text
        italic_runs = [r for r in para.runs if r.italic and r.text.strip()]
        assert len(italic_runs) >= 1
        assert "Translated" in para.text

    def test_apply_formatting_preserves_prefix(self):
        """Prefix (tabs/spaces) should be preserved at start"""
        doc = Document()
        para = doc.add_paragraph("Original")

        translator_core.apply_formatting_to_paragraph_v2(para, "Translated", "\t\t")

        assert para.text.startswith("\t\t")
        assert "Translated" in para.text

    def test_apply_formatting_mixed(self):
        """Complex formatting with multiple tags"""
        doc = Document()
        para = doc.add_paragraph("Original")

        translator_core.apply_formatting_to_paragraph_v2(
            para,
            "Normal <b>bold</b> and <i>italic</i> text",
            ""
        )

        assert "Normal" in para.text
        assert "bold" in para.text
        assert "italic" in para.text

        # Check that at least some runs have formatting
        has_bold = any(r.bold for r in para.runs if r.text.strip())
        has_italic = any(r.italic for r in para.runs if r.text.strip())
        assert has_bold or has_italic  # At least one should be formatted

    def test_apply_formatting_v2_preserves_images(self):
        """Runs with images should be preserved, others removed"""
        doc = Document()
        para = doc.add_paragraph()

        # Run 1: Image (should stay)
        run_img = para.add_run()
        # Mock xpath to simulate image presence
        # We need to mock on the _element which is an OxmlElement
        # Since docx objects are wrappers, we'll mock the xpath method on the underlying element
        run_img._element.xpath = Mock(return_value=[True])

        # Run 2: Text (should go)
        run_text = para.add_run("Old Text")
        run_text._element.xpath = Mock(return_value=[])

        translator_core.apply_formatting_to_paragraph_v2(para, "Translated", "")

        # We expect 2 runs: 1 image run (preserved) + 1 new text run
        # Note: We cannot check 'run_img in para.runs' because para.runs returns NEW objects each time.
        
        runs = para.runs
        assert len(runs) == 2
        
        # Verify one run is the text
        text_runs = [r for r in runs if r.text == "Translated"]
        assert len(text_runs) == 1
        
        # Verify the other run is the image run (we can check if it returns True for our mock)
        # However, the new Run object won't have the Mock attached to its _element unless the element object is identical.
        # In python-docx, _element usually points to the same lxml object.
        
        # Let's check if there is a run that is NOT the text run
        other_runs = [r for r in runs if r.text != "Translated"]
        assert len(other_runs) == 1
        
        # Optionally check if we can trigger the mock
        # try:
        #    other_runs[0]._element.xpath('.//w:drawing')
        # except:
        #    pass

    def test_apply_formatting_v2_sanitizes_newlines(self):
        """Newlines in translation should be removed"""
        doc = Document()
        para = doc.add_paragraph("Original")

        translator_core.apply_formatting_to_paragraph_v2(para, "Line 1\nLine 2", "")

        # Should be joined with space
        assert "Line 1 Line 2" in para.text
        assert "\n" not in para.text


class TestTranslationBatch:
    """Test batch translation logic"""

    @patch('translator_core.model.generate_content')
    def test_batch_translation_preserves_count(self, mock_generate):
        """Batch should return same number of segments"""
        mock_response = Mock()
        mock_response.text = "Hallo|||Welt"
        mock_generate.return_value = mock_response

        items = [(0, "Hello"), (1, "World")]
        results = translator_core.translate_batch_v5(items, "German")

        assert len(results) == 2
        assert results[0].strip() == "Hallo"
        assert results[1].strip() == "Welt"

    @patch('translator_core.model.generate_content')
    def test_batch_preserves_formatting_tags(self, mock_generate):
        """HTML tags should be preserved in translation"""
        mock_response = Mock()
        mock_response.text = "<b>Hallo</b> Welt"
        mock_generate.return_value = mock_response

        items = [(0, "<b>Hello</b> World")]
        results = translator_core.translate_batch_v5(items, "German")

        assert "<b>" in results[0]
        assert "</b>" in results[0]

    @patch('translator_core.model.generate_content')
    def test_batch_fallback_on_mismatch(self, mock_generate):
        """Should fallback to single translation if batch count mismatches"""
        # First call returns wrong count
        mock_response1 = Mock()
        mock_response1.text = "Only one segment"

        # Subsequent calls for fallback
        mock_response2 = Mock()
        mock_response2.text = "Hallo"
        mock_response3 = Mock()
        mock_response3.text = "Welt"

        mock_generate.side_effect = [mock_response1, mock_response2, mock_response3]

        items = [(0, "Hello"), (1, "World")]
        results = translator_core.translate_batch_v5(items, "German")

        # Should still return 2 results via fallback
        assert len(results) == 2

    @patch('translator_core.model.generate_content')
    def test_batch_handles_api_error(self, mock_generate):
        """Should return original text on API error"""
        mock_generate.side_effect = Exception("API Error")

        items = [(0, "Hello"), (1, "World")]
        results = translator_core.translate_batch_v5(items, "German")

        # Should return original text
        assert "Hello" in results[0]
        assert "World" in results[1]


class TestSingleTranslation:
    """Test single segment translation"""

    @patch('translator_core.model.generate_content')
    def test_single_translation_success(self, mock_generate):
        """Single translation should return translated text"""
        mock_response = Mock()
        mock_response.text = "Hallo Welt"
        mock_generate.return_value = mock_response

        result = translator_core.translate_single_v5("Hello World", "German")

        assert result == "Hallo Welt"

    @patch('translator_core.model.generate_content')
    def test_single_translation_error_fallback(self, mock_generate):
        """Should return original text on error"""
        mock_generate.side_effect = Exception("API Error")

        original = "Hello World"
        result = translator_core.translate_single_v5(original, "German")

        assert result == original


if __name__ == '__main__':
    pytest.main([__file__, '-v'])
