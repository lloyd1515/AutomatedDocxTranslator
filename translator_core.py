import os
import time
import re
import json
import logging
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_LINE_SPACING
import google.generativeai as genai

# Import configuration
from config import config

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
)
logger = logging.getLogger(__name__)

# Configure Gemini
genai.configure(api_key=config.GEMINI_API_KEY)
model = genai.GenerativeModel(config.GEMINI_MODEL)

# === FORMATTING HELPERS ===

def serialize_paragraph(paragraph):
    """
    Convert a paragraph into AI-readable marked-up text.
    E.g.: "This is <b>important</b>."
    Returns: (marked_text, whitespace_prefix)
    """
    # Check if paragraph has content
    if not paragraph.text or not paragraph.text.strip():
        return None, ""

    text_content = ""
    prefix = ""
    found_non_whitespace = False

    for run in paragraph.runs:
        # Skip image runs (preserve visually, but don't send to AI)
        if run._element.xpath('.//w:drawing') or run._element.xpath('.//w:pict'):
            continue

        text = run.text
        if not text:
            continue

        # Collect leading whitespace prefix until first non-whitespace char
        if not found_non_whitespace:
            # Check character by character
            i = 0
            while i < len(text) and text[i] in [' ', '\t']:
                prefix += text[i]
                i += 1

            # If we found a non-whitespace char, set the flag
            if i < len(text):
                found_non_whitespace = True
                text = text[i:]  # Remaining text (without prefix)
            else:
                # Entire run was whitespace, continue to next run
                continue

        # Add formatting markers
        if run.bold:
            text = f"<b>{text}</b>"
        if run.italic:
            text = f"<i>{text}</i>"

        text_content += text

    return text_content, prefix

def sanitize_translation(text):
    """
    Clean translated text of unexpected artifacts.

    Args:
        text: Translated text from AI

    Returns:
        Clean text without newlines and with normalized spaces
    """
    if not text:
        return text

    # Remove unexpected newlines added by AI
    text = text.replace('\n', ' ')

    # Normalize multiple spaces to a single space
    text = re.sub(r'\s+', ' ', text)

    text = text.strip()

    return text

def validate_formatting_tags(text):
    """
    Validate that <b> and <i> tags are balanced.

    Args:
        text: Text with HTML-like tags

    Returns:
        (is_valid, cleaned_text): Tuple with validation state and cleaned text
    """
    if not text:
        return True, text

    # Balance counters
    bold_open = text.count('<b>')
    bold_close = text.count('</b>')
    italic_open = text.count('<i>')
    italic_close = text.count('</i>')

    is_valid = (bold_open == bold_close) and (italic_open == italic_close)

    # If unbalanced, strip all tags
    if not is_valid:
        logger.warning(f"Unbalanced tags: <b> {bold_open}/{bold_close}, <i> {italic_open}/{italic_close}")
        cleaned = text.replace('<b>', '').replace('</b>', '').replace('<i>', '').replace('</i>', '')
        return False, cleaned

    return True, text

def apply_formatting_to_paragraph_v2(paragraph, translated_text_with_tags, prefix):
    """
    Robust paragraph reconstruction that preserves images and eliminates empty runs.

    Strategy:
    1. Identify runs with images/non-text content
    2. Completely remove text-only runs
    3. Reconstruct text with formatting
    4. Images remain intact in original position
    """
    # Sanitize translated text (remove unexpected newlines)
    translated_text_with_tags = sanitize_translation(translated_text_with_tags)

    # Validate tags
    is_valid, translated_text_with_tags = validate_formatting_tags(translated_text_with_tags)
    if not is_valid:
        logger.warning(f"Fixed unbalanced tags in paragraph")

    # Step 1: Identify runs with non-text content
    # IMPORTANT: Save current runs list to maintain object identity
    current_runs = list(paragraph.runs)
    image_runs = []

    for run in current_runs:
        has_drawing = run._element.xpath('.//w:drawing')
        has_pict = run._element.xpath('.//w:pict')
        if has_drawing or has_pict:
            image_runs.append(run)
            logger.info(f"Found image in paragraph, preserving it")

    # Step 2: Completely remove text-only runs from XML (don't just empty them)
    for run in current_runs:
        if run not in image_runs:
            paragraph._element.remove(run._element)

    # Step 3: Parse and reconstruct with formatting
    tokens = re.split(r'(<[/]?b>|<[/]?i>)', translated_text_with_tags)

    current_bold = False
    current_italic = False

    # Add prefix before anything (if needed)
    # Note: If images exist, new text runs are appended after them.
    # Trade-off: images preserved, text appended.
    if prefix:
        run = paragraph.add_run(prefix)
        run.bold = False
        run.italic = False

    # Reconstruct text with formatting
    for token in tokens:
        if token == "<b>":
            current_bold = True
        elif token == "</b>":
            current_bold = False
        elif token == "<i>":
            current_italic = True
        elif token == "</i>":
            current_italic = False
        elif token:  # Text normal
            run = paragraph.add_run(token)
            run.bold = current_bold
            run.italic = current_italic

            # Set default font size
            if run.font.size is None:
                run.font.size = Pt(11)


def compress_layout(paragraph, original_len, translated_len):
    """
    Apply aggressive compression to maintain page count.
    Strategies:
    1. Reduce Font Size (down to MIN_FONT_SIZE_PT)
    2. Tighten Line Spacing (Force 0.9x if expanded)
    3. Reduce Space After/Before (Force reduction even if None/Default)
    """
    ratio = translated_len / max(1, original_len)
    
    # Trigger compression if text expanded by >5%
    if ratio < 1.05:
        return

    # 1. FONT SIZE REDUCTION
    size_reduction = 0
    if ratio > 1.30: # >30% expansion
        size_reduction = 1.5
    elif ratio > 1.15: # >15% expansion
        size_reduction = 1.0
    elif ratio > 1.05: # >5% expansion
        size_reduction = 0.5
    
    min_size = Pt(config.MIN_FONT_SIZE_PT)
    
    for run in paragraph.runs:
        if run.font.size:
            current_size = run.font.size
            new_size = current_size - Pt(size_reduction)
            if new_size < min_size:
                new_size = min_size
            run.font.size = new_size
    
    # 2. LINE SPACING
    # Force 0.9 line spacing if expansion is significant
    pf = paragraph.paragraph_format
    if ratio > 1.10:
        # If it was EXACTLY, we leave it (risky to change), but if it was None/Single/Multiple, we squeeze
        if pf.line_spacing_rule != WD_LINE_SPACING.EXACTLY:
            pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            pf.line_spacing = 0.9  # 90% of font size (Tight!)
    
    # 3. PARAGRAPH SPACING (Space After)
    # Default Word spacing is often 8-10pt. We want to crush this if expanded.
    
    # Handle Space After
    if pf.space_after is None:
        # Assume default is around 10pt, set to 4pt
        pf.space_after = Pt(4)
    else:
        # If set, reduce by 50%
        try:
            if hasattr(pf.space_after, 'pt'):
                current = pf.space_after.pt
                pf.space_after = Pt(current * 0.5)
        except:
            pass # Ignore complex values

    # Handle Space Before
    if pf.space_before is None:
        pass # Leave default before usually 0
    else:
        try:
            if hasattr(pf.space_before, 'pt'):
                current = pf.space_before.pt
                pf.space_before = Pt(current * 0.5)
        except:
            pass

# === CORE TRANSLATION LOGIC ===

def translate_batch_v5(items, target_lang):
    """
    Translate a batch of text segments via the Gemini API.
    Items is a list of tuples: (paragraph_index, marked_text)
    """
    if not items:
        return []

    texts_only = [item[1] for item in items]

    joined_text = "\n|||\n".join(texts_only)
    prompt = f"""
    Translate the following text segments into {target_lang}.
    RULES:
    1. Maintain the original meaning and tone.
    2. PRESERVE HTML TAGS: <b>, </b>, <i>, </i> exactly where they belong in the translation.
    3. Do NOT translate the tags themselves.
    4. The segments are separated by '|||'. Return ONLY the segments separated by '|||'.

    Input:
    {joined_text}
    """

    try:
        # Add timeout to prevent hanging (60 seconds)
        response = model.generate_content(
            prompt,
            request_options={"timeout": 60}
        )

        if not response or not response.text:
            logger.error("Empty response from Gemini API")
            return texts_only

        translated_joined = response.text.strip()
        translated_segments = [sanitize_translation(s) for s in translated_joined.split("|||")]

        if len(translated_segments) != len(texts_only):
            logger.warning("Mismatch in batch size. Fallback to single translation.")
            return [translate_single_v5(t, target_lang) for t in texts_only]

        return translated_segments
    except Exception as e:
        logger.error(f"Batch translation error: {e}")
        return texts_only

def translate_single_v5(text, target_lang):
    try:
        prompt = f"Translate to {target_lang}. Keep <b>/<i> tags: {text}"
        # Add timeout to prevent hanging (30 seconds for single translation)
        response = model.generate_content(
            prompt,
            request_options={"timeout": 30}
        )

        if not response or not response.text:
            logger.error("Empty response from Gemini API for single translation")
            return text

        return sanitize_translation(response.text)
    except Exception as e:
        logger.error(f"Single translation error: {e}")
        return text

def process_docx(file_path, output_path, target_language=None, progress_callback=None):
    """
    Process and translate a DOCX file while preserving formatting.

    Args:
        file_path: Path to input .docx file
        output_path: Path to save translated .docx file
        target_language: Target language (defaults to config.TARGET_LANGUAGE)
        progress_callback: Optional callback function(percent: int) for progress updates
    """
    target_language = target_language or config.TARGET_LANGUAGE
    logger.info(f"Starting translation: {file_path} -> {target_language}")
    doc = Document(file_path)
    
    # Collect ALL paragraphs (Body, Tables, Headers, TextBoxes, Recursive)
    all_paragraphs = []

    def collect_from_element(element):
        # Manual recursive iteration over common elements
        for child in element.iter():
            if child.tag.endswith('p'):
                # Create Paragraph object from XML element
                from docx.text.paragraph import Paragraph
                p = Paragraph(child, doc)
                if p.text and p.text.strip():
                    all_paragraphs.append(p)
                    
    collect_from_element(doc.element.body)
    
    # Also collect headers/footers explicitly (iter() sometimes misses them)
    for section in doc.sections:
        for header in [section.header, section.first_page_header, section.even_page_header]:
            if header: collect_from_element(header._element)
        for footer in [section.footer, section.first_page_footer, section.even_page_footer]:
            if footer: collect_from_element(footer._element)

    logger.info(f"Total paragraphs found: {len(all_paragraphs)}")
    
    # Prepare batches
    batch_items = []     # (index_in_all_paragraphs, marked_text)
    prefixes_map = {}    # index -> prefix
    original_lengths = {} # index -> length
    
    for i, p in enumerate(all_paragraphs):
        try:
            marked_text, prefix = serialize_paragraph(p)
            if marked_text and len(marked_text) > 1 and not marked_text.isnumeric():
                batch_items.append((i, marked_text))
                prefixes_map[i] = prefix
                original_lengths[i] = len(marked_text)
        except Exception as e:
            logger.warning(f"Skipping paragraph {i} due to error: {e}")

    # Checkpoint system for error recovery
    checkpoint_path = output_path + ".checkpoint"
    completed_batches = set()

    if os.path.exists(checkpoint_path):
        try:
            with open(checkpoint_path, 'r') as f:
                checkpoint_data = json.load(f)
                completed_batches = set(checkpoint_data.get('completed_batches', []))
            logger.info(f"Resuming from checkpoint: {len(completed_batches)} batches completed")
        except:
            logger.info("Could not load checkpoint, starting fresh")

    # Translate
    BATCH_SIZE = config.BATCH_SIZE
    logger.info(f"Translating {len(batch_items)} segments in {(len(batch_items) + config.BATCH_SIZE - 1) // config.BATCH_SIZE} batches...")

    total_batches = (len(batch_items) + BATCH_SIZE - 1) // BATCH_SIZE

    for batch_num, i in enumerate(range(0, len(batch_items), BATCH_SIZE)):
        # Skip if already completed
        if i in completed_batches:
            logger.info(f"Skipping batch {batch_num + 1}/{total_batches} (already completed)")
            continue

        batch_chunk = batch_items[i:i+BATCH_SIZE]
        texts_to_trans = [x for x in batch_chunk]

        try:
            translated_results = translate_batch_v5(texts_to_trans, target_language)

            # Apply results
            for (idx, original_text), trans_text in zip(batch_chunk, translated_results):
                p = all_paragraphs[idx]
                prefix = prefixes_map.get(idx, "")

                try:
                    # Apply text with formatting
                    apply_formatting_to_paragraph_v2(p, trans_text, prefix)

                    # Apply compression to maintain page count
                    if idx in original_lengths:
                        compress_layout(p, original_lengths[idx], len(trans_text))

                except Exception as e:
                    logger.error(f"Error applying translation to paragraph {idx}: {e}")
                    # Fallback: plain text
                    p.text = prefix + trans_text.replace("<b>", "").replace("</b>", "").replace("<i>", "").replace("</i>", "")

            # Save checkpoint after successful batch
            completed_batches.add(i)
            with open(checkpoint_path, 'w') as f:
                json.dump({'completed_batches': list(completed_batches)}, f)

            # Save temporary document
            doc.save(output_path + ".tmp")

            # Progress callback
            if progress_callback:
                progress = int(((batch_num + 1) / total_batches) * 100)
                progress_callback(progress)

            logger.info(f"Batch {batch_num + 1}/{total_batches} completed ({int(((batch_num + 1) / total_batches) * 100)}%)")

        except Exception as e:
            logger.error(f"Error in batch {batch_num + 1}: {e}")
            logger.info("Continuing with next batch...")

        time.sleep(config.BATCH_DELAY)

    doc.save(output_path)
    logger.info(f"Translation completed and saved to: {output_path}")

    # Cleanup checkpoint and temp files
    try:
        if os.path.exists(checkpoint_path):
            os.remove(checkpoint_path)
        if os.path.exists(output_path + ".tmp"):
            os.remove(output_path + ".tmp")
        logger.info("Cleaned up temporary files")
    except Exception as e:
        logger.warning(f"Could not clean up temp files: {e}")

if __name__ == "__main__":
    import sys
    if len(sys.argv) < 3:
        print("Usage: python translator_core.py <input.docx> <output.docx> [target_language]")
        sys.exit(1)
    input_file = sys.argv[1]
    output_file = sys.argv[2]
    target_lang = sys.argv[3] if len(sys.argv) > 3 else None
    if os.path.exists(input_file):
        process_docx(input_file, output_file, target_lang)
    else:
        print(f"File not found: {input_file}")
