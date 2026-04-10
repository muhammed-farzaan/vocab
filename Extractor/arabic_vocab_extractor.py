"""
Arabic Vocabulary Extractor
============================
- OCRs every page of a PDF using Tesseract (Arabic)
- Processes in batches of 10 pages to manage memory
- Analyzes with CAMeL Tools (MLE disambiguator)
- Exports rich morphological data to Excel
- Detailed progress output throughout

Requirements:
    pip install pdfplumber pandas openpyxl Pillow pytesseract pdf2image camel-tools
    uv add pdfplumber pandas openpyxl Pillow pytesseract pdf2image camel-tools tokenizers>=0.20

External:
    - Tesseract OCR installed with Arabic language pack
    - Poppler (for pdf2image)
"""

import os
import re
import sys
import time
import pandas as pd
from pdf2image import convert_from_path
import pytesseract
from camel_tools.tokenizers.word import simple_word_tokenize
from camel_tools.disambig.mle import MLEDisambiguator

pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
# ═══════════════════════════════════════════
# CONFIGURATION — edit these paths
# ═══════════════════════════════════════════
PDF_PATH = "./files/fstu_arabic.pdf"
OUTPUT_PATH = "./files/vocabulary_output_ocr.xlsx"
BATCH_SIZE = 10
OCR_DPI = 300

# Poppler bin path (Windows)
POPPLER_PATH = r"C:\Users\Anaz\AppData\Local\Microsoft\WinGet\Packages\oschwartz10612.Poppler_Microsoft.Winget.Source_8wekyb3d8bbwe\poppler-25.07.0\Library\bin"

# Tesseract executable path (uncomment and edit if not on system PATH)
# pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"


# ═══════════════════════════════════════════
# HELPERS
# ═══════════════════════════════════════════
def format_time(seconds):
    """Format seconds into human-readable string."""
    if seconds < 60:
        return f"{seconds:.0f}s"
    elif seconds < 3600:
        mins = int(seconds // 60)
        secs = int(seconds % 60)
        return f"{mins}m {secs}s"
    else:
        hrs = int(seconds // 3600)
        mins = int((seconds % 3600) // 60)
        return f"{hrs}h {mins}m"


def get_pdf_page_count(pdf_path):
    """Get total page count without loading the whole PDF."""
    import pdfplumber
    with pdfplumber.open(pdf_path) as pdf:
        return len(pdf.pages)


# ═══════════════════════════════════════════
# STEP 1: OCR — batch by batch
# ═══════════════════════════════════════════
def ocr_pdf(pdf_path, total_pages):
    """
    OCR every page of the PDF in batches.
    Returns a dict: {page_number: extracted_text}
    """
    print("=" * 60)
    print("STEP 1: OCR (Tesseract Arabic)")
    print(f"  Total pages:  {total_pages}")
    print(f"  Batch size:   {BATCH_SIZE}")
    print(f"  DPI:          {OCR_DPI}")
    print(f"  Total batches: {(total_pages + BATCH_SIZE - 1) // BATCH_SIZE}")
    print("=" * 60)

    all_text = {}
    ocr_config = r'--oem 3 --psm 3 -l ara'
    overall_start = time.time()

    for batch_start in range(0, total_pages, BATCH_SIZE):
        batch_end = min(batch_start + BATCH_SIZE, total_pages)
        batch_num = (batch_start // BATCH_SIZE) + 1
        total_batches = (total_pages + BATCH_SIZE - 1) // BATCH_SIZE

        print(f"\n--- Batch {batch_num}/{total_batches} "
              f"(pages {batch_start + 1}–{batch_end}) ---")

        batch_start_time = time.time()

        # Convert this batch to images (pdf2image uses 1-indexed pages)
        try:
            images = convert_from_path(
                pdf_path,
                dpi=OCR_DPI,
                first_page=batch_start + 1,
                last_page=batch_end,
                poppler_path=POPPLER_PATH
            )
        except Exception as e:
            print(f"  ERROR converting pages {batch_start+1}-{batch_end}: {e}")
            continue

        # OCR each page in the batch
        for i, image in enumerate(images):
            page_num = batch_start + i
            page_start = time.time()

            try:
                text = pytesseract.image_to_string(image, config=ocr_config)
                char_count = len(text.strip()) if text else 0
                all_text[page_num] = text
            except Exception as e:
                print(f"  Page {page_num + 1}: ERROR — {e}")
                all_text[page_num] = ""
                continue

            page_time = time.time() - page_start
            print(f"  Page {page_num + 1:>4}/{total_pages}  |  "
                  f"{char_count:>5} chars  |  {page_time:.1f}s")

        # Batch summary
        batch_time = time.time() - batch_start_time
        elapsed = time.time() - overall_start
        pages_done = batch_end
        pages_left = total_pages - pages_done

        if pages_done > 0:
            avg_per_page = elapsed / pages_done
            eta = avg_per_page * pages_left
        else:
            eta = 0

        print(f"  Batch time: {format_time(batch_time)}  |  "
              f"Progress: {pages_done}/{total_pages} pages  |  "
              f"Elapsed: {format_time(elapsed)}  |  "
              f"ETA: {format_time(eta)}")

        # Free memory
        del images

    total_time = time.time() - overall_start
    total_chars = sum(len(t) for t in all_text.values() if t)
    non_empty = sum(1 for t in all_text.values() if t and len(t.strip()) > 10)

    print(f"\n{'=' * 60}")
    print(f"OCR COMPLETE")
    print(f"  Pages processed:    {total_pages}")
    print(f"  Pages with text:    {non_empty}")
    print(f"  Total characters:   {total_chars:,}")
    print(f"  Total time:         {format_time(total_time)}")
    print(f"  Avg per page:       {total_time / total_pages:.1f}s")
    print(f"{'=' * 60}\n")

    return all_text


# ═══════════════════════════════════════════
# STEP 2: Clean text and extract Arabic
# ═══════════════════════════════════════════
def clean_and_extract_arabic(pages_text):
    """
    From all OCR'd text, extract only Arabic content,
    clean it, and split into sentences.
    """
    print("STEP 2: Cleaning and extracting Arabic text...")

    # Combine all pages
    raw = "\n".join(text for text in pages_text.values() if text)
    print(f"  Raw text length: {len(raw):,} characters")

    # Keep only Arabic characters, spaces, and Arabic punctuation
    arabic_only = re.sub(r'[^\u0600-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF\s\.\،\؟\!\؛]', ' ', raw)
    arabic_only = re.sub(r'\s+', ' ', arabic_only).strip()
    print(f"  Arabic text length: {len(arabic_only):,} characters")

    # Split into sentences
    sentences = re.split(r'[.\n،؟!؛]+', arabic_only)
    sentences = [s.strip() for s in sentences if len(s.strip()) > 3]
    print(f"  Sentences found: {len(sentences):,}")

    return sentences


# ═══════════════════════════════════════════
# STEP 3: Morphological analysis (CAMeL Tools)
# ═══════════════════════════════════════════
def analyze_vocabulary(sentences):
    """
    Use CAMeL Tools MLE disambiguator to analyze every token.
    Extracts nouns, verbs, adjectives, adverbs with full morphological detail.
    """
    print(f"\n{'=' * 60}")
    print("STEP 3: Morphological Analysis (CAMeL Tools)")
    print(f"  Sentences to analyze: {len(sentences):,}")
    print(f"{'=' * 60}")

    print("  Loading disambiguator (calima-msa-r13)...")
    load_start = time.time()
    mle = MLEDisambiguator.pretrained('calima-msa-r13')
    print(f"  Disambiguator loaded in {format_time(time.time() - load_start)}")

    target_pos = {'noun', 'verb', 'adj', 'adv'}
    vocab = {}
    total = len(sentences)
    analysis_start = time.time()
    tokens_processed = 0
    errors = 0

    for i, sentence in enumerate(sentences):
        # Progress every 100 sentences
        if i % 100 == 0:
            elapsed = time.time() - analysis_start
            if i > 0:
                rate = i / elapsed
                eta = (total - i) / rate
                eta_str = format_time(eta)
            else:
                eta_str = "calculating..."

            print(f"  Sentence {i + 1:>6,}/{total:,}  |  "
                  f"Unique lemmas: {len(vocab):>5}  |  "
                  f"Elapsed: {format_time(elapsed)}  |  "
                  f"ETA: {eta_str}")

        try:
            tokens = simple_word_tokenize(sentence)
            if not tokens:
                continue

            disambiguated = mle.disambiguate(tokens)
            tokens_processed += len(tokens)

            for token, d in zip(tokens, disambiguated):
                if not d.analyses:
                    continue

                a = d.analyses[0].analysis

                pos   = a.get('pos', '')
                if pos not in target_pos:
                    continue

                lemma = a.get('lex', token)
                gloss = a.get('gloss', '')
                diac  = a.get('diac', token)
                root  = a.get('root', '')
                stem  = a.get('stem', '')
                prc0  = a.get('prc0', '')   # proclitics
                prc1  = a.get('prc1', '')
                prc2  = a.get('prc2', '')
                prc3  = a.get('prc3', '')
                enc0  = a.get('enc0', '')   # enclitics
                stt   = a.get('stt', '')    # state (definite/indefinite/construct)
                cas   = a.get('cas', '')    # case
                mod   = a.get('mod', '')    # mood (for verbs)
                vox   = a.get('vox', '')    # voice (active/passive)
                per   = a.get('per', '')    # person
                asp   = a.get('asp', '')    # aspect
                num   = a.get('num', '')    # number (singular/dual/plural)
                gen   = a.get('gen', '')    # gender
                form_num = a.get('form_num', '')  # verb form (I–X)
                pattern  = a.get('atbtok', '')    # pattern

                if lemma not in vocab:
                    vocab[lemma] = {
                        'surface_form':  token,
                        'lemma':         lemma,
                        'diacritized':   diac,
                        'root':          root,
                        'stem':          stem,
                        'pos':           pos,
                        'gloss':         gloss,
                        'gender':        gen,
                        'number':        num,
                        'person':        per,
                        'aspect':        asp,
                        'mood':          mod,
                        'voice':         vox,
                        'state':         stt,
                        'case':          cas,
                        'form_num':      form_num,
                        'pattern':       pattern,
                        'frequency':     1,
                        'page_first_seen': '',  # can be enriched later
                    }
                else:
                    vocab[lemma]['frequency'] += 1

        except Exception:
            errors += 1
            continue

    total_time = time.time() - analysis_start
    print(f"\n{'=' * 60}")
    print(f"ANALYSIS COMPLETE")
    print(f"  Sentences analyzed:  {total:,}")
    print(f"  Tokens processed:    {tokens_processed:,}")
    print(f"  Unique lemmas found: {len(vocab):,}")
    print(f"  Errors/skipped:      {errors}")
    print(f"  Total time:          {format_time(total_time)}")
    print(f"{'=' * 60}\n")

    return vocab


# ═══════════════════════════════════════════
# STEP 4: Export to Excel
# ═══════════════════════════════════════════
def export_to_excel(vocab, output_path):
    """
    Export vocabulary to Excel with:
    - All Vocabulary sheet
    - Separate sheets for Nouns, Verbs, Adjectives, Adverbs
    - Columns tailored to each POS
    """
    print("STEP 4: Exporting to Excel...")

    df = pd.DataFrame(list(vocab.values()))

    if df.empty:
        print("  WARNING: No vocabulary extracted. Check your PDF and OCR settings.")
        return

    # Rename columns for readability
    col_rename = {
        'surface_form': 'Surface Form',
        'lemma':        'Lemma',
        'diacritized':  'Diacritized',
        'root':         'Root',
        'stem':         'Stem',
        'pos':          'Part of Speech',
        'gloss':        'English Meaning',
        'gender':       'Gender',
        'number':       'Number',
        'person':       'Person',
        'aspect':       'Aspect',
        'mood':         'Mood',
        'voice':        'Voice',
        'state':        'State',
        'case':         'Case',
        'form_num':     'Verb Form',
        'pattern':      'Pattern',
        'frequency':    'Frequency',
        'page_first_seen': 'First Seen (Page)',
    }
    df = df.rename(columns=col_rename)
    df = df.sort_values(by=['Part of Speech', 'Frequency'], ascending=[True, False])

    # Map CAMeL short codes to readable labels
    gender_map = {'m': 'Masculine', 'f': 'Feminine', '': ''}
    number_map = {'s': 'Singular', 'd': 'Dual', 'p': 'Plural', '': ''}
    aspect_map = {'p': 'Perfective', 'i': 'Imperfective', 'c': 'Command', '': ''}
    voice_map  = {'a': 'Active', 'p': 'Passive', '': ''}
    mood_map   = {'i': 'Indicative', 's': 'Subjunctive', 'j': 'Jussive', '': ''}
    state_map  = {'d': 'Definite', 'i': 'Indefinite', 'c': 'Construct', '': ''}
    case_map   = {'n': 'Nominative', 'a': 'Accusative', 'g': 'Genitive', '': ''}

    df['Gender'] = df['Gender'].map(gender_map).fillna(df['Gender'])
    df['Number'] = df['Number'].map(number_map).fillna(df['Number'])
    df['Aspect'] = df['Aspect'].map(aspect_map).fillna(df['Aspect'])
    df['Voice']  = df['Voice'].map(voice_map).fillna(df['Voice'])
    df['Mood']   = df['Mood'].map(mood_map).fillna(df['Mood'])
    df['State']  = df['State'].map(state_map).fillna(df['State'])
    df['Case']   = df['Case'].map(case_map).fillna(df['Case'])

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:

        # --- All Vocabulary ---
        df.to_excel(writer, sheet_name='All Vocabulary', index=False)
        print(f"  All Vocabulary: {len(df)} entries")

        # --- Nouns ---
        nouns = df[df['Part of Speech'] == 'noun'][[
            'Lemma', 'Diacritized', 'Root', 'English Meaning',
            'Gender', 'Number', 'State', 'Case', 'Pattern', 'Frequency'
        ]]
        if not nouns.empty:
            nouns.to_excel(writer, sheet_name='Nouns', index=False)
            print(f"  Nouns: {len(nouns)} entries")

        # --- Verbs ---
        verbs = df[df['Part of Speech'] == 'verb'][[
            'Lemma', 'Diacritized', 'Root', 'English Meaning',
            'Verb Form', 'Aspect', 'Mood', 'Voice', 'Person', 'Number',
            'Pattern', 'Frequency'
        ]]
        if not verbs.empty:
            verbs.to_excel(writer, sheet_name='Verbs', index=False)
            print(f"  Verbs: {len(verbs)} entries")

        # --- Adjectives ---
        adjs = df[df['Part of Speech'] == 'adj'][[
            'Lemma', 'Diacritized', 'Root', 'English Meaning',
            'Gender', 'Number', 'State', 'Case', 'Pattern', 'Frequency'
        ]]
        if not adjs.empty:
            adjs.to_excel(writer, sheet_name='Adjectives', index=False)
            print(f"  Adjectives: {len(adjs)} entries")

        # --- Adverbs ---
        advs = df[df['Part of Speech'] == 'adv'][[
            'Lemma', 'Diacritized', 'Root', 'English Meaning', 'Frequency'
        ]]
        if not advs.empty:
            advs.to_excel(writer, sheet_name='Adverbs', index=False)
            print(f"  Adverbs: {len(advs)} entries")

    file_size = os.path.getsize(output_path) / 1024
    print(f"\n  Saved to: {output_path}")
    print(f"  File size: {file_size:.1f} KB")


# ═══════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════
def main():
    print("\n" + "=" * 60)
    print("  ARABIC VOCABULARY EXTRACTOR")
    print("=" * 60)
    print(f"  PDF:    {PDF_PATH}")
    print(f"  Output: {OUTPUT_PATH}")
    print(f"  Batch:  {BATCH_SIZE} pages")
    print(f"  DPI:    {OCR_DPI}")
    print("=" * 60 + "\n")

    # Validate
    if not os.path.exists(PDF_PATH):
        print(f"ERROR: PDF not found at {PDF_PATH}")
        sys.exit(1)

    # Ensure output directory exists
    os.makedirs(os.path.dirname(OUTPUT_PATH) or '.', exist_ok=True)

    overall_start = time.time()

    # Step 1: Get page count
    print("Counting pages...")
    total_pages = get_pdf_page_count(PDF_PATH)
    print(f"  Found {total_pages} pages\n")

    # Step 2: OCR all pages
    pages_text = ocr_pdf(PDF_PATH, total_pages)

    # Step 3: Clean and extract Arabic
    sentences = clean_and_extract_arabic(pages_text)

    # Step 4: Morphological analysis
    vocab = analyze_vocabulary(sentences)

    # Step 5: Export
    export_to_excel(vocab, OUTPUT_PATH)

    total_time = time.time() - overall_start
    print(f"\n{'=' * 60}")
    print(f"  ALL DONE — Total time: {format_time(total_time)}")
    print(f"{'=' * 60}\n")


if __name__ == "__main__":
    main()
