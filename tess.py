import pdfplumber
import pandas as pd
import re
import os
from PIL import Image
import pytesseract
from pdf2image import convert_from_path
from camel_tools.tokenizers.word import simple_word_tokenize
from camel_tools.disambig.mle import MLEDisambiguator

# ─────────────────────────────────────────
# STEP 1A: Try extracting text directly first
# ─────────────────────────────────────────
def extract_text_direct(pdf_path):
    print("Attempting direct text extraction...")
    pages_text = {}
    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(pdf.pages):
            text = page.extract_text()
            pages_text[i] = text if text else None
    return pages_text


# ─────────────────────────────────────────
# STEP 1B: OCR fallback for pages with no/bad text
# ─────────────────────────────────────────
def ocr_page(image):
    """Run Tesseract OCR on a PIL image with Arabic."""
    config = r'--oem 3 --psm 3 -l ara'
    text = pytesseract.image_to_string(image, config=config)
    return text


def extract_text_with_ocr(pdf_path, ocr_threshold=50):
    """
    Extract text from PDF, using OCR for pages where direct
    extraction returns less than ocr_threshold characters.
    """
    print("Starting hybrid extraction (direct + OCR fallback)...")

    # First pass: direct extraction
    direct_pages = extract_text_direct(pdf_path)

    # Identify pages that need OCR
    pages_needing_ocr = [
        i for i, text in direct_pages.items()
        if text is None or len(text.strip()) < ocr_threshold
    ]

    print(f"  Direct extraction: {len(direct_pages) - len(pages_needing_ocr)} pages OK")
    print(f"  OCR needed for: {len(pages_needing_ocr)} pages")

    if pages_needing_ocr:
        print("  Converting PDF pages to images for OCR...")
        # Only convert pages that need OCR (1-indexed for pdf2image)
        images = convert_from_path(
            pdf_path,
            dpi=300,                          # higher DPI = better OCR accuracy
            first_page=min(pages_needing_ocr) + 1,
            last_page=max(pages_needing_ocr) + 1,
            poppler_path=r"C:\Users\Anaz\AppData\Local\Microsoft\WinGet\Packages\oschwartz10612.Poppler_Microsoft.Winget.Source_8wekyb3d8bbwe\poppler-25.07.0\Library\bin"
        )

        # Map images back to page numbers
        image_map = {
            page_num: images[idx]
            for idx, page_num in enumerate(
                range(min(pages_needing_ocr), max(pages_needing_ocr) + 1)
            )
            if page_num in pages_needing_ocr
        }

        print(f"  Running OCR on {len(pages_needing_ocr)} pages...")
        for i, page_num in enumerate(pages_needing_ocr):
            if page_num in image_map:
                direct_pages[page_num] = ocr_page(image_map[page_num])
            if i % 20 == 0:
                print(f"    OCR page {i+1}/{len(pages_needing_ocr)}")

    # Combine all pages in order
    full_text = "\n".join(
        text for text in direct_pages.values() if text
    )

    print(f"  Total characters extracted: {len(full_text)}")
    return full_text


# ─────────────────────────────────────────
# STEP 2: Clean and tokenize Arabic text
# ─────────────────────────────────────────
def clean_arabic_text(text):
    """Remove non-Arabic characters and noise."""
    # Keep Arabic unicode range + spaces + punctuation
    text = re.sub(r'[^\u0600-\u06FF\u0750-\u077F\s\.\،\؟\!]', ' ', text)
    # Collapse multiple spaces
    text = re.sub(r'\s+', ' ', text)
    return text.strip()


def split_into_sentences(text):
    sentences = re.split(r'[.\n،؟!]+', text)
    sentences = [s.strip() for s in sentences if len(s.strip()) > 3]
    return sentences


# ─────────────────────────────────────────
# STEP 3: Analyze with CAMeL Tools
# ─────────────────────────────────────────
def analyze_text(sentences):
    print("Loading CAMeL Tools disambiguator...")
    mle = MLEDisambiguator.pretrained('calima-msa-r13')

    target_pos = {'noun', 'verb', 'adj', 'adv'}
    vocab = {}

    print(f"Analyzing {len(sentences)} sentences...")
    for i, sentence in enumerate(sentences):
        if i % 500 == 0:
            print(f"  Sentence {i+1}/{len(sentences)}")

        try:
            tokens = simple_word_tokenize(sentence)
            if not tokens:
                continue

            disambiguated = mle.disambiguate(tokens)

            for token, d in zip(tokens, disambiguated):
                if not d.analyses:
                    continue

                analysis = d.analyses[0].analysis
                pos     = analysis.get('pos', '')
                lemma   = analysis.get('lex', token)
                gloss   = analysis.get('gloss', '')
                diac    = analysis.get('diac', token)
                root    = analysis.get('root', '')

                if pos not in target_pos:
                    continue

                if lemma not in vocab:
                    vocab[lemma] = {
                        'word':        token,
                        'lemma':       lemma,
                        'diacritized': diac,
                        'root':        root,
                        'pos':         pos,
                        'gloss':       gloss,
                        'count':       1
                    }
                else:
                    vocab[lemma]['count'] += 1

        except Exception:
            continue

    return vocab


# ─────────────────────────────────────────
# STEP 4: Export to Excel
# ─────────────────────────────────────────
def export_to_excel(vocab, output_path):
    print("Exporting to Excel...")
    df = pd.DataFrame(list(vocab.values()))

    df.columns = ['Word', 'Lemma', 'Diacritized', 'Root', 'Part of Speech', 'English Gloss', 'Frequency']
    df = df.sort_values(by=['Part of Speech', 'Frequency'], ascending=[True, False])

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='All Vocabulary', index=False)

        for pos, sheet_name in [('noun','Nouns'), ('verb','Verbs'), ('adj','Adjectives'), ('adv','Adverbs')]:
            subset = df[df['Part of Speech'] == pos]
            if not subset.empty:
                subset.to_excel(writer, sheet_name=sheet_name, index=False)

    print(f"Done! Saved to: {output_path}")
    print(f"Total unique lemmas: {len(df)}")


# ─────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────
if __name__ == "__main__":
    PDF_PATH    = "./files/fstu_arabic.pdf"      # <-- your PDF here
    OUTPUT_PATH = "./files/vocabulary_tess.xlsx"

    raw_text    = extract_text_with_ocr(pdf_path=PDF_PATH, ocr_threshold=50)
    clean_text  = clean_arabic_text(raw_text)
    sentences   = split_into_sentences(clean_text)
    vocab       = analyze_text(sentences)
    export_to_excel(vocab, OUTPUT_PATH)