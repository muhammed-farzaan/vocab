import pdfplumber
import pandas as pd
from camel_tools.tokenizers.word import simple_word_tokenize
from camel_tools.morphology.database import MorphologyDB
from camel_tools.morphology.analyzer import Analyzer

# ─── 1. Extract text from PDF ───────────────────────────────────────────
def extract_text_from_pdf(pdf_path):
    text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(pdf.pages):
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
            if i % 50 == 0:
                print(f"Extracted page {i}...")
    return text

# ─── 2. Tokenize Arabic text ─────────────────────────────────────────────
def tokenize(text):
    return simple_word_tokenize(text)

# ─── 3. Analyze each token with CAMeL Tools ──────────────────────────────
def analyze_tokens(tokens, analyzer):
    vocab = {}

    for token in tokens:
        # Skip non-Arabic tokens (punctuation, numbers, Latin)
        if not any('\u0600' <= c <= '\u06FF' for c in token):
            continue

        analyses = analyzer.analyze(token)
        if not analyses:
            continue

        # Take the first (highest ranked) analysis
        top = analyses[0]

        word       = token
        lemma      = top.get('lex', '')        # lemma/lexeme
        pos        = top.get('pos', '')        # noun, verb, adj, etc.
        gloss      = top.get('gloss', '')      # English gloss
        root       = top.get('root', '')       # trilateral root
        diac       = top.get('diac', '')       # diacritized form
        pattern    = top.get('pattern', '')    # morphological pattern

        # Deduplicate by lemma — keep unique vocabulary entries
        if lemma and lemma not in vocab:
            vocab[lemma] = {
                'Word (as found)': word,
                'Lemma': lemma,
                'Diacritized': diac,
                'POS': pos,
                'Root': root,
                'Pattern': pattern,
                'Gloss (English)': gloss,
            }

    return list(vocab.values())

# ─── 4. Filter by POS if needed ──────────────────────────────────────────
def filter_by_pos(vocab_list, pos_types=None):
    """
    pos_types examples: ['noun', 'verb', 'adj']
    Pass None to keep all POS.
    """
    if pos_types is None:
        return vocab_list
    return [v for v in vocab_list if v['POS'] in pos_types]

# ─── 5. Export to Excel ───────────────────────────────────────────────────
def export_to_excel(vocab_list, output_path):
    df = pd.DataFrame(vocab_list)

    # Sort alphabetically by lemma
    df = df.sort_values('Lemma')

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        # Full vocabulary sheet
        df.to_excel(writer, sheet_name='All Vocabulary', index=False)

        # Separate sheets by POS
        for pos in ['noun', 'verb', 'adj']:
            subset = df[df['POS'] == pos]
            if not subset.empty:
                subset.to_excel(writer, sheet_name=pos.capitalize() + 's', index=False)

    print(f"Exported {len(vocab_list)} entries to {output_path}")

# ─── MAIN ─────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    PDF_PATH    = "./files/fstu_arabic.pdf"
    OUTPUT_PATH = "./files/arabic_vocabulary.xlsx"

    print("Loading morphology database...")
    db       = MorphologyDB.builtin_db(flags='a')  # 'a' = analysis mode
    analyzer = Analyzer(db)

    print("Extracting text from PDF...")
    text = extract_text_from_pdf(PDF_PATH)

    print("Tokenizing...")
    tokens = tokenize(text)
    print(f"Total tokens: {len(tokens)}")

    print("Analyzing morphology...")
    vocab = analyze_tokens(tokens, analyzer)
    print(f"Unique lemmas found: {len(vocab)}")

    # Optional: filter to only nouns, verbs, adjectives
    vocab = filter_by_pos(vocab, pos_types=['noun', 'verb', 'adj'])
    print(f"After POS filter: {len(vocab)} entries")

    print("Exporting to Excel...")
    export_to_excel(vocab, OUTPUT_PATH)