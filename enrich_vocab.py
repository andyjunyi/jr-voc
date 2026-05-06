"""
Enrich vocabulary with KK phonetics, POS, and Chinese translations for unlisted words.
Strategy:
  1. Lemmatize inflected forms → inherit data from Excel base word
  2. Use eng_to_ipa for KK phonetics
  3. Use NLTK POS tagger for part of speech
  4. Batch-translate to Traditional Chinese via Google Translate
  5. Cache results in enrich_cache.json (re-run safe)
  6. Regenerate index.html
"""
import json, time, re, sys, io, os
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

import pdfplumber
import pandas as pd
import eng_to_ipa as eipa
import nltk
from nltk.stem import WordNetLemmatizer
from nltk.corpus import wordnet as wn
from deep_translator import GoogleTranslator
from collections import defaultdict

for pkg in ['wordnet', 'averaged_perceptron_tagger_eng', 'omw-1.4']:
    nltk.download(pkg, quiet=True)

# ── Configuration ────────────────────────────────────────────────────────────
PDF_YEARS = {
    '110': '110P_English.pdf',
    '111': '111P_English.pdf',
    '112': '112P_English.pdf',
    '113': '113P_English.pdf',
    '114': '114P_English.pdf',
}
CACHE_FILE = 'enrich_cache.json'
BATCH_SIZE  = 40    # words per Google Translate request
BATCH_DELAY = 2.0   # seconds between batches

# ── Import shared word lists from build_vocab.py (single source of truth) ────
from build_vocab import STOP_WORDS, SIGHT_WORDS, NOISE_WORDS, SIGHT_WORD_DATA

# ── POS mappings ─────────────────────────────────────────────────────────────
TAG_TO_ZH = {
    'NN': '名詞', 'NNS': '名詞', 'NNP': '專有名詞', 'NNPS': '專有名詞',
    'VB': '動詞', 'VBD': '動詞', 'VBG': '動詞',
    'VBN': '動詞', 'VBP': '動詞', 'VBZ': '動詞',
    'JJ': '形容詞', 'JJR': '形容詞', 'JJS': '形容詞',
    'RB': '副詞',  'RBR': '副詞',  'RBS': '副詞',
    'IN': '介系詞', 'CC': '連接詞',
    'PRP': '代名詞', 'PRP$': '代名詞', 'WP': '代名詞',
}
TAG_TO_WN = {
    'JJ': wn.ADJ, 'JJR': wn.ADJ, 'JJS': wn.ADJ,
    'NN': wn.NOUN, 'NNS': wn.NOUN,
    'RB': wn.ADV, 'RBR': wn.ADV, 'RBS': wn.ADV,
    'VB': wn.VERB, 'VBD': wn.VERB, 'VBG': wn.VERB,
    'VBN': wn.VERB, 'VBP': wn.VERB, 'VBZ': wn.VERB,
}
POS_ABBR = {
    '名詞': 'n.', '動詞': 'v.', '形容詞': 'adj.', '副詞': 'adv.',
    '介系詞': 'prep.', '連接詞': 'conj.', '代名詞': 'pron.', '專有名詞': '',
}
LEMMATIZER = WordNetLemmatizer()

# ── Helpers ───────────────────────────────────────────────────────────────────
def get_ipa(word):
    result = eipa.convert(word)
    return result if result != word else ''

def get_nltk_pos(word):
    """Return (nltk_tag, zh_pos, wn_pos_or_None) for a single word.
    Capitalizes the word so NLTK can detect proper nouns (NNP) correctly."""
    tag = nltk.pos_tag([word.capitalize()])[0][1]
    zh  = TAG_TO_ZH.get(tag, '其他')
    wnp = TAG_TO_WN.get(tag, None)
    return tag, zh, wnp

def lemmatize_to_base(word, excel_data):
    """Try all wordnet POS forms; return (lemma, wn_pos) if found in Excel."""
    for wnp in [wn.NOUN, wn.VERB, wn.ADJ, wn.ADV]:
        lemma = LEMMATIZER.lemmatize(word, wnp)
        if lemma != word and lemma in excel_data:
            return lemma, wnp
    return None, None

def batch_translate(words, delay=BATCH_DELAY):
    """Translate a list of English words to Traditional Chinese in batches.
    Returns dict {word: translation_string}."""
    results = {}
    chunks = [words[i:i+BATCH_SIZE] for i in range(0, len(words), BATCH_SIZE)]
    translator = GoogleTranslator(source='en', target='zh-TW')
    for idx, chunk in enumerate(chunks, 1):
        print(f"  Translating batch {idx}/{len(chunks)} ({len(chunk)} words)...")
        joined = '\n'.join(chunk)
        try:
            translated = translator.translate(joined)
            parts = translated.split('\n') if translated else []
            # Align translations with words (Google sometimes merges/drops lines)
            if len(parts) == len(chunk):
                for w, t in zip(chunk, parts):
                    results[w] = t.strip()
            else:
                # Fallback: translate one by one for this chunk
                print(f"    Batch mismatch ({len(chunk)} words → {len(parts)} results). Falling back to individual calls...")
                for w in chunk:
                    try:
                        results[w] = translator.translate(w).strip()
                        time.sleep(0.5)
                    except Exception as e:
                        print(f"    Failed: {w} — {e}")
                        results[w] = ''
        except Exception as e:
            print(f"  Batch failed: {e}. Retrying individually...")
            for w in chunk:
                try:
                    results[w] = translator.translate(w).strip()
                    time.sleep(0.5)
                except Exception as e2:
                    print(f"    Failed: {w} — {e2}")
                    results[w] = ''
        if idx < len(chunks):
            time.sleep(delay)
    return results

# ── Data loading (same as build_vocab.py) ────────────────────────────────────
def load_excel_data():
    df = pd.read_excel('2000單字.xlsx')
    vocab = {}
    for _, row in df.iterrows():
        word = str(row['英文']).strip().lower()
        def v(col):
            val = row.get(col, None)
            return str(val).strip() if pd.notna(val) and str(val) != 'nan' else ''
        vocab[word] = {
            'kk': v('KK音標'), 'translation': v('中譯'),
            'pos': v('詞性'),  'example': v('例句'), 'ex_trans': v('翻譯'),
        }
    return vocab

def extract_words_from_pdf(pdf_path):
    words = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                words.extend(re.findall(r'[a-zA-Z]{2,}', text))
    return [w.lower() for w in words]

# ── Main ──────────────────────────────────────────────────────────────────────
def main():
    print("=" * 60)
    print("Step 1: Loading Excel vocabulary data...")
    excel_data = load_excel_data()
    print(f"  {len(excel_data)} words loaded")

    print("Step 2: Extracting words from PDFs...")
    word_year_counts = defaultdict(lambda: defaultdict(int))
    for year, pdf_file in PDF_YEARS.items():
        words = extract_words_from_pdf(pdf_file)
        for w in words:
            word_year_counts[w][year] += 1
        print(f"  {year}: {len(words)} tokens")

    print("Step 3: Loading enrichment cache...")
    cache = {}
    if os.path.exists(CACHE_FILE):
        with open(CACHE_FILE, encoding='utf-8') as f:
            cache = json.load(f)
        print(f"  {len(cache)} cached entries")
    else:
        print("  No cache found — will fetch all data")

    print("Step 4: Identifying words needing enrichment...")
    need_enrich = [
        w for w in word_year_counts
        if w not in excel_data
        and w not in STOP_WORDS
        and w not in cache
    ]
    print(f"  {len(need_enrich)} words need enrichment")

    # Step 5: Lemmatize → try to inherit Excel base-word data
    print("Step 5: Lemmatizing inflected forms...")
    lemma_resolved = {}
    still_need = []
    for word in need_enrich:
        base, wnp = lemmatize_to_base(word, excel_data)
        if base:
            lemma_resolved[word] = base
        else:
            still_need.append(word)
    print(f"  {len(lemma_resolved)} resolved via lemmatization")
    print(f"  {len(still_need)} words still need IPA + POS + translation")

    # Step 6: IPA + POS for still-needed words
    print("Step 6: Generating IPA phonetics and POS tags...")
    word_meta = {}  # word → {kk, pos_zh, is_proper}
    for word in still_need:
        ipa = get_ipa(word)
        tag, zh_pos, _ = get_nltk_pos(word)
        word_meta[word] = {
            'kk': ipa,
            'pos': zh_pos,
            'is_proper': tag in ('NNP', 'NNPS'),
        }

    # Step 7: Batch-translate non-proper-noun words
    to_translate = [w for w in still_need if not word_meta[w]['is_proper']]
    print(f"Step 7: Translating {len(to_translate)} words to Traditional Chinese...")
    if to_translate:
        translations = batch_translate(to_translate)
    else:
        translations = {}
        print("  Nothing to translate")

    # Step 8: Build cache entries for newly enriched words
    print("Step 8: Building cache entries...")
    for word, base in lemma_resolved.items():
        e = excel_data[base]
        cache[word] = {
            'kk': get_ipa(word) or e['kk'],
            'translation': e['translation'],
            'pos': e['pos'],
            'example': '',
            'ex_trans': '',
            'source': f'lemma:{base}',
        }

    for word in still_need:
        meta = word_meta[word]
        trans_raw = translations.get(word, '') if not meta['is_proper'] else ''
        pos_abbr = POS_ABBR.get(meta['pos'], '')
        if trans_raw and pos_abbr:
            trans_display = f'({pos_abbr}) {trans_raw}'
        elif trans_raw:
            trans_display = trans_raw
        else:
            trans_display = '(專有名詞)' if meta['is_proper'] else ''
        cache[word] = {
            'kk': meta['kk'],
            'translation': trans_display,
            'pos': meta['pos'],
            'example': '',
            'ex_trans': '',
            'source': 'auto',
        }

    print(f"  Saving cache ({len(cache)} total entries) → {CACHE_FILE}")
    with open(CACHE_FILE, 'w', encoding='utf-8') as f:
        json.dump(cache, f, ensure_ascii=False, indent=2)

    # Step 9: Build final vocabulary list
    print("Step 9: Building vocabulary list...")
    vocab_list = []
    for word, year_counts in word_year_counts.items():
        total = sum(year_counts.values())
        sight_cat = SIGHT_WORDS.get(word, 'Noise' if word in NOISE_WORDS else '')
        entry = {
            'word': word,
            'total': total,
            'years': dict(year_counts),
            'kk': '', 'translation': '', 'pos': '',
            'example': '', 'ex_trans': '',
            'in_excel': False,
            'is_stop': bool(sight_cat),
            'sight_cat': sight_cat,
            'source': '',
        }
        if word in excel_data:
            e = excel_data[word]
            entry.update({
                'kk': e['kk'], 'translation': e['translation'],
                'pos': e['pos'], 'example': e['example'],
                'ex_trans': e['ex_trans'],
                'in_excel': True, 'source': 'excel',
            })
        elif word in cache:
            c = cache[word]
            entry.update({
                'kk': c['kk'], 'translation': c['translation'],
                'pos': c['pos'], 'example': c.get('example',''),
                'ex_trans': c.get('ex_trans',''),
                'in_excel': False, 'source': c.get('source','auto'),
            })
        # Fill in sight words that are still missing data
        if not entry['kk'] and word in SIGHT_WORD_DATA:
            kk, pos, tr = SIGHT_WORD_DATA[word]
            entry.update({'kk': kk, 'pos': pos, 'translation': tr, 'source': 'sight'})
        vocab_list.append(entry)

    vocab_list.sort(key=lambda x: -x['total'])
    enriched_count = sum(1 for v in vocab_list if not v['in_excel'] and v['translation'])
    sight_filled  = sum(1 for v in vocab_list if v.get('source') == 'sight')
    print(f"  Total words: {len(vocab_list)}")
    print(f"  In Excel: {sum(1 for v in vocab_list if v['in_excel'])}")
    print(f"  Auto-enriched: {enriched_count}")
    print(f"  Sight word data applied: {sight_filled}")
    print(f"  Still empty: {sum(1 for v in vocab_list if not v['translation'])}")

    print("Step 10: Generating index.html...")
    _generate_html(vocab_list)
    print("=" * 60)
    print("Done! Open index.html in your browser.")


# ── HTML generation (imported from build_vocab.py template) ──────────────────
def _generate_html(vocab_list):
    import build_vocab
    vocab_json = json.dumps(vocab_list, ensure_ascii=False, separators=(',', ':'))
    html = build_vocab.HTML_TEMPLATE.replace('/*VOCAB_DATA*/', vocab_json)
    with open('index.html', 'w', encoding='utf-8') as f:
        f.write(html)
    print(f"  index.html written ({len(html)//1024} KB)")


if __name__ == '__main__':
    main()
