"""
Build vocabulary database from GSAT exam PDFs and 2000-word Excel list.
Generates a self-contained index.html with search functionality.
"""
import pdfplumber
import pandas as pd
import json
import re
import sys
import io
from collections import defaultdict

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

PDF_YEARS = {
    '110': '110P_English.pdf',
    '111': '111P_English.pdf',
    '112': '112P_English.pdf',
    '113': '113P_English.pdf',
    '114': '114P_English.pdf',
}

# ── Sight words from 英文 sight words, stop words.docx ───────────────────────
_DOLCH_PRE_K = "a and away big blue can come down find for funny go help here i in is it jump little look make me my not one play red run said see the three to two up we where yellow you"
_DOLCH_K     = "all am are at ate be black brown but came did do eat four get good have he into like must new no now on our out please pretty ran ride saw say she so soon that there they this too under want was well went what white who will with yes"
_DOLCH_1     = "after again an any as ask by could every fly from give going had has her him his how just know let live may of old once open over put round some stop take thank them think walk were when"
_DOLCH_2     = "always around because been before best both buy call cold does dont fast first five found gave goes green its made many off or pull read right sing sit sleep tell their these those upon us use very wash which why wish work would write your"
_DOLCH_3     = "about better bring carry clean cut done draw drink eight fall far full got grow hold hot hurt if keep kind laugh light long much myself never only own pick seven shall show six small start ten today together try warm"
_DOLCH_NOUNS = "apple baby back ball bear bed bell bird birthday boat box boy bread brother cake car cat chair chicken children christmas coat corn cow day dog doll door duck egg eye farm farmer father feet fire fish floor flower fly foot game garden girl good grass ground hand head hill home horse house kitty leg letter man men milk money morning mother name nest night paper party picture pig rabbit rain ring robin santa school seed sheep shoe sister snow song squirrel stick street sun table thing time top toy tree watch water way wind window wood"
_FRY_100     = "the of and a to in is you that it he was for on are as with his they i at be this have from or one had by word but not what all were we when your can said there use an each which she do how their if will up other about out many then them these so some her would make like him into time has look two more write go see number no way could people my than first water been call who oil its now find long down day did get come made may part"

def _build_sight_words():
    m = {}
    for w in _DOLCH_PRE_K.split(): m.setdefault(w, 'Dolch Pre-K')
    for w in _DOLCH_K.split():     m.setdefault(w, 'Dolch K')
    for w in _DOLCH_1.split():     m.setdefault(w, 'Dolch 1')
    for w in _DOLCH_2.split():     m.setdefault(w, 'Dolch 2')
    for w in _DOLCH_3.split():     m.setdefault(w, 'Dolch 3')
    for w in _DOLCH_NOUNS.split(): m.setdefault(w, 'Dolch 名詞')
    for w in _FRY_100.split():     m.setdefault(w, 'Fry 100')
    return m

SIGHT_WORDS = _build_sight_words()
# Contraction artifacts / noise tokens (not real words)
NOISE_WORDS = set("ll ve re don didn doesnt isn arent wasnt werent haven hasn hadn wouldnt couldnt shouldnt mustnt".split())
# Backward-compat alias used by enrich_vocab.py
STOP_WORDS = set(SIGHT_WORDS) | NOISE_WORDS

# ── Hardcoded KK / POS / 中譯 for sight words not in the Excel 2000-word list ─
# Format: word → (KK音標, 詞性, 中譯)
SIGHT_WORD_DATA = {
    'the':    ('ðə',        '其他',   '(冠詞) 這；那（定冠詞）'),
    'and':    ('ænd',       '連接詞', '(conj.) 和，與'),
    'it':     ('ɪt',        '代名詞', '(pron.) 它'),
    'is':     ('ɪz',        '動詞',   '(v.) 是（be 的第三人稱單數現在式）'),
    'was':    ('wɑz',       '動詞',   '(v.) 是（be 的過去式）'),
    'they':   ('ðe',        '代名詞', '(pron.) 他們'),
    'he':     ('hi',        '代名詞', '(pron.) 他'),
    'you':    ('ju',        '代名詞', '(pron.) 你；你們'),
    'are':    ('ɑr',        '動詞',   '(v.) 是（be 的複數現在式）'),
    'at':     ('æt',        '介系詞', '(prep.) 在；於'),
    'his':    ('hɪz',       '代名詞', '(pron.) 他的'),
    'we':     ('wi',        '代名詞', '(pron.) 我們'),
    'their':  ('ðɛr',       '代名詞', '(pron.) 他們的'),
    'she':    ('ʃi',        '代名詞', '(pron.) 她'),
    'be':     ('bi',        '動詞',   '(v.) 是；存在'),
    'do':     ('du',        '動詞',   '(v.) 做；執行'),
    'her':    ('hɝ',        '代名詞', '(pron.) 她；她的'),
    'has':    ('hæz',       '動詞',   '(v.) 有（have 的第三人稱單數現在式）'),
    'them':   ('ðɛm',       '代名詞', '(pron.) 他們（受格）'),
    'were':   ('wɝ',        '動詞',   '(v.) 是（be 的複數過去式）'),
    'would':  ('wʊd',       '動詞',   '(v.) 將會；願意（助動詞）'),
    'does':   ('dʌz',       '動詞',   '(v.) 做（do 的第三人稱單數現在式）'),
    'him':    ('hɪm',       '代名詞', '(pron.) 他（受格）'),
    'my':     ('maɪ',       '代名詞', '(pron.) 我的'),
    'did':    ('dɪd',       '動詞',   '(v.) 做（do 的過去式）'),
    'an':     ('æn',        '其他',   '(冠詞) 一個（不定冠詞，用於母音前）'),
    'me':     ('mi',        '代名詞', '(pron.) 我（受格）'),
    'much':   ('mʌtʃ',      '形容詞', '(adj.) 許多的；大量的'),
    'its':    ('ɪts',       '代名詞', '(pron.) 它的'),
    'made':   ('med',       '動詞',   '(v.) 製作（make 的過去式）'),
    'had':    ('hæd',       '動詞',   '(v.) 有（have 的過去式）'),
    'your':   ('jʊr',       '代名詞', '(pron.) 你的；你們的'),
    'us':     ('ʌs',        '代名詞', '(pron.) 我們（受格）'),
    'got':    ('gɑt',       '動詞',   '(v.) 得到（get 的過去式）'),
    'said':   ('sɛd',       '動詞',   '(v.) 說（say 的過去式）'),
    'going':  ('ˈgoɪŋ',     '動詞',   '(v.) 去（go 的現在分詞）'),
    'our':    ('aʊr',       '代名詞', '(pron.) 我們的'),
    'could':  ('kʊd',       '動詞',   '(v.) 能夠（can 的過去式）'),
    'found':  ('faʊnd',     '動詞',   '(v.) 找到（find 的過去式）'),
    'best':   ('bɛst',      '形容詞', '(adj.) 最好的'),
    'been':   ('bɪn',       '動詞',   '(v.) 是（be 的過去分詞）'),
    'went':   ('wɛnt',      '動詞',   '(v.) 去（go 的過去式）'),
    'gave':   ('gev',       '動詞',   '(v.) 給（give 的過去式）'),
    'came':   ('kem',       '動詞',   '(v.) 來（come 的過去式）'),
    'ran':    ('ræn',       '動詞',   '(v.) 跑（run 的過去式）'),
    'am':     ('æm',        '動詞',   '(v.) 是（be 的第一人稱單數現在式）'),
    'saw':    ('sɔ',        '動詞',   '(v.) 看見（see 的過去式）'),
    'goes':   ('goz',       '動詞',   '(v.) 去（go 的第三人稱單數現在式）'),
    'done':   ('dʌn',       '動詞',   '(v.) 完成（do 的過去分詞）'),
    'myself': ('maɪˈsɛlf',  '代名詞', '(pron.) 我自己'),
    'ate':    ('et',        '動詞',   '(v.) 吃（eat 的過去式）'),
}


def load_excel_data():
    df = pd.read_excel('2000單字.xlsx')
    vocab = {}
    for _, row in df.iterrows():
        word = str(row['英文']).strip().lower()
        kk = str(row['KK音標']).strip() if pd.notna(row['KK音標']) else ''
        trans = str(row['中譯']).strip() if pd.notna(row['中譯']) else ''
        pos = str(row['詞性']).strip() if pd.notna(row['詞性']) else ''
        example = str(row['例句']).strip() if pd.notna(row['例句']) else ''
        ex_trans = str(row['翻譯']).strip() if pd.notna(row['翻譯']) else ''
        if kk == 'nan': kk = ''
        if trans == 'nan': trans = ''
        if pos == 'nan': pos = ''
        if example == 'nan': example = ''
        if ex_trans == 'nan': ex_trans = ''
        vocab[word] = {
            'kk': kk,
            'translation': trans,
            'pos': pos,
            'example': example,
            'ex_trans': ex_trans,
        }
    return vocab


def extract_words_from_pdf(pdf_path):
    """Return list of (word, year) tuples from all pages in the PDF."""
    words = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                found = re.findall(r'[a-zA-Z]{2,}', text)
                words.extend([w.lower() for w in found])
    return words


def build_vocab_data(excel_data, word_year_counts):
    vocab_list = []
    for word, year_counts in word_year_counts.items():
        total = sum(year_counts.values())
        sight_cat = SIGHT_WORDS.get(word, 'Noise' if word in NOISE_WORDS else '')
        entry = {
            'word': word,
            'total': total,
            'years': dict(year_counts),
            'kk': '',
            'translation': '',
            'pos': '',
            'example': '',
            'ex_trans': '',
            'in_excel': False,
            'is_stop': bool(sight_cat),
            'sight_cat': sight_cat,
        }
        if word in excel_data:
            e = excel_data[word]
            entry.update({
                'kk': e['kk'],
                'translation': e['translation'],
                'pos': e['pos'],
                'example': e['example'],
                'ex_trans': e['ex_trans'],
                'in_excel': True,
            })
        vocab_list.append(entry)

    vocab_list.sort(key=lambda x: -x['total'])
    return vocab_list


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="zh-TW">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>國中英語會考 單字查詢系統</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:'Segoe UI',system-ui,-apple-system,sans-serif;background:#f1f5f9;color:#1e293b;min-height:100vh}
a{color:inherit;text-decoration:none}

/* Header */
header{background:linear-gradient(135deg,#1e40af 0%,#4f46e5 100%);color:#fff;padding:28px 24px 22px;text-align:center;box-shadow:0 4px 12px rgba(0,0,0,.2)}
header h1{font-size:1.7rem;font-weight:700;letter-spacing:.5px}
header p{margin-top:6px;opacity:.85;font-size:.9rem}

/* Container */
.container{max-width:1200px;margin:0 auto;padding:20px 16px}

/* Search */
.search-wrap{position:relative;margin-bottom:16px}
.search-wrap input{width:100%;padding:12px 16px 12px 44px;border:2px solid #e2e8f0;border-radius:10px;font-size:1rem;outline:none;transition:border-color .2s,box-shadow .2s;background:#fff}
.search-wrap input:focus{border-color:#3b82f6;box-shadow:0 0 0 3px rgba(59,130,246,.15)}
.search-icon{position:absolute;left:14px;top:50%;transform:translateY(-50%);color:#94a3b8;font-size:1.1rem;pointer-events:none}

/* Filter card */
.filter-card{background:#fff;border-radius:12px;padding:16px 20px;margin-bottom:16px;box-shadow:0 1px 4px rgba(0,0,0,.07)}
.filter-row{display:flex;flex-wrap:wrap;align-items:center;gap:8px;margin-bottom:10px}
.filter-row:last-child{margin-bottom:0}
.filter-label{font-size:.8rem;font-weight:600;color:#64748b;white-space:nowrap;min-width:60px}
.year-cb{display:inline-flex;align-items:center;gap:4px;font-size:.85rem;cursor:pointer;user-select:none;padding:4px 10px;border-radius:20px;border:1.5px solid #e2e8f0;background:#f8fafc;transition:all .15s}
.year-cb:hover{border-color:#94a3b8}
.year-cb input{display:none}
.year-cb.checked{color:#fff;border-color:transparent}
.year-cb[data-yr="110"].checked{background:#3b82f6}
.year-cb[data-yr="111"].checked{background:#10b981}
.year-cb[data-yr="112"].checked{background:#f59e0b}
.year-cb[data-yr="113"].checked{background:#ef4444}
.year-cb[data-yr="114"].checked{background:#8b5cf6}
.pos-btn{padding:4px 12px;border-radius:20px;border:1.5px solid #e2e8f0;background:#f8fafc;font-size:.82rem;cursor:pointer;transition:all .15s;font-family:inherit}
.pos-btn:hover{border-color:#94a3b8}
.pos-btn.active{color:#fff;border-color:transparent;background:#1e40af}
.toggle-stop{display:inline-flex;align-items:center;gap:6px;font-size:.82rem;cursor:pointer;user-select:none;padding:4px 12px;border-radius:20px;border:1.5px solid #e2e8f0;background:#f8fafc;transition:all .15s}
.toggle-stop.on{background:#fef3c7;border-color:#f59e0b;color:#92400e}
.toggle-stop input{display:none}
.dl-link{display:inline-flex;align-items:center;gap:5px;padding:4px 12px;border-radius:20px;border:1.5px solid #cbd5e1;background:#fff;font-size:.82rem;color:#475569;text-decoration:none;transition:all .15s;white-space:nowrap;margin-left:auto}
.dl-link:hover{border-color:#3b82f6;color:#1e40af;background:#eff6ff}

/* Stats bar */
.stats-bar{display:flex;align-items:center;justify-content:space-between;margin-bottom:12px;font-size:.85rem;color:#64748b}
.stats-bar strong{color:#1e293b}
.sort-hint{font-size:.78rem;color:#94a3b8}

/* Table */
.table-wrap{background:#fff;border-radius:12px;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,.07);overflow-x:auto}
table{width:100%;border-collapse:collapse;font-size:.88rem}
thead tr{background:#1e40af;color:#fff}
th{padding:12px 14px;text-align:left;font-weight:600;white-space:nowrap;font-size:.82rem;letter-spacing:.3px}
th.sortable{cursor:pointer;user-select:none}
th.sortable:hover{background:#2563eb}
th.sort-asc::after{content:' ↑'}
th.sort-desc::after{content:' ↓'}
tbody tr{border-bottom:1px solid #f1f5f9;transition:background .1s}
tbody tr:hover{background:#f8fafc}
tbody tr:last-child{border-bottom:none}
tbody tr.stop-word{opacity:.55}
td{padding:10px 14px;vertical-align:middle}
.word-cell{font-weight:600;color:#1e40af;font-size:.95rem;white-space:nowrap}
mark{background:#fef08a;border-radius:2px;padding:0 2px;font-weight:inherit;color:inherit}
.kk-cell{font-family:'Segoe UI',monospace;color:#475569;font-size:.85rem;white-space:nowrap}
.pos-badge{display:inline-block;padding:2px 8px;border-radius:10px;font-size:.75rem;font-weight:600;white-space:nowrap}
.pos-名詞{background:#dbeafe;color:#1d4ed8}
.pos-動詞{background:#d1fae5;color:#065f46}
.pos-形容詞{background:#fef3c7;color:#92400e}
.pos-副詞{background:#ede9fe;color:#5b21b6}
.pos-介系詞{background:#fce7f3;color:#9d174d}
.pos-連接詞{background:#cffafe;color:#164e63}
.pos-代名詞{background:#ffedd5;color:#9a3412}
.pos-其他{background:#f1f5f9;color:#475569}
.pos-未收錄{background:#f1f5f9;color:#94a3b8}
.trans-cell{max-width:200px;color:#334155}
.count-cell{text-align:center;font-weight:700;color:#1e40af;font-size:1rem}
.years-cell{white-space:nowrap}
.yr-tag{display:inline-block;padding:1px 7px;border-radius:10px;font-size:.72rem;font-weight:600;margin:1px 2px;color:#fff}
.yr-110{background:#3b82f6}
.yr-111{background:#10b981}
.yr-112{background:#f59e0b}
.yr-113{background:#ef4444}
.yr-114{background:#8b5cf6}
.no-excel{color:#94a3b8;font-size:.78rem}

/* Sight-word / noise badges */
.sw-badge{display:inline-block;font-size:.65rem;padding:1px 6px;border-radius:8px;font-weight:600;white-space:nowrap;margin-left:4px;vertical-align:middle}
.sw-Dolch-Pre-K{background:#dcfce7;color:#14532d}
.sw-Dolch-K{background:#bbf7d0;color:#166534}
.sw-Dolch-1{background:#bfdbfe;color:#1e40af}
.sw-Dolch-2{background:#c7d2fe;color:#3730a3}
.sw-Dolch-3{background:#ddd6fe;color:#5b21b6}
.sw-Dolch-名詞{background:#fed7aa;color:#9a3412}
.sw-Fry-100{background:#fde68a;color:#92400e}
.sw-Noise{background:#f1f5f9;color:#94a3b8}

/* Empty state */
.empty{text-align:center;padding:60px 20px;color:#94a3b8}
.empty .icon{font-size:3rem;margin-bottom:12px}

/* Pagination */
.pagination{display:flex;justify-content:center;align-items:center;gap:4px;margin-top:20px;flex-wrap:wrap}
.page-btn{padding:6px 12px;border-radius:8px;border:1.5px solid #e2e8f0;background:#fff;cursor:pointer;font-size:.85rem;transition:all .15s;font-family:inherit}
.page-btn:hover{border-color:#3b82f6;color:#3b82f6}
.page-btn.active{background:#1e40af;border-color:#1e40af;color:#fff;font-weight:700}
.page-btn.disabled{opacity:.4;cursor:default;pointer-events:none}
.page-info{font-size:.82rem;color:#64748b;margin:0 8px}

/* Responsive */
@media(max-width:640px){
  header h1{font-size:1.3rem}
  th,td{padding:8px 10px}
  .trans-cell{max-width:120px}
}
</style>
</head>
<body>
<header>
  <h1>📚 國中英語會考 單字查詢系統</h1>
  <p>110年 ～ 114年 英語科閱讀試題本詞彙統計分析</p>
</header>

<div class="container">
  <!-- Search -->
  <div class="search-wrap">
    <span class="search-icon">🔍</span>
    <input type="text" id="searchInput" placeholder="搜尋單字 或 中文翻譯..." oninput="onSearch()">
  </div>

  <!-- Filters -->
  <div class="filter-card">
    <div class="filter-row">
      <span class="filter-label">年份</span>
      <label class="year-cb checked" data-yr="110"><input type="checkbox" value="110" checked onchange="onFilter()">110年</label>
      <label class="year-cb checked" data-yr="111"><input type="checkbox" value="111" checked onchange="onFilter()">111年</label>
      <label class="year-cb checked" data-yr="112"><input type="checkbox" value="112" checked onchange="onFilter()">112年</label>
      <label class="year-cb checked" data-yr="113"><input type="checkbox" value="113" checked onchange="onFilter()">113年</label>
      <label class="year-cb checked" data-yr="114"><input type="checkbox" value="114" checked onchange="onFilter()">114年</label>
    </div>
    <div class="filter-row">
      <span class="filter-label">詞性</span>
      <div id="posBtns" style="display:flex;flex-wrap:wrap;gap:6px">
        <button class="pos-btn active" data-pos="all" onclick="setPOS(this)">全部</button>
        <button class="pos-btn" data-pos="名詞" onclick="setPOS(this)">📘 名詞</button>
        <button class="pos-btn" data-pos="動詞" onclick="setPOS(this)">🟢 動詞</button>
        <button class="pos-btn" data-pos="形容詞" onclick="setPOS(this)">🟡 形容詞</button>
        <button class="pos-btn" data-pos="副詞" onclick="setPOS(this)">🟣 副詞</button>
        <button class="pos-btn" data-pos="介系詞" onclick="setPOS(this)">🩷 介系詞</button>
        <button class="pos-btn" data-pos="連接詞" onclick="setPOS(this)">🩵 連接詞</button>
        <button class="pos-btn" data-pos="代名詞" onclick="setPOS(this)">🟠 代名詞</button>
        <button class="pos-btn" data-pos="其他" onclick="setPOS(this)">⚪ 其他</button>
        <button class="pos-btn" data-pos="未收錄" onclick="setPOS(this)">❓ 未收錄</button>
      </div>
    </div>
    <div class="filter-row">
      <span class="filter-label">標記</span>
      <div style="display:flex;flex-wrap:wrap;gap:6px">
        <button class="pos-btn active" data-mark="all"    onclick="setMark(this)">全部</button>
        <button class="pos-btn" data-mark="sight"  onclick="setMark(this)">👁 Sight Words</button>
        <button class="pos-btn" data-mark="normal" onclick="setMark(this)">📖 一般詞彙</button>
      </div>
      <label class="toggle-stop" id="stopToggle" onclick="toggleStop()" style="margin-left:8px">
        <input type="checkbox" id="showStopCb">
        <span id="stopLabel">顯示 Sight / Stop Words</span>
      </label>
      <a class="dl-link" href="英文 sight words, stop words.pdf" download>
        ⬇ Sight &amp; Stop Words 說明
      </a>
    </div>
  </div>

  <!-- Stats -->
  <div class="stats-bar">
    <div>顯示 <strong id="showCount">0</strong> 筆，共 <strong id="totalCount">0</strong> 筆單字</div>
    <div class="sort-hint">點擊欄位標題可排序</div>
  </div>

  <!-- Table -->
  <div class="table-wrap">
    <table>
      <thead>
        <tr>
          <th class="sortable" onclick="sortBy('word')" id="th-word">單字</th>
          <th>KK音標</th>
          <th>詞性</th>
          <th>中譯</th>
          <th class="sortable" onclick="sortBy('total')" id="th-total">出現次數</th>
          <th>年分分佈</th>
        </tr>
      </thead>
      <tbody id="vocabTbody"></tbody>
    </table>
  </div>
  <div id="emptyState" class="empty" style="display:none">
    <div class="icon">🔎</div>
    <div>找不到符合條件的單字</div>
  </div>

  <!-- Pagination -->
  <div class="pagination" id="pagination"></div>
</div>

<script>
const VOCAB_DATA = /*VOCAB_DATA*/;

const ITEMS_PER_PAGE = 50;
let filtered = [];
let currentPage = 1;
let sortField = 'total';
let sortDir = -1;
let selectedPOS  = 'all';
let selectedMark = 'all';
let showStop = false;
let searchQuery = '';

function getSelectedYears() {
  return Array.from(document.querySelectorAll('.year-cb input:checked')).map(c => c.value);
}

function onSearch() {
  searchQuery = document.getElementById('searchInput').value.trim().toLowerCase();
  currentPage = 1;
  applyFilters();
}

function onFilter() {
  // Sync year-cb visual state
  document.querySelectorAll('.year-cb').forEach(el => {
    el.classList.toggle('checked', el.querySelector('input').checked);
  });
  currentPage = 1;
  applyFilters();
}

function setPOS(btn) {
  document.querySelectorAll('.pos-btn').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  selectedPOS = btn.dataset.pos;
  currentPage = 1;
  applyFilters();
}

function setMark(btn) {
  document.querySelectorAll('[data-mark]').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  selectedMark = btn.dataset.mark;
  // When "sight only" or "normal only" is chosen, force showStop to match
  if (selectedMark === 'sight')  { showStop = true;  syncStopToggle(); }
  if (selectedMark === 'normal') { showStop = false; syncStopToggle(); }
  currentPage = 1;
  applyFilters();
}

function syncStopToggle() {
  const toggle = document.getElementById('stopToggle');
  const label  = document.getElementById('stopLabel');
  toggle.classList.toggle('on', showStop);
  label.textContent = showStop ? '隱藏 Sight / Stop Words' : '顯示 Sight / Stop Words';
}

function toggleStop() {
  showStop = !showStop;
  syncStopToggle();
  // Reset mark filter to "all" when manually toggling
  selectedMark = 'all';
  document.querySelectorAll('[data-mark]').forEach(b =>
    b.classList.toggle('active', b.dataset.mark === 'all'));
  currentPage = 1;
  applyFilters();
}

function applyFilters() {
  const years = getSelectedYears();
  filtered = VOCAB_DATA.filter(item => {
    // Mark filter
    if (selectedMark === 'sight'  && !item.sight_cat) return false;
    if (selectedMark === 'normal' &&  item.sight_cat) return false;
    if (selectedMark === 'all' && !showStop && item.is_stop) return false;
    // Year filter
    if (years.length > 0) {
      const inYear = years.some(y => item.years[y] > 0);
      if (!inYear) return false;
    }
    // POS filter
    if (selectedPOS !== 'all') {
      const itemPOS = item.pos || '未收錄';
      if (selectedPOS === '未收錄') {
        if (item.in_excel) return false;
      } else {
        if (itemPOS !== selectedPOS) return false;
      }
    }
    // Search
    if (searchQuery) {
      const inWord = item.word.includes(searchQuery);
      const inTrans = item.translation.toLowerCase().includes(searchQuery);
      if (!inWord && !inTrans) return false;
    }
    return true;
  });

  // Sort
  filtered.sort((a, b) => {
    let av = a[sortField], bv = b[sortField];
    if (typeof av === 'string') {
      return sortDir * av.localeCompare(bv);
    }
    return sortDir * (av - bv);
  });

  document.getElementById('showCount').textContent = filtered.length;
  document.getElementById('totalCount').textContent = VOCAB_DATA.filter(v => !v.is_stop || showStop).length;
  renderPage();
}

function sortBy(field) {
  if (sortField === field) {
    sortDir = -sortDir;
  } else {
    sortField = field;
    sortDir = field === 'word' ? 1 : -1;
  }
  // Update header indicators
  document.querySelectorAll('th').forEach(th => {
    th.classList.remove('sort-asc', 'sort-desc');
  });
  const th = document.getElementById('th-' + field);
  if (th) th.classList.add(sortDir === 1 ? 'sort-asc' : 'sort-desc');
  currentPage = 1;
  applyFilters();
}

function hl(text, q) {
  if (!q) return escHtml(text);
  const idx = text.toLowerCase().indexOf(q);
  if (idx < 0) return escHtml(text);
  return escHtml(text.slice(0, idx)) + '<mark>' + escHtml(text.slice(idx, idx + q.length)) + '</mark>' + escHtml(text.slice(idx + q.length));
}

function escHtml(s) {
  return s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}

function posClass(pos) {
  const map = {'名詞':'名詞','動詞':'動詞','形容詞':'形容詞','副詞':'副詞','介系詞':'介系詞','連接詞':'連接詞','代名詞':'代名詞','其他':'其他'};
  return map[pos] || '未收錄';
}

function renderYears(yearsObj) {
  const YEARS = ['110','111','112','113','114'];
  return YEARS.filter(y => yearsObj[y] > 0)
    .map(y => `<span class="yr-tag yr-${y}">${y}年&nbsp;<b>${yearsObj[y]}</b></span>`)
    .join('');
}

function renderPage() {
  const start = (currentPage - 1) * ITEMS_PER_PAGE;
  const page = filtered.slice(start, start + ITEMS_PER_PAGE);
  const tbody = document.getElementById('vocabTbody');
  const empty = document.getElementById('emptyState');

  if (filtered.length === 0) {
    tbody.innerHTML = '';
    empty.style.display = 'block';
    document.getElementById('pagination').innerHTML = '';
    return;
  }
  empty.style.display = 'none';

  const q = searchQuery;
  tbody.innerHTML = page.map(item => {
    const pc = posClass(item.pos);
    const posLabel = item.pos || '未收錄';
    const stopCls = item.is_stop ? ' stop-word' : '';
    const transDisplay = item.translation ? escHtml(item.translation) : '<span class="no-excel">—</span>';
    const swBadge = item.sight_cat
      ? `<span class="sw-badge sw-${escHtml(item.sight_cat.replace(/ /g,'-'))}">${escHtml(item.sight_cat)}</span>`
      : '';
    return `<tr class="${stopCls}">
      <td class="word-cell">${hl(item.word, q)}${swBadge}</td>
      <td class="kk-cell">${item.kk ? '[' + escHtml(item.kk) + ']' : ''}</td>
      <td><span class="pos-badge pos-${pc}">${escHtml(posLabel)}</span></td>
      <td class="trans-cell">${q && item.translation ? hl(item.translation, q) : transDisplay}</td>
      <td class="count-cell">${item.total}</td>
      <td class="years-cell">${renderYears(item.years)}</td>
    </tr>`;
  }).join('');

  renderPagination();
}

function renderPagination() {
  const totalPages = Math.ceil(filtered.length / ITEMS_PER_PAGE);
  if (totalPages <= 1) { document.getElementById('pagination').innerHTML = ''; return; }

  let html = '';
  const addBtn = (label, page, cls='') => {
    html += `<button class="page-btn ${cls}" onclick="goPage(${page})">${label}</button>`;
  };
  const addActive = (page) => {
    html += `<button class="page-btn active">${page}</button>`;
  };

  html += `<button class="page-btn ${currentPage===1?'disabled':''}" onclick="goPage(${currentPage-1})">‹</button>`;

  const delta = 2;
  let pages = new Set([1, totalPages]);
  for (let i = currentPage-delta; i <= currentPage+delta; i++) {
    if (i >= 1 && i <= totalPages) pages.add(i);
  }
  const sorted = [...pages].sort((a,b)=>a-b);
  let prev = 0;
  for (const p of sorted) {
    if (p - prev > 1) html += `<span class="page-info">…</span>`;
    if (p === currentPage) addActive(p);
    else addBtn(p, p);
    prev = p;
  }

  html += `<button class="page-btn ${currentPage===totalPages?'disabled':''}" onclick="goPage(${currentPage+1})">›</button>`;
  html += `<span class="page-info">第 ${currentPage} / ${totalPages} 頁</span>`;
  document.getElementById('pagination').innerHTML = html;
}

function goPage(p) {
  const total = Math.ceil(filtered.length / ITEMS_PER_PAGE);
  if (p < 1 || p > total) return;
  currentPage = p;
  renderPage();
  window.scrollTo({top:0, behavior:'smooth'});
}

// Init
applyFilters();
// Set initial sort indicator
document.getElementById('th-total').classList.add('sort-desc');
</script>
</body>
</html>
"""


def main():
    print("Loading Excel vocabulary data...")
    excel_data = load_excel_data()
    print(f"  Loaded {len(excel_data)} words from Excel")

    word_year_counts = defaultdict(lambda: defaultdict(int))

    for year, pdf_file in PDF_YEARS.items():
        print(f"Extracting words from {pdf_file}...")
        words = extract_words_from_pdf(pdf_file)
        for word in words:
            word_year_counts[word][year] += 1
        print(f"  Year {year}: {len(words)} total tokens, {len([w for w in word_year_counts if word_year_counts[w].get(year, 0) > 0])} unique words so far")

    print("\nBuilding vocabulary database...")
    vocab_list = build_vocab_data(excel_data, word_year_counts)

    in_excel = sum(1 for v in vocab_list if v['in_excel'])
    not_stop = sum(1 for v in vocab_list if not v['is_stop'])
    print(f"  Total unique words: {len(vocab_list)}")
    print(f"  Words found in Excel: {in_excel}")
    print(f"  Non-stop words: {not_stop}")

    vocab_json = json.dumps(vocab_list, ensure_ascii=False, separators=(',', ':'))
    html = HTML_TEMPLATE.replace('/*VOCAB_DATA*/', vocab_json)

    with open('index.html', 'w', encoding='utf-8') as f:
        f.write(html)
    print("\n✓ Generated index.html successfully!")
    print("  Open index.html in your browser to use the vocabulary search system.")


if __name__ == '__main__':
    main()
