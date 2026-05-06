"""
比對 Sight Words（Dolch + Fry）與 國中935單.xlsx，
列出未收錄在 935 單字表的 sight words，產生獨立 HTML 報告。
"""
import sys, json, pandas as pd
sys.stdout.reconfigure(encoding='utf-8')

from build_vocab import SIGHT_WORDS, SIGHT_WORD_DATA

# ── 1. 載入 935 單字表 ────────────────────────────────────────────────────────
df935 = pd.read_excel('國中935單.xlsx')
words_935 = set(str(w).strip().lower() for w in df935['單字'].dropna())
print(f'935 單字表：{len(words_935)} 個單字')

# ── 2. 載入 2000 單字表（補充資料用）────────────────────────────────────────
df2000 = pd.read_excel('2000單字.xlsx')
data_2000 = {}
for _, row in df2000.iterrows():
    w = str(row['英文']).strip().lower()
    def v(col):
        val = row.get(col)
        return str(val).strip() if pd.notna(val) and str(val) != 'nan' else ''
    data_2000[w] = {'kk': v('KK音標'), 'trans': v('中譯'), 'pos': v('詞性')}

# ── 3. 整理所有 sight words（去重，保留最早的分類）───────────────────────────
# SIGHT_WORDS: {word: category}  (已由 build_vocab.py 建立，優先順序 Pre-K → Fry)
all_sight = {}
# 依照分類順序整理（setdefault 已保留第一次出現的分類）
for word, cat in SIGHT_WORDS.items():
    all_sight[word] = cat

print(f'Sight words 總計：{len(all_sight)} 個（含所有 Dolch + Fry）')

# ── 4. 找出未收錄在 935 的 sight words ───────────────────────────────────────
not_in_935 = {w: cat for w, cat in all_sight.items() if w not in words_935}
in_935     = {w: cat for w, cat in all_sight.items() if w in words_935}
print(f'已收錄於 935：{len(in_935)} 個')
print(f'未收錄於 935：{len(not_in_935)} 個')

# ── 5. 為每個未收錄單字補充 KK/中譯/詞性 ─────────────────────────────────────
CAT_ORDER = ['Dolch Pre-K','Dolch K','Dolch 1','Dolch 2','Dolch 3','Dolch 名詞','Fry 100']

rows = []
for word, cat in not_in_935.items():
    kk = trans = pos = ''
    # 優先從 SIGHT_WORD_DATA（手動精校）
    if word in SIGHT_WORD_DATA:
        kk, pos, trans = SIGHT_WORD_DATA[word]
    # 其次從 2000 單字表
    elif word in data_2000:
        d = data_2000[word]
        kk, pos, trans = d['kk'], d['pos'], d['trans']
    rows.append({'word': word, 'cat': cat, 'kk': kk, 'pos': pos, 'trans': trans})

# 按字母排序（不分類）
rows.sort(key=lambda r: r['word'])

# ── 6. 按分類分組 ─────────────────────────────────────────────────────────────
from collections import defaultdict
by_cat = defaultdict(list)
for r in rows:
    by_cat[r['cat']].append(r)

# ── 7. 產生 HTML ──────────────────────────────────────────────────────────────
CAT_COLORS = {
    'Dolch Pre-K': ('#dcfce7', '#14532d'),
    'Dolch K':     ('#bbf7d0', '#166534'),
    'Dolch 1':     ('#bfdbfe', '#1e40af'),
    'Dolch 2':     ('#c7d2fe', '#3730a3'),
    'Dolch 3':     ('#ddd6fe', '#5b21b6'),
    'Dolch 名詞':   ('#fed7aa', '#9a3412'),
    'Fry 100':     ('#fde68a', '#92400e'),
}

def cat_badge(cat):
    bg, fg = CAT_COLORS.get(cat, ('#f1f5f9','#475569'))
    return f'<span style="display:inline-block;padding:2px 8px;border-radius:10px;font-size:.75rem;font-weight:700;background:{bg};color:{fg}">{cat}</span>'

def make_section(cat, items):
    bg, fg = CAT_COLORS.get(cat, ('#f1f5f9','#475569'))
    rows_html = ''
    for i, r in enumerate(items):
        bg_row = '#f8fafc' if i % 2 == 0 else '#fff'
        rows_html += f'''
        <tr style="background:{bg_row}">
          <td style="font-weight:700;color:#1e40af;font-size:.95rem;padding:9px 14px">{r["word"]}</td>
          <td style="font-family:monospace;color:#475569;padding:9px 14px">{f'[{r["kk"]}]' if r["kk"] else ''}</td>
          <td style="padding:9px 14px">{r["pos"] if r["pos"] else '<span style="color:#94a3b8">—</span>'}</td>
          <td style="color:#334155;padding:9px 14px">{r["trans"] if r["trans"] else '<span style="color:#94a3b8">—</span>'}</td>
        </tr>'''
    return f'''
  <section style="margin-bottom:28px">
    <h2 style="display:flex;align-items:center;gap:10px;margin-bottom:10px;font-size:1rem;font-weight:700;color:#1e293b">
      <span style="display:inline-block;width:14px;height:14px;border-radius:3px;background:{bg}"></span>
      {cat}
      <span style="font-size:.82rem;font-weight:400;color:#64748b">（{len(items)} 個未收錄）</span>
    </h2>
    <div style="background:#fff;border-radius:10px;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,.07);overflow-x:auto">
      <table style="width:100%;border-collapse:collapse;font-size:.88rem">
        <thead>
          <tr style="background:#1e40af;color:#fff">
            <th style="padding:10px 14px;text-align:left;font-weight:600;font-size:.82rem;white-space:nowrap">單字</th>
            <th style="padding:10px 14px;text-align:left;font-weight:600;font-size:.82rem;white-space:nowrap">KK音標</th>
            <th style="padding:10px 14px;text-align:left;font-weight:600;font-size:.82rem;white-space:nowrap">詞性</th>
            <th style="padding:10px 14px;text-align:left;font-weight:600;font-size:.82rem;white-space:nowrap">中譯</th>
          </tr>
        </thead>
        <tbody>{rows_html}
        </tbody>
      </table>
    </div>
  </section>'''

# 單一表格（不分類）
table_rows = ''
for i, r in enumerate(rows):
    bg_row = '#f8fafc' if i % 2 == 0 else '#fff'
    bg, fg = CAT_COLORS.get(r['cat'], ('#f1f5f9', '#475569'))
    badge = f'<span style="display:inline-block;padding:1px 7px;border-radius:10px;font-size:.72rem;font-weight:700;background:{bg};color:{fg}">{r["cat"]}</span>'
    table_rows += f'''
    <tr style="background:{bg_row}">
      <td style="font-weight:700;color:#1e40af;font-size:.95rem;padding:9px 14px;white-space:nowrap">{r["word"]}</td>
      <td style="font-family:monospace;color:#475569;padding:9px 14px;white-space:nowrap">{f'[{r["kk"]}]' if r["kk"] else ''}</td>
      <td style="padding:9px 14px;white-space:nowrap">{r["pos"] if r["pos"] else '<span style="color:#94a3b8">—</span>'}</td>
      <td style="color:#334155;padding:9px 14px">{r["trans"] if r["trans"] else '<span style="color:#94a3b8">—</span>'}</td>
      <td style="padding:9px 14px">{badge}</td>
    </tr>'''

sections_html = f'''
  <div style="background:#fff;border-radius:12px;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,.07);overflow-x:auto;margin-bottom:24px">
    <table style="width:100%;border-collapse:collapse;font-size:.88rem">
      <thead>
        <tr style="background:#1e40af;color:#fff">
          <th style="padding:11px 14px;text-align:left;font-weight:600;font-size:.82rem">單字</th>
          <th style="padding:11px 14px;text-align:left;font-weight:600;font-size:.82rem">KK音標</th>
          <th style="padding:11px 14px;text-align:left;font-weight:600;font-size:.82rem">詞性</th>
          <th style="padding:11px 14px;text-align:left;font-weight:600;font-size:.82rem">中譯</th>
          <th style="padding:11px 14px;text-align:left;font-weight:600;font-size:.82rem">來源</th>
        </tr>
      </thead>
      <tbody>{table_rows}
      </tbody>
    </table>
  </div>'''

# 統計摘要
summary_items = ''
for cat in CAT_ORDER:
    total = sum(1 for w, c in all_sight.items() if c == cat)
    missing = len(by_cat.get(cat, []))
    covered = total - missing
    pct = round(covered / total * 100) if total else 0
    bg, fg = CAT_COLORS.get(cat, ('#f1f5f9','#475569'))
    summary_items += f'''
    <div style="background:#fff;border-radius:10px;padding:14px 18px;box-shadow:0 1px 4px rgba(0,0,0,.07);min-width:140px;flex:1">
      <div style="margin-bottom:6px">{cat_badge(cat)}</div>
      <div style="font-size:1.4rem;font-weight:800;color:#1e40af;line-height:1.2">{covered}<span style="font-size:.85rem;font-weight:400;color:#64748b"> / {total}</span></div>
      <div style="font-size:.78rem;color:#64748b;margin-top:2px">已收錄 {pct}%</div>
      <div style="margin-top:8px;height:6px;background:#f1f5f9;border-radius:3px;overflow:hidden">
        <div style="height:100%;width:{pct}%;background:{fg};border-radius:3px;transition:width .3s"></div>
      </div>
    </div>'''

html = f'''<!DOCTYPE html>
<html lang="zh-TW">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Sight Words 未收錄於 國中935單</title>
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:'Segoe UI',system-ui,-apple-system,sans-serif;background:#f1f5f9;color:#1e293b;min-height:100vh}}
</style>
</head>
<body>

<header style="background:linear-gradient(135deg,#1e40af 0%,#4f46e5 100%);color:#fff;padding:28px 24px 22px;text-align:center;box-shadow:0 4px 12px rgba(0,0,0,.2)">
  <h1 style="font-size:1.6rem;font-weight:700">👁 Sight Words 未收錄於 國中935單</h1>
  <p style="margin-top:8px;opacity:.85;font-size:.9rem">Dolch Word List + Fry Sight Words 與 國中935單.xlsx 比對結果</p>
</header>

<div style="max-width:960px;margin:0 auto;padding:24px 16px">

  <!-- 統計摘要 -->
  <div style="background:#fff;border-radius:12px;padding:20px;margin-bottom:24px;box-shadow:0 1px 4px rgba(0,0,0,.07)">
    <h2 style="font-size:.95rem;font-weight:700;color:#64748b;margin-bottom:16px;letter-spacing:.5px">收錄統計</h2>
    <div style="display:flex;flex-wrap:wrap;gap:12px">
      {summary_items}
    </div>
    <div style="margin-top:18px;padding:14px 18px;background:#fef3c7;border-radius:8px;border-left:4px solid #f59e0b">
      <strong style="color:#92400e">總計：</strong>
      <span style="color:#92400e">Sight words 共 <strong>{len(all_sight)}</strong> 個，
      其中 <strong>{len(in_935)}</strong> 個已收錄於 935 單字表，
      <strong>{len(not_in_935)}</strong> 個未收錄。</span>
    </div>
  </div>

  <!-- 各分類未收錄清單 -->
  {sections_html}

  <footer style="text-align:center;padding:20px;color:#94a3b8;font-size:.8rem">
    資料來源：Dolch Word List、Fry Sight Words、國中935單.xlsx
    &nbsp;·&nbsp;
    <a href="index.html" style="color:#3b82f6;text-decoration:none">← 返回單字查詢系統</a>
  </footer>
</div>

</body>
</html>'''

with open('sight_words_gap.html', 'w', encoding='utf-8') as f:
    f.write(html)

print(f'\n✓ 已產生 sight_words_gap.html')
print(f'  Sight words 總計：{len(all_sight)} 個')
print(f'  已收錄於 935：{len(in_935)} 個')
print(f'  未收錄於 935：{len(not_in_935)} 個')
for cat in CAT_ORDER:
    items = by_cat.get(cat, [])
    if items:
        print(f'  {cat:15} {len(items)} 個未收錄')
