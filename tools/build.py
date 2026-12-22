# -*- coding: utf-8 -*-
"""移工仲介目錄靜態站產生器。
資料來源（不入 repo）：行銷資料夾的電話名單（第1級）× 寄送母檔完整名單（官網/人員數）。
輸出：index.html、a/{許可證}/、city/{縣市}/、guide/{slug}/、data.json、
      sitemap.xml（索引檔）＋ sitemap-core.xml ＋ sitemap-agency-N.xml。
用法：python tools/build.py
"""
import json, re, os, html, datetime, collections
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = r'C:\Users\User\OneDrive\triplehai\翻譯小幫手_行銷'
BASE = 'https://triplehai.com/agencies'
TODAY = datetime.date.today().isoformat()
CHUNK = 400          # 每個仲介 sitemap 分檔的網址數

# ── 官網欄位正規化 ──────────────────────────────────────
def clean_url(raw):
    """把手填的網址整理成合法的 http(s) 網址；是 email 或補不出合法網址就回傳空字串（不猜）。"""
    s = str(raw or '').strip()
    scheme = 'http'
    # 剝掉開頭的 scheme，含缺冒號、缺斜線、多斜線、重複寫（http:/x、HTTP:x、http//x、http://http://x）
    while (m := re.match(r'(https?)\s*(?::[\s/]*|/[\s/]*)', s, re.I)):
        scheme, s = m.group(1).lower(), s[m.end():]
    host, rest = re.match(r'([^/?#]*)(.*)', s, re.S).groups()
    host = re.sub(r'\s*\.\s*', '.', host).strip().lower()
    label = r'[^\W_](?:(?:[^\W_]|-)*[^\W_])?'      # 含中文網域
    if not re.fullmatch(rf'(?:{label}\.)+(?:xn--[a-z0-9-]+|[^\W\d_]{{2,}})(?::\d+)?', host):
        return ''                                   # email 的 @ 也會在這裡被擋下
    if re.search(r'\s', rest):
        return ''
    return f'{scheme}://{host}{rest}'

# ── 讀取與串接 ──────────────────────────────────────────
wb = openpyxl.load_workbook(SRC + r'\翻譯小幫手_國內仲介電話名單_移工判定版_2026-08-12.xlsx', read_only=True)
ws = wb['第1級_確認移工仲介']
rows = list(ws.iter_rows(min_row=1, values_only=True))
hdr = {v: i for i, v in enumerate(rows[0])}
tier1 = []
for r in rows[1:]:
    if not r[hdr['機構名稱']]:
        continue
    times = None
    m = re.search(r'(\d+)次', str(r[hdr['判定依據']] or ''))
    if m:
        times = int(m.group(1))
    tier1.append({
        'no': str(r[hdr['許可證']]).zfill(4),
        'name': str(r[hdr['機構名稱']]).strip(),
        'city': str(r[hdr['縣市']] or '').strip(),
        'district': str(r[hdr['行政區']] or '').strip(),
        'tel': str(r[hdr['電話']] or '').strip(),
        'addr': str(r[hdr['地址']] or '').strip(),
        'score': round(float(r[hdr['評鑑總分']]), 1) if r[hdr['評鑑總分']] else None,
        'year': int(r[hdr['最近受評年度']]) if r[hdr['最近受評年度']] else None,
        'times': times,
        'permit_end': str(r[hdr['許可迄日']] or '').strip()[:10],
    })
wb.close()

wb = openpyxl.load_workbook(SRC + r'\寄送系統\寄送母檔.xlsx', read_only=True)
ws = wb['完整名單']
rows = list(ws.iter_rows(min_row=4, values_only=True))
hdr = {v: i for i, v in enumerate(rows[0])}
full = {}
for r in rows[1:]:
    if not r[hdr['許可證']]:
        continue
    full[str(r[hdr['許可證']]).zfill(4)] = {
        'website': clean_url(r[hdr['公司網址']]),
        'pro': r[hdr['專業人員數']] or None,
        'staff': r[hdr['從業人員數']] or None,
        'official': str(r[hdr['官方詳情頁']] or '').strip(),
    }
wb.close()

for a in tier1:
    extra = full.get(a['no'], {})
    a['website'] = extra.get('website', '')
    a['pro'] = extra.get('pro')
    a['staff'] = extra.get('staff')
    a['official'] = extra.get('official', '')

# ── 仲介特色（仲介自述，行銷資料夾 仲介特色_彙整.xlsx；狀態＝已確認 才上站）──
FEAT_PATH = SRC + r'\仲介特色_彙整.xlsx'
feats = {}
if os.path.exists(FEAT_PATH):
    wb = openpyxl.load_workbook(FEAT_PATH, read_only=True)
    ws = wb['特色']
    rows = list(ws.iter_rows(min_row=1, values_only=True))
    hdr = {v: i for i, v in enumerate(rows[0])}
    def _split(v):
        return [x.strip() for x in re.split(r'[,，、/]', str(v or '')) if x.strip()]
    for r in rows[1:]:
        if not r[hdr['許可證']] or str(r[hdr['狀態']] or '').strip() != '已確認':
            continue
        feats[str(r[hdr['許可證']]).zfill(4)] = {
            'nat': _split(r[hdr['主打國籍']]),
            'cat': _split(r[hdr['服務類別']]),
            'area': _split(r[hdr['服務區域']]),
            'langs': _split(r[hdr['語言客服']]),
            'text': str(r[hdr['特色說明(≤150字)']] or '').strip(),
            'partner': str(r[hdr['互惠連結']] or '').strip().upper() == 'Y',
            'partner_url': clean_url(r[hdr['對方連結網址']]),
            'updated': str(r[hdr['更新日']] or '').strip()[:10],
        }
    wb.close()
for a in tier1:
    a['feat'] = feats.get(a['no'])
print(f'特色資料 {len(feats)} 家')

tier1.sort(key=lambda x: (-(x['score'] or 0), x['no']))
cities = sorted({a['city'] for a in tier1 if a['city']})
print(f'第1級 {len(tier1)} 家，縣市 {len(cities)} 個')

# ── 官方評鑑等第（評鑑要點第六點）──────────────────────
# A：90 分以上／B：70 分以上未達 90／C：未達 70
def grade(score):
    if score is None:
        return None
    if score >= 90:
        return 'A'
    if score >= 70:
        return 'B'
    return 'C'

for a in tier1:
    a['grade'] = grade(a['score'])

def stats_of(subset):
    """回傳一組統計：家數、已評家數、平均、最高、A/B/C/未評家數。"""
    scored = [a for a in subset if a['score'] is not None]
    s = {
        'n': len(subset),
        'scored': len(scored),
        'avg': round(sum(a['score'] for a in scored) / len(scored), 1) if scored else None,
        'top': max((a['score'] for a in scored), default=None),
        'A': sum(1 for a in scored if a['grade'] == 'A'),
        'B': sum(1 for a in scored if a['grade'] == 'B'),
        'C': sum(1 for a in scored if a['grade'] == 'C'),
    }
    s['NA'] = s['n'] - s['scored']
    return s

NAT = stats_of(tier1)

# 鄰近縣市（給內部連結用）
NEAR = {
    '臺北市': ['新北市', '基隆市', '桃園市'], '新北市': ['臺北市', '基隆市', '桃園市', '宜蘭縣'],
    '基隆市': ['臺北市', '新北市'], '桃園市': ['新北市', '新竹縣', '新竹市', '臺北市'],
    '新竹縣': ['新竹市', '桃園市', '苗栗縣'], '新竹市': ['新竹縣', '桃園市', '苗栗縣'],
    '苗栗縣': ['新竹縣', '臺中市'], '臺中市': ['苗栗縣', '彰化縣', '南投縣'],
    '彰化縣': ['臺中市', '南投縣', '雲林縣'], '南投縣': ['臺中市', '彰化縣', '雲林縣'],
    '雲林縣': ['彰化縣', '嘉義縣', '嘉義市'], '嘉義縣': ['嘉義市', '雲林縣', '臺南市'],
    '嘉義市': ['嘉義縣', '雲林縣', '臺南市'], '臺南市': ['嘉義縣', '高雄市'],
    '高雄市': ['臺南市', '屏東縣'], '屏東縣': ['高雄市', '臺東縣'],
    '宜蘭縣': ['新北市', '花蓮縣'], '花蓮縣': ['宜蘭縣', '臺東縣'], '臺東縣': ['花蓮縣', '屏東縣'],
    '澎湖縣': ['高雄市', '臺南市'], '金門縣': ['高雄市'], '連江縣': ['基隆市'],
}

# ── 共用片段 ──────────────────────────────────────────
GTAG = """<script async src="https://www.googletagmanager.com/gtag/js?id=G-Z9PB2VHZMN"></script>
<script>
window.dataLayer=window.dataLayer||[];function gtag(){dataLayer.push(arguments);}
gtag('js',new Date());gtag('config','G-Z9PB2VHZMN');gtag('config','AW-18387420345');
document.addEventListener('click',function(e){
  var a=e.target.closest('a');if(!a)return;
  if(a.href&&a.href.indexOf('lin.ee')>-1){gtag('event','conversion',{'send_to':'AW-18387420345/MrKQCIS7g-YcELmJ579E'});gtag('event','line_click',{'page_path':location.pathname});}
  var ag=a.getAttribute('data-agency');
  if(a.href&&a.href.indexOf('tel:')===0){gtag('event','tel_click',{'agency':ag||'','page_path':location.pathname});}
  if(a.hasAttribute('data-ext')){gtag('event','website_click',{'agency':ag||'','page_path':location.pathname});}
},true);
</script>"""

HEAD = """<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;500;700&family=Noto+Serif+TC:wght@600;900&display=swap" rel="stylesheet">
<link rel="stylesheet" href="/agencies/assets/style.css">
<link rel="icon" href="data:image/svg+xml,<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100'><rect width='100' height='100' rx='18' fill='%23c5372c'/><text x='50' y='72' font-size='60' text-anchor='middle' fill='white' font-family='serif'>介</text></svg>">
"""

NAV = """<header class="site"><a href="/agencies/" class="brand"><span class="seal">介</span>移工仲介目錄</a>
<nav><a href="/agencies/">全部仲介</a><a href="/agencies/guide/how-to-choose/">怎麼挑仲介</a><a href="/agencies/guide/fees/">仲介費用</a><a href="/agencies/guide/evaluation/">評鑑總覽</a><a href="https://triplehai.com/translator/">翻譯小幫手</a></nav></header>"""

CTA = """<aside class="cta">
  <div class="cta-tag">雇主小提醒</div>
  <h3>聘了移工之後，溝通才是每天的功課</h3>
  <p>「翻譯小幫手」是 LINE 官方認證帳號：雇主與移工各用母語輸入、即時互譯，支援印尼／越南／泰／菲語，內建看護照顧用語詞庫。免下載、免安裝、不綁約。</p>
  <a class="cta-btn" href="https://lin.ee/vX3Iv8U" rel="noopener">加 LINE 免費試用</a>
  <a class="cta-link" href="https://triplehai.com/translator/">完整介紹 →</a>
</aside>"""

FOOT = f"""<footer>
  <p>資料來源：勞動部私立就業服務機構名冊、108–113 年跨國人力仲介評鑑公開資料（整理日 2026-08-12）。評鑑總分為勞動部歷年評鑑之公開成績，僅供參考，實際許可狀態請以 <a href="https://agent.wda.gov.tw" rel="noopener">勞動部查詢系統</a> 為準。</p>
  <p>本站為資訊整理與廣告平台，不從事就業服務業務、不涉入任何聘僱媒合。資料更正或合作洽詢：<a href="mailto:contact@triplehai.com">contact@triplehai.com</a></p>
  <p>© 艾鐸有限公司（統編 62222415）｜<a href="https://triplehai.com/translator/">翻譯小幫手</a></p>
</footer>"""

def esc(s):
    return html.escape(str(s or ''))

def score_badge(a):
    if a['score'] is None:
        return '<span class="badge badge-na">未有評鑑分數</span>'
    cls = {'A': 'hi', 'B': 'mid', 'C': 'lo'}[a['grade']]
    return f'<span class="badge badge-{cls}">{a["score"]}<small>分</small></span>'

def feat_block(a):
    f = a.get('feat')
    if not f:
        return ''
    def tags(label, items):
        return (f'<div class="frow"><dt>{label}</dt><dd>' + ''.join(f'<span class="tag">{esc(x)}</span>' for x in items) + '</dd></div>') if items else ''
    partner = '<span class="tag tag-partner">合作夥伴</span>' if f['partner'] else ''
    text = f'<p class="feat-text">{esc(f["text"])}</p>' if f['text'] else ''
    return f"""<section class="feat"><h2>仲介自述特色 {partner}</h2>{text}
<dl class="facts">{tags('主打國籍', f['nat'])}{tags('服務類別', f['cat'])}{tags('服務區域', f['area'])}{tags('語言客服', f['langs'])}</dl>
<p class="note">以上由仲介提供並經本站整理（{esc(f['updated'])}），非勞動部資料；本站不參與媒合，仍請雇主自行查證。</p></section>"""

def ld(obj):
    return f'<script type="application/ld+json">{json.dumps(obj, ensure_ascii=False)}</script>'

def crumbs(items):
    """items: [(name, url or None)]；非最後一層缺 url 會被 GSC 判「item 欄位未填」，直接略過該層"""
    items = [it for i, it in enumerate(items) if it[1] or i == len(items) - 1]
    return ld({"@context": "https://schema.org", "@type": "BreadcrumbList", "itemListElement": [
        {"@type": "ListItem", "position": i + 1, "name": n, **({"item": u} if u else {})}
        for i, (n, u) in enumerate(items)]})

def faq_block(qas):
    h = '<section class="faq"><h2>常見問題</h2>' + ''.join(
        f'<div class="qa"><div class="q">{q}</div><p>{a}</p></div>' for q, a in qas) + '</section>'
    s = ld({"@context": "https://schema.org", "@type": "FAQPage", "mainEntity": [
        {"@type": "Question", "name": re.sub('<[^>]+>', '', q),
         "acceptedAnswer": {"@type": "Answer", "text": re.sub('<[^>]+>', '', a)}} for q, a in qas]})
    return h + s

def dist_bars(s):
    total = max(s['n'], 1)
    def row(label, key, cls, note):
        n = s[key]
        return (f'<div class="drow"><span class="dl">{label}</span>'
                f'<span class="dbar"><i class="{cls}" style="width:{n / total * 100:.1f}%"></i></span>'
                f'<span class="dn">{n} 家</span></div>')
    return ('<div class="dist"><h2>評鑑等第分布</h2>'
            + row('<b>A 級</b>（90 分以上）', 'A', 'a', '')
            + row('<b>B 級</b>（70–89.9 分）', 'B', 'b', '')
            + row('<b>C 級</b>（未達 70 分）', 'C', 'c', '')
            + row('未有公開分數', 'NA', 'na', '')
            + '</div>')

# ── 個別仲介頁 ──────────────────────────────────────────
for a in tier1:
    d = os.path.join(ROOT, 'a', a['no'])
    os.makedirs(d, exist_ok=True)
    score_txt = f'評鑑總分 {a["score"]}（{a["year"]} 年度，{a["grade"]} 級）' if a['score'] else '尚無公開評鑑分數'
    def row(k, v):
        return f'<div class="frow"><dt>{k}</dt><dd>{v}</dd></div>' if v else ''
    tel_link = f'<a href="tel:{esc(re.sub(r"[^0-9+]","",a["tel"]))}" data-agency="{a["no"]}" class="tel">{esc(a["tel"])}</a>' if a['tel'] else ''
    web_link = f'<a href="{esc(a["website"])}" data-ext data-agency="{a["no"]}" rel="noopener nofollow">{esc(a["website"])}</a>' if a['website'] else ''
    official = f'<a href="{esc(a["official"])}" data-ext rel="noopener">勞動部官方登記資料</a>' if a['official'] else ''
    rows_html = (row('許可證號', a['no']) + row('所在地', f'{esc(a["city"])}{esc(a["district"])}') +
        row('地址', esc(a['addr'])) + row('電話', tel_link) + row('官方網站', web_link) +
        row('評鑑等第', f'{a["grade"]} 級（{a["score"]} 分）' if a['grade'] else '') +
        row('就業服務專業人員', f'{a["pro"]} 人' if a['pro'] else '') +
        row('從業人員', f'{a["staff"]} 人' if a['staff'] else '') +
        row('許可證效期至', esc(a['permit_end'])) +
        row('歷年受評次數', f'{a["times"]} 次' if a['times'] else '') + row('查核', official))
    biz = {"@context": "https://schema.org", "@type": "EmploymentAgency",
           "name": a['name'], "url": f"{BASE}/a/{a['no']}/",
           "identifier": a['no'], "areaServed": a['city'] or "臺灣"}
    if a['addr']:
        biz["address"] = {"@type": "PostalAddress", "addressCountry": "TW",
                          "addressRegion": a['city'], "addressLocality": a['district'],
                          "streetAddress": a['addr']}
    if a['tel']:
        biz["telephone"] = a['tel']
    if a['website']:
        biz["sameAs"] = a['website']
    with open(os.path.join(d, 'index.html'), 'w', encoding='utf-8') as f:
        f.write(f"""<!doctype html><html lang="zh-Hant"><head>{HEAD}
<title>{esc(a['name'])}｜{esc(a['city'])}移工仲介｜{score_txt} - 移工仲介目錄</title>
<meta name="description" content="{esc(a['name'])}（許可證 {a['no']}）：{esc(a['city'])}{esc(a['district'])}的合法外籍移工人力仲介，{score_txt}。{('主打' + '／'.join(a['feat']['nat']) + '；') if a.get('feat') and a['feat']['nat'] else ''}電話、地址、勞動部登記資料查詢。">
<link rel="canonical" href="{BASE}/a/{a['no']}/">
{ld(biz)}
{crumbs([('移工仲介目錄', f'{BASE}/'), (a['city'] or '全台', f'{BASE}/city/{a["city"]}/' if a['city'] else None), (a['name'], None)])}
{GTAG}</head><body>
{NAV}
<main class="detail">
<p class="crumb"><a href="/agencies/">目錄</a> / <a href="/agencies/city/{esc(a['city'])}/">{esc(a['city'])}</a></p>
<div class="detail-head">{score_badge(a)}<h1>{esc(a['name'])}</h1>
<p class="sub">{esc(a['city'])}{esc(a['district'])}・勞動部許可私立就業服務機構{'・' + str(a['year']) + ' 年度受評' if a['year'] else ''}</p></div>
<dl class="facts">{rows_html}</dl>
{feat_block(a)}
<p class="note">「{esc(a['grade'] or '－')}」是勞動部跨國人力仲介評鑑等第：A 級 90 分以上、B 級 70–89.9 分、C 級未達 70 分。
不清楚等第怎麼用？看 <a href="/agencies/guide/how-to-choose/">怎麼挑外勞仲介</a>；想先抓預算，看 <a href="/agencies/guide/fees/">仲介費用怎麼算</a>。</p>
{CTA}
<p class="note">評鑑總分為勞動部「跨國人力仲介評鑑」公開成績（歷史資料），非本站評價。本站不參與聘僱媒合。</p>
</main>{FOOT}</body></html>""")

# ── 縣市頁 ──────────────────────────────────────────
for c in cities:
    subset = [a for a in tier1 if a['city'] == c]
    s = stats_of(subset)
    d = os.path.join(ROOT, 'city', c)
    os.makedirs(d, exist_ok=True)

    items = '\n'.join(
        f'<a class="card" href="/agencies/a/{a["no"]}/">{score_badge(a)}<div><h2>{esc(a["name"])}</h2>'
        f'<p>{esc(a["district"])}・{esc(a["tel"])}</p></div></a>' for a in subset)

    top3 = [a for a in subset if a['score'] is not None][:3]
    top_html = ''
    if top3:
        lis = ''.join(
            f'<li><a href="/agencies/a/{a["no"]}/">{esc(a["name"])}</a>'
            f'<span class="meta">{a["score"]} 分・{a["grade"]} 級・{esc(a["district"])}</span></li>' for a in top3)
        top_html = f'<section class="toplist"><h2>{esc(c)}評鑑分數最高的 {len(top3)} 家</h2><ol>{lis}</ol></section>'

    dc = collections.Counter(a['district'] for a in subset if a['district'])
    dist_html = ''
    if dc:
        tags = ''.join(f'<span>{esc(k)}<b>{v}</b></span>' for k, v in dc.most_common(12))
        dist_html = f'<section class="nearby"><h2>行政區分布</h2><div class="dtags">{tags}</div></section>'

    near = [n for n in NEAR.get(c, []) if n in cities]
    near_html = ''
    if near:
        links = ''.join(
            f'<a href="/agencies/city/{esc(n)}/">{esc(n)}<b>{sum(1 for a in tier1 if a["city"] == n)}</b></a>'
            for n in near)
        near_html = f'<section class="nearby"><h2>鄰近縣市</h2><div class="dtags">{links}</div></section>'

    # 每個縣市數字都不同 → 導言不是樣板
    rank = sorted(cities, key=lambda x: -sum(1 for a in tier1 if a['city'] == x)).index(c) + 1
    pct = f'{s["scored"] / s["n"] * 100:.0f}' if s['n'] else '0'
    lede = (f'{esc(c)}共有 <b>{s["n"]}</b> 家曾受勞動部跨國人力仲介評鑑的合法移工仲介，'
            f'數量在全台 {len(cities)} 個縣市中排第 {rank}。其中 {s["scored"]} 家（{pct}%）有公開評鑑分數'
            + (f'，平均 {s["avg"]} 分、最高 {s["top"]} 分；A 級 {s["A"]} 家、B 級 {s["B"]} 家、C 級 {s["C"]} 家。'
               if s['scored'] else '。'))

    stat_html = (
        '<div class="statgrid">'
        f'<div class="statbox"><div class="k">收錄仲介</div><div class="v">{s["n"]}<small>家</small></div></div>'
        + (f'<div class="statbox"><div class="k">平均評鑑分數</div><div class="v">{s["avg"]}<small>分</small></div></div>'
           f'<div class="statbox"><div class="k">最高分</div><div class="v">{s["top"]}<small>分</small></div></div>'
           if s['scored'] else '')
        + f'<div class="statbox"><div class="k">A 級（90 分以上）</div><div class="v">{s["A"]}<small>家</small></div></div>'
        + '</div>')

    qas = [
        (f'{esc(c)}有幾家合法的移工仲介？',
         f'本目錄收錄 {s["n"]} 家——這是「曾受勞動部跨國人力仲介評鑑」的名單，也就是實際有在經營外籍移工業務的私立就業服務機構。'
         f'全台登記的私立就業服務機構有兩千多家，但多數只做本國人力仲介。'),
        (f'{esc(c)}的仲介評鑑分數落在哪裡？',
         (f'{s["scored"]} 家有公開分數，平均 {s["avg"]} 分。A 級（90 分以上）{s["A"]} 家、B 級（70–89.9 分）{s["B"]} 家、'
          f'C 級（未達 70 分）{s["C"]} 家，另有 {s["NA"]} 家未有公開分數。'
          if s['scored'] else '目前這個縣市的仲介尚無公開評鑑分數，建議直接以勞動部查詢系統核對許可狀態。')),
        ('沒有分數的仲介就是不好嗎？',
         '不一定。評鑑要點規定，最近兩次評鑑都是 A 級、且期間未因違反就業服務法受處分的機構，可以申請當年度免評；'
         '新設立或當年度未受評的機構也不會有分數。看到空白時，直接到勞動部查詢系統核對許可狀態比較準。'),
        ('這份名單有收費排序嗎？',
         '沒有。排序就是評鑑分數由高到低。本站由「翻譯小幫手」團隊維護，我們做的是雇主與移工的即時翻譯服務，不是仲介，也不參與聘僱媒合。'),
    ]

    itemlist = ld({"@context": "https://schema.org", "@type": "ItemList",
                   "name": f"{c}移工仲介名單", "numberOfItems": s['n'],
                   "itemListElement": [
                       {"@type": "ListItem", "position": i + 1, "url": f"{BASE}/a/{a['no']}/", "name": a['name']}
                       for i, a in enumerate(subset[:50])]})

    with open(os.path.join(d, 'index.html'), 'w', encoding='utf-8') as f:
        f.write(f"""<!doctype html><html lang="zh-Hant"><head>{HEAD}
<title>{esc(c)}移工仲介名單｜{s['n']} 家勞動部評鑑合法仲介與評鑑分數 - 移工仲介目錄</title>
<meta name="description" content="{esc(c)}共 {s['n']} 家曾受勞動部跨國人力仲介評鑑的合法移工仲介{'，平均評鑑 ' + str(s['avg']) + ' 分、A 級 ' + str(s['A']) + ' 家' if s['scored'] else ''}。依評鑑總分排序，含電話、地址、行政區分布與官方登記資料。">
<link rel="canonical" href="{BASE}/city/{esc(c)}/">
{itemlist}
{crumbs([('移工仲介目錄', f'{BASE}/'), (c, None)])}
{GTAG}</head><body>
{NAV}
<main><p class="crumb"><a href="/agencies/">目錄</a> / {esc(c)}</p>
<h1 class="page-t">{esc(c)}的移工仲介<span class="count">{s['n']} 家</span></h1>
<p class="lede">{lede}</p>
{stat_html}
{dist_bars(s)}
{top_html}
<h2 class="page-t" style="font-size:1.3rem;margin-top:34px">全部 {s['n']} 家（依評鑑分數排序）</h2>
<div class="cards">{items}</div>
{dist_html}
{near_html}
{CTA}
{faq_block(qas)}
<p class="note">評鑑等第依勞動部「私立就業服務機構從事跨國人力仲介服務品質評鑑要點」第六點：A 級 90 分以上、B 級 70 分以上未達 90 分、C 級未達 70 分。</p>
</main>{FOOT}</body></html>""")

# ── 指南文章（第 1 層：拿來排名與換外部連結的頁）────────────
os.makedirs(os.path.join(ROOT, 'guide'), exist_ok=True)

GUIDE_META = [
    ('evaluation', '2026 全台移工仲介評鑑總覽：1,503 家分數分布與等第怎麼看',
     f'把勞動部歷年跨國人力仲介評鑑的公開成績整理成一張表：全台 {NAT["n"]} 家移工仲介裡，A 級幾家、平均幾分、哪個縣市分數最高。'),
    ('how-to-choose', '怎麼挑外勞仲介？看懂評鑑等第，加 5 個自己查得到的查證步驟',
     '評鑑 A、B、C 級差在哪？沒有分數代表什麼？本篇用勞動部公開資料，整理出雇主自己就能做完的五個查證步驟。'),
    ('fees', '外勞仲介費用怎麼算？法定收費上限、雇主與移工各付什麼、以及「買工費」為什麼是違法的',
     '依「私立就業服務機構收費項目及金額標準」逐條拆解：雇主付的登記費、介紹費、服務費上限，移工每月服務費 1,800／1,700／1,500 元的三年級距，以及超收怎麼檢舉。'),
]
GUIDE_TITLE = {s: t for s, t, _ in GUIDE_META}

def guide_page(slug, title, desc, kicker, body_html, qas, sources, updated=TODAY):
    others = ''.join(
        f'<a class="gcard" href="/agencies/guide/{s}/"><b>{t.split("：")[0].split("？")[0]}</b><span>{d}</span></a>'
        for s, t, d in GUIDE_META if s != slug)
    art = ld({"@context": "https://schema.org", "@type": "Article", "headline": title,
              "description": desc, "datePublished": "2026-08-31", "dateModified": updated,
              "inLanguage": "zh-TW", "mainEntityOfPage": {"@type": "WebPage", "@id": f"{BASE}/guide/{slug}/"},
              "author": {"@type": "Organization", "name": "艾鐸有限公司"},
              "publisher": {"@type": "Organization", "name": "移工仲介目錄"}})
    d = os.path.join(ROOT, 'guide', slug)
    os.makedirs(d, exist_ok=True)
    with open(os.path.join(d, 'index.html'), 'w', encoding='utf-8') as f:
        f.write(f"""<!doctype html><html lang="zh-Hant"><head>{HEAD}
<title>{esc(title)} - 移工仲介目錄</title>
<meta name="description" content="{esc(desc)}">
<link rel="canonical" href="{BASE}/guide/{slug}/">
<meta property="og:title" content="{esc(title)}"><meta property="og:description" content="{esc(desc)}">
<meta property="og:type" content="article"><meta property="og:url" content="{BASE}/guide/{slug}/">
{art}
{crumbs([('移工仲介目錄', f'{BASE}/'), ('指南', None), (title, None)])}
{GTAG}</head><body>
{NAV}
<main class="guide">
<p class="crumb"><a href="/agencies/">目錄</a> / 指南</p>
<span class="kicker">{kicker}</span>
<h1>{esc(title)}</h1>
<p class="stamp">更新日期：{updated}｜資料整理自勞動部公開資訊，法規如有修正以主管機關公告為準</p>
{body_html}
{CTA}
{faq_block(qas)}
<h2>其他指南</h2>
<div class="guidecards">{others}</div>
<div class="srcs"><b>資料來源</b><ul>{''.join(f'<li>{s}</li>' for s in sources)}</ul></div>
</main>{FOOT}</body></html>""")

# —— 指南 1：評鑑總覽（資料型內容）——————————————
city_rows = []
for c in cities:
    sub = [a for a in tier1 if a['city'] == c]
    st = stats_of(sub)
    city_rows.append((c, st))
city_rows.sort(key=lambda x: -x[1]['n'])
tbl_count = ''.join(
    f'<tr><td><a href="/agencies/city/{esc(c)}/">{esc(c)}</a></td><td>{st["n"]}</td>'
    f'<td>{st["avg"] if st["avg"] is not None else "—"}</td><td>{st["A"]}</td><td>{st["B"]}</td>'
    f'<td>{st["C"]}</td><td>{st["NA"]}</td></tr>' for c, st in city_rows)

ranked = sorted([r for r in city_rows if r[1]['scored'] >= 5], key=lambda x: -x[1]['avg'])
tbl_avg = ''.join(
    f'<tr><td>{i + 1}</td><td><a href="/agencies/city/{esc(c)}/">{esc(c)}</a></td>'
    f'<td>{st["avg"]}</td><td>{st["scored"]} / {st["n"]}</td></tr>'
    for i, (c, st) in enumerate(ranked[:10]))

top10 = [a for a in tier1 if a['score'] is not None][:10]
tbl_top = ''.join(
    f'<tr><td>{i + 1}</td><td><a href="/agencies/a/{a["no"]}/">{esc(a["name"])}</a></td>'
    f'<td>{a["score"]}</td><td>{esc(a["city"])}</td><td>{a["year"] or "—"}</td></tr>'
    for i, a in enumerate(top10))

years = collections.Counter(a['year'] for a in tier1 if a['year'])
yr_txt = '、'.join(f'{y} 年度 {n} 家' for y, n in sorted(years.items(), reverse=True)[:5])

guide_page(
    'evaluation', GUIDE_META[0][1], GUIDE_META[0][2], '資 料 報 告',
    f"""
<p>台灣登記在案的私立就業服務機構有兩千多家，但真正在做外籍移工業務、且進入過勞動部「跨國人力仲介服務品質評鑑」的，是本目錄收錄的 <b>{NAT['n']:,}</b> 家。這篇把散在官方系統裡的成績整理成可以一眼看完的幾張表。</p>

<div class="callout">
<b>先看結論，而且結論可能跟你想的不一樣：</b>{NAT['n']:,} 家之中，{NAT['scored']:,} 家有公開分數，平均高達 <b>{NAT['avg']} 分</b>；
A 級 <b>{NAT['A']} 家</b>（佔已評家數 {NAT['A'] / max(NAT['scored'], 1) * 100:.0f}%）、B 級 {NAT['B']} 家、
C 級只有 <b>{NAT['C']} 家</b>（{NAT['C'] / max(NAT['scored'], 1) * 100:.1f}%），另有 {NAT['NA']} 家沒有公開分數。
換句話說，<b>「是 A 級」幾乎沒有鑑別度——四分之三的受評機構都是 A 級</b>。真正該注意的是那 {NAT['C']} 家 C 級，
以及 {NAT['NA']} 家沒有分數、需要另外查證的機構。
</div>

<h2>A、B、C 級到底怎麼分？</h2>
<p>依勞動部〈私立就業服務機構從事跨國人力仲介服務品質評鑑要點〉第六點，等第完全由分數決定：</p>
<div class="tbl-wrap"><table class="tbl">
<tr><th>等第</th><th>分數區間</th><th>本目錄家數</th><th>佔已評家數</th></tr>
<tr><td>A 級</td><td>90 分以上</td><td>{NAT['A']} 家</td><td>{NAT['A'] / max(NAT['scored'], 1) * 100:.1f}%</td></tr>
<tr><td>B 級</td><td>70 分以上、未達 90 分</td><td>{NAT['B']} 家</td><td>{NAT['B'] / max(NAT['scored'], 1) * 100:.1f}%</td></tr>
<tr><td>C 級</td><td>未達 70 分</td><td>{NAT['C']} 家</td><td>{NAT['C'] / max(NAT['scored'], 1) * 100:.1f}%</td></tr>
</table></div>
<p>評鑑每年辦理一次，評鑑期間為當年度之次一年度 1 月 1 日至 9 月 15 日，成績於次一年度 10 月 31 日公告。本目錄的分數是各家<strong>最近一次</strong>受評成績，年度分布為：{yr_txt}。</p>

<h2>為什麼有些仲介沒有分數？</h2>
<p>空白不等於扣分。評鑑要點第四點列了兩種當年度可以不納入評鑑的情形：</p>
<ul>
<li>經「服務品質優良選拔表揚計畫」得獎，並於得獎次年 2 月底前提出申請者。</li>
<li><strong>最近二次公告的評鑑成績都是 A 級</strong>，且當年度及次一年度未因違反就業服務法受處分者。</li>
</ul>
<p>換句話說，長期維持 A 級的績優機構反而可能在名單上顯示為空白。新設立、或當年度未受評的機構同樣沒有分數。看到空白時，正確的動作是到<a href="https://agent.wda.gov.tw" rel="noopener">勞動部私立就業服務機構查詢系統</a>核對許可狀態與歷年成績，而不是直接排除。</p>

<h2>各縣市仲介家數與等第分布</h2>
<p>依收錄家數排序。點縣市名可以看該縣市的完整名單與分數。</p>
<div class="tbl-wrap"><table class="tbl">
<tr><th>縣市</th><th>家數</th><th>平均分</th><th>A 級</th><th>B 級</th><th>C 級</th><th>未評</th></tr>
{tbl_count}
</table></div>

<h2>平均分數最高的縣市（已評家數 5 家以上）</h2>
<p>家數太少的縣市平均值容易被單一機構拉動，因此只列已評家數達 5 家的縣市。</p>
<div class="tbl-wrap"><table class="tbl">
<tr><th>#</th><th>縣市</th><th>平均分</th><th>已評／收錄</th></tr>
{tbl_avg}
</table></div>

<h2>全台評鑑分數最高的 10 家</h2>
<div class="tbl-wrap"><table class="tbl">
<tr><th>#</th><th>機構名稱</th><th>分數</th><th>縣市</th><th>受評年度</th></tr>
{tbl_top}
</table></div>
<p class="note">同分者依許可證號排序。分數為勞動部公開之歷年評鑑成績，非本站評價。</p>

<h2>這份資料怎麼用（與不該怎麼用）</h2>
<p>評鑑衡量的是機構的服務品質管理、違規紀錄與顧客服務，<strong>不是價格，也不是特定案件的服務品質</strong>。而且從上面的分布可以看到，等第本身的鑑別度有限——受評機構有四分之三是 A 級。合理的用法是：</p>
<ul>
<li><strong>把等第當作排除工具，而不是選擇工具。</strong>C 級只有 {NAT['C']} 家，看到就要問清楚；但「A 級」不足以構成挑選理由，因為多數同業也是 A 級。</li>
<li><strong>看分數本身，不只看等第。</strong>同樣是 A 級，90.1 分和 99 分是不同的東西；本目錄每一頁都列出實際分數。</li>
<li><strong>分數空白的先查證，別直接刪掉</strong>，可能是連兩次 A 級的免評機構。全台有 {NAT['NA']} 家落在這一類。</li>
<li><strong>真正的差異在等第之外</strong>：實際服務你的是那位業務與翻譯人員。簽約前要問清楚移工到職後由誰負責、多久訪視一次、半夜出事打哪支電話。</li>
</ul>
<p>接下來可以看 <a href="/agencies/guide/how-to-choose/">怎麼挑外勞仲介的五個查證步驟</a>，以及 <a href="/agencies/guide/fees/">仲介費用的法定上限</a>。</p>
""",
    [('這份評鑑資料是誰做的？',
      '評鑑由勞動部勞動力發展署辦理，成績為公開資訊。本目錄只做整理與呈現，不加上任何自訂評分。'),
     ('資料多久更新一次？',
      '評鑑每年辦理一次、次一年度 10 月 31 日公告成績。本目錄整理日為 2026-08-12，收錄各家最近一次的公開成績。'),
     ('A 級仲介一定比較貴嗎？',
      '沒有必然關係。仲介收費有法定上限（見仲介費用一篇），評鑑衡量的是服務品質管理與違規紀錄，跟收費高低是兩件事。'),
     ('可以幫我推薦一家仲介嗎？',
      '不行，也不會。本站是資訊整理與廣告平台，不從事就業服務業務、不涉入任何聘僱媒合，排序就是評鑑分數，沒有付費排名。')],
    ['<a href="https://laws.mol.gov.tw/FLAW/FLAWDAT0202.aspx?id=FL044060" rel="noopener">勞動部｜私立就業服務機構從事跨國人力仲介服務品質評鑑要點</a>（等第與免評條件）',
     '<a href="https://agent.wda.gov.tw" rel="noopener">勞動部勞動力發展署｜私立就業服務機構查詢系統</a>',
     '勞動部 108–113 年跨國人力仲介評鑑公開成績（本目錄整理日 2026-08-12）'])

# —— 指南 2：怎麼挑 ——————————————
guide_page(
    'how-to-choose', GUIDE_META[1][1], GUIDE_META[1][2], '雇 主 指 南',
    f"""
<p>搜尋「外勞仲介推薦」會看到一整頁文章，但絕大多數是仲介自己寫的、結論都是推薦自家。這篇不推薦任何一家，只講你自己就能查得到的東西。</p>

<div class="callout">
<b>一句話版本：</b>評鑑等第只能用來「排除」，不能用來「選擇」——全台受評的 {NAT['scored']} 家裡，
A 級就佔了 {NAT['A']} 家（{NAT['A'] / max(NAT['scored'], 1) * 100:.0f}%），C 級只有 {NAT['C']} 家。
所以看到「我們是 A 級」不代表什麼，下面五個步驟才是真正拉開差距的地方。
</div>

<h2>第一步：確認它真的能做移工業務</h2>
<p>「私立就業服務機構」是一個大類，裡面多數只做本國人力仲介。要辦外籍看護、廠工，機構必須具備跨國人力仲介的許可。最快的查法是到<a href="https://agent.wda.gov.tw" rel="noopener">勞動部私立就業服務機構查詢系統</a>用公司名稱或許可證號查，看許可項目與<strong>許可證有效期限</strong>。本目錄每一頁都有列許可證號與效期，可以直接對照。</p>

<h2>第二步：看的是分數，不是等第</h2>
<p>等第由分數決定：A 級 90 分以上、B 級 70–89.9 分、C 級未達 70 分。但實際分布是 A 級 {NAT['A']} 家、B 級 {NAT['B']} 家、C 級僅 {NAT['C']} 家——<strong>等第太集中，鑑別度很低</strong>。比較有用的做法是直接看分數：同樣掛 A 級，90.1 分和 99 分差很多，本目錄每一頁都列出實際分數。</p>
<p>分數空白有兩種相反的可能——一種是新設立或當年度未受評，另一種是<strong>最近兩次都拿 A 級、期間未受處分而申請免評</strong>。全台有 {NAT['NA']} 家沒有公開分數，看到空白要去查，不要直接跳過。詳細分布見<a href="/agencies/guide/evaluation/">評鑑總覽</a>。</p>

<h2>第三步：問清楚「到職之後」誰負責</h2>
<p>簽約前多數人問的是引進要多久、費用多少，但真正決定體驗的是到職之後。建議直接問四題，並要求寫進契約：</p>
<ul>
<li>移工到職後由誰負責？多久訪視一次？</li>
<li>半夜出狀況打哪支電話？是不是 24 小時？</li>
<li>翻譯人員會幾種語言、是不是母語人士？</li>
<li>如果三個月內雙方合不來要換人，程序與費用怎麼算？</li>
</ul>

<h2>第四步：核對收費，任何「額外費用」都要問出名目</h2>
<p>仲介收費有法定上限，不是自由喊價。對雇主：登記費與介紹費合計原則上不得超過第一個月薪資，服務費每一員工每年不得超過 2,000 元。對移工：服務費第一年每月最高 1,800 元、第二年 1,700 元、第三年起 1,500 元，而且<strong>不得預先收取</strong>。看到「買工費」「保證金」這類名目，先要求對方寫出法定依據。完整拆解見<a href="/agencies/guide/fees/">仲介費用怎麼算</a>。</p>

<h2>第五步：比較三家，而且要比同一份清單</h2>
<p>拿同一張問題清單去問三家（建議挑不同等第各一家），把回答寫下來對照。價格差異通常不大（有上限），差別會出現在服務內容、訪視頻率、換人程序這些地方——這些才是你未來三年每天要面對的東西。</p>
<p>要開始比較，可以從<a href="/agencies/">全台目錄</a>用縣市與分數篩選，或直接看你所在縣市的名單。</p>

<h2>一個大多數人會忽略的準備</h2>
<p>仲介只負責把人帶進來，之後每天的溝通是你自己的事。移工到職第一週的資訊量最大——用藥時間、飲食禁忌、作息、家裡的規矩——而這時候雙方語言完全不通。這也是本站由「翻譯小幫手」團隊維護的原因：我們處理的正是這一段。</p>
""",
    [('評鑑 C 級的仲介一定不能用嗎？',
      '評鑑是機構層級的服務品質評量，C 級代表當次受評分數未達 70 分。是否採用仍由雇主自行判斷，但建議把它列為需要額外查證的訊號，並與 A、B 級機構一併比較後再決定。'),
     ('沒有評鑑分數的仲介可以用嗎？',
      '可以，但要先查證。分數空白可能是新設立、當年度未受評，也可能是最近兩次都拿 A 級而申請免評。查勞動部私立就業服務機構查詢系統即可分辨。'),
     ('仲介可以保證多久引進嗎？',
      '沒有人能保證。時程取決於來源國供給、招募許可審查與簽證流程；2026 年幫傭新制上路後申請量增加，時程更難預估。任何把時程說死的承諾都要求寫進契約。'),
     ('可以自己申請不透過仲介嗎？',
      '可以。勞動部設有「直接聘僱聯合服務中心」提供自辦管道，省下仲介服務費，但文件、選工、後續管理都要自己處理，適合有時間與經驗的雇主。')],
    ['<a href="https://laws.mol.gov.tw/FLAW/FLAWDAT0202.aspx?id=FL044060" rel="noopener">勞動部｜跨國人力仲介服務品質評鑑要點</a>',
     '<a href="https://law.moj.gov.tw/LawClass/LawAll.aspx?pcode=N0090028" rel="noopener">私立就業服務機構收費項目及金額標準</a>',
     '<a href="https://agent.wda.gov.tw" rel="noopener">勞動部｜私立就業服務機構查詢系統</a>',
     '<a href="https://dhsc.wda.gov.tw/" rel="noopener">勞動部｜直接聘僱聯合服務中心</a>'])

# —— 指南 3：費用 ——————————————
guide_page(
    'fees', GUIDE_META[2][1], GUIDE_META[2][2], '費 用 拆 解',
    """
<p>仲介費不是自由訂價。〈私立就業服務機構收費項目及金額標準〉是就業服務法授權訂定的法規命令，把每一種費用的上限都寫死了。這篇按「誰付、付什麼、上限多少」逐項拆開。</p>

<div class="callout">
<b>最容易被忽略的一條：</b>對移工收取的服務費<b>不得預先收取</b>（收費標準第 6 條但書）。
一次性先收走三年份服務費的做法，不符合這條規定。
</div>

<h2>一、雇主要付的費用（收費標準第 3 條）</h2>
<div class="tbl-wrap"><table class="tbl">
<tr><th>項目</th><th>法定上限</th><th>說明</th></tr>
<tr><td>登記費 ＋ 介紹費</td><td>合計每一員工不得超過其<b>第一個月薪資</b></td><td>若該員工第一個月薪資超過平均薪資，上限放寬為四個月薪資</td></tr>
<tr><td>服務費</td><td>每一員工<b>每年不得超過 2,000 元</b></td><td>這是對「雇主」收的服務費，與對移工收的每月服務費是兩回事</td></tr>
</table></div>
<p>除了仲介費，雇主另有非仲介的固定支出：移工薪資、雇主應負擔的健保費，以及就業安定費（家庭看護工與家庭幫傭的級距不同，幫傭依點數分 2,000 或 5,000 元／月）。體檢、機票、居留證等一次性費用依實際發生金額計算。</p>

<h2>二、移工要付的費用（收費標準第 6 條）</h2>
<p>家庭看護工、家庭幫傭、海洋漁撈與製造業等（就業服務法第 46 條第 1 項第 8 至 10 款）的移工，服務費上限按在臺累計年資遞減：</p>
<div class="tbl-wrap"><table class="tbl">
<tr><th>在臺累計期間</th><th>每月服務費上限</th></tr>
<tr><td>第一年</td><td>1,800 元</td></tr>
<tr><td>第二年</td><td>1,700 元</td></tr>
<tr><td>第三年起</td><td>1,500 元</td></tr>
<tr><td>曾在臺工作滿二年、再次入國者</td><td>1,500 元</td></tr>
</table></div>
<p>白領外國人（第 46 條第 1 項第 1 至 7 款及第 11 款）另有規定：登記費與介紹費合計不得超過第一個月薪資、服務費每年不得超過 2,000 元（收費標準第 5 條）。</p>

<div class="callout">
非營利的就業服務機構，上述所有項目<b>以前述上限的 80% 為上限</b>（收費標準第 7 條）。
</div>

<h2>三、常見的超收名目</h2>
<p>下面這些名目不在收費標準的項目裡。遇到時可以直接要求對方指出法定依據：</p>
<ul>
<li><strong>買工費／人頭費</strong>——最常見的境外超收，通常發生在來源國端，但台灣仲介協同收取同樣有問題。</li>
<li><strong>保證金／押金</strong>——以「怕跑掉」為由收取。</li>
<li><strong>預收數年份服務費</strong>——與「不得預先收取」牴觸。</li>
<li><strong>行政處理費、文件費等自創名目</strong>——收費標準採列舉，沒列的項目就是沒有。</li>
</ul>

<h2>四、覺得被超收怎麼辦</h2>
<ul>
<li>先索取<strong>逐項列明的收費明細與收據</strong>，並保留匯款紀錄、LINE 或簡訊對話。</li>
<li>撥勞動部 <b>1955</b> 專線（24 小時、多語）諮詢或申訴；也可向公司所在地的地方勞工主管機關檢舉。</li>
<li>就業服務法對違法收費訂有罰鍰，情節重大者主管機關得廢止其設立許可。</li>
</ul>

<h2>五、抓預算的順序</h2>
<p>建議把費用分成三堆分開估，比較不會被總價數字嚇到或誤導：</p>
<ol>
<li><strong>一次性</strong>：登記費＋介紹費（上限＝第一個月薪資）、體檢、機票、簽證與居留規費。</li>
<li><strong>每月固定</strong>：薪資、雇主負擔健保費、就業安定費。</li>
<li><strong>每年</strong>：對雇主的服務費（上限 2,000 元／人／年）。</li>
</ol>
<p>比價時要比同一堆，別把「一次性」跟「每月」混在一起談。挑仲介的完整步驟見<a href="/agencies/guide/how-to-choose/">怎麼挑外勞仲介</a>；想先看誰的評鑑分數高，見<a href="/agencies/guide/evaluation/">評鑑總覽</a>。</p>
""",
    [('仲介費有法定上限嗎？',
      '有。〈私立就業服務機構收費項目及金額標準〉規定：對雇主的登記費與介紹費合計不得超過第一個月薪資、服務費每人每年不得超過 2,000 元；對家庭看護工等移工的服務費，第一年每月不得超過 1,800 元、第二年 1,700 元、第三年起 1,500 元。'),
     ('仲介可以一次先收三年服務費嗎？',
      '不可以。收費標準第 6 條明定對移工的服務費不得預先收取，應按月收取。'),
     ('「買工費」是合法的嗎？',
      '收費標準採列舉方式規定收費項目，買工費、保證金等名目不在其中。遇到時可要求對方指出法定依據，並可撥勞動部 1955 專線諮詢或申訴。'),
     ('非營利機構的收費比較低嗎？',
      '依收費標準第 7 條，非營利的就業服務機構各項收費以一般上限的 80% 為上限。')],
    ['<a href="https://law.moj.gov.tw/LawClass/LawAll.aspx?pcode=N0090028" rel="noopener">私立就業服務機構收費項目及金額標準</a>（第 3、5、6、7 條）',
     '<a href="https://law.moj.gov.tw/LawClass/LawAll.aspx?pcode=N0090001" rel="noopener">就業服務法</a>',
     '勞動部 1955 外籍勞工諮詢申訴專線'])

# ── data.json（首頁篩選用；只含公開欄位）───────────────
data = []
for a in tier1:
    d = {k: a[k] for k in ('no', 'name', 'city', 'district', 'tel', 'score', 'year')}
    if a.get('feat'):
        d['nat'] = a['feat']['nat']; d['cat'] = a['feat']['cat']; d['p'] = 1 if a['feat']['partner'] else 0
    data.append(d)
with open(os.path.join(ROOT, 'data.json'), 'w', encoding='utf-8') as f:
    json.dump(data, f, ensure_ascii=False, separators=(',', ':'))

# ── 首頁 ──────────────────────────────────────────
city_links = ''.join(f'<a href="/agencies/city/{esc(c)}/">{esc(c)}<b>{sum(1 for a in tier1 if a["city"]==c)}</b></a>' for c in cities)
guide_cards = ''.join(
    f'<a class="gcard" href="/agencies/guide/{s}/"><b>{t.split("：")[0].split("？")[0]}</b><span>{d}</span></a>'
    for s, t, d in GUIDE_META)
with open(os.path.join(ROOT, 'index.html'), 'w', encoding='utf-8') as f:
    f.write(f"""<!doctype html><html lang="zh-Hant"><head>{HEAD}
<title>移工仲介目錄｜全台 {len(tier1)} 家勞動部評鑑合法外勞仲介查詢</title>
<meta name="description" content="收錄全台 {len(tier1)} 家曾受勞動部跨國人力仲介評鑑的合法移工仲介：評鑑等第 A/B/C、縣市篩選、電話與官方登記資料，幫雇主快速找到可信賴的外籍看護與外勞仲介。">
<link rel="canonical" href="{BASE}/">
{crumbs([('移工仲介目錄', None)])}
{GTAG}</head><body>
{NAV}
<main>
<section class="hero"><h1>找移工仲介，先看勞動部評鑑</h1>
<p class="lede">全台 <b>{len(tier1)}</b> 家曾受勞動部「跨國人力仲介評鑑」的合法仲介，評鑑等第、所在地、電話一次查。其中 A 級 <b>{NAT['A']}</b> 家、平均 {NAT['avg']} 分。資料整理自勞動部公開名冊。</p></section>
<section class="filters" id="filters">
  <input id="q" type="search" placeholder="搜尋仲介名稱…" aria-label="搜尋仲介名稱">
  <select id="city" aria-label="縣市"><option value="">全部縣市</option>{''.join(f'<option>{esc(c)}</option>' for c in cities)}</select>
  <select id="band" aria-label="評鑑分數"><option value="">全部分數</option><option value="90">A 級（90 分以上）</option><option value="80">80–89.9 分</option><option value="70">70–79.9 分</option></select>
  {'<select id="nat" aria-label="主打國籍"><option value="">主打國籍</option><option>印尼</option><option>越南</option><option>泰國</option><option>菲律賓</option></select>' if feats else ''}
  <span id="stat" class="stat"></span>
</section>
<div class="cards" id="list"></div>
<button id="more" class="more" hidden>顯示更多</button>
<section class="cityindex"><h2>先看懂再選</h2><div class="guidecards">{guide_cards}</div></section>
<section class="cityindex"><h2>依縣市瀏覽</h2><div class="citylinks">{city_links}</div></section>
{CTA}
<section class="about"><h2>關於這份目錄</h2>
<p>台灣有兩千多家私立就業服務機構，但真正經營外籍移工業務、且接受過勞動部跨國人力仲介評鑑的，是這裡收錄的 {len(tier1)} 家。我們把分散在官方系統的名冊與歷年評鑑成績整理成可搜尋的目錄，幫要申請外籍看護、廠工的雇主省下逐家查證的時間。</p>
<p>本站由「<a href="https://triplehai.com/translator/">翻譯小幫手</a>」團隊維護——我們做的是雇主與移工之間的即時翻譯服務，不是仲介，也不參與任何聘僱媒合，所以這份名單沒有誰付費誰排前面的問題，排序就是評鑑分數。</p></section>
</main>{FOOT}
<script src="/agencies/assets/app.js"></script></body></html>""")

# ── sitemap：索引檔 ＋ core ＋ 分批的仲介頁 ────────────────
def write_urlset(path, urls, changefreq='monthly', priority=None):
    with open(os.path.join(ROOT, path), 'w', encoding='utf-8') as f:
        f.write('<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n')
        for u in urls:
            p = f'<priority>{priority}</priority>' if priority else ''
            f.write(f'<url><loc>{html.escape(u)}</loc><lastmod>{TODAY}</lastmod><changefreq>{changefreq}</changefreq>{p}</url>\n')
        f.write('</urlset>\n')

core_urls = ([f'{BASE}/'] + [f'{BASE}/guide/{s}/' for s, _, _ in GUIDE_META]
             + [f'{BASE}/city/{c}/' for c in cities])
write_urlset('sitemap-core.xml', core_urls, 'weekly', '0.9')

agency_urls = [f'{BASE}/a/{a["no"]}/' for a in tier1]
chunks = [agency_urls[i:i + CHUNK] for i in range(0, len(agency_urls), CHUNK)]
for i, ch in enumerate(chunks, 1):
    write_urlset(f'sitemap-agency-{i}.xml', ch, 'monthly', '0.5')

with open(os.path.join(ROOT, 'sitemap.xml'), 'w', encoding='utf-8') as f:
    f.write('<?xml version="1.0" encoding="UTF-8"?>\n<sitemapindex xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n')
    f.write(f'<sitemap><loc>{BASE}/sitemap-core.xml</loc><lastmod>{TODAY}</lastmod></sitemap>\n')
    for i in range(1, len(chunks) + 1):
        f.write(f'<sitemap><loc>{BASE}/sitemap-agency-{i}.xml</loc><lastmod>{TODAY}</lastmod></sitemap>\n')
    f.write('</sitemapindex>\n')

with open(os.path.join(ROOT, 'robots.txt'), 'w', encoding='utf-8') as f:
    f.write(f'User-agent: *\nAllow: /\n\nSitemap: {BASE}/sitemap.xml\n')

print(f'完成：{len(tier1)} 家仲介頁、{len(cities)} 縣市頁、{len(GUIDE_META)} 篇指南')
print(f'sitemap：core {len(core_urls)} 條 + 仲介 {len(chunks)} 檔（共 {len(agency_urls)} 條）')
print(f'全台統計：A {NAT["A"]}／B {NAT["B"]}／C {NAT["C"]}／未評 {NAT["NA"]}，平均 {NAT["avg"]} 分')
