# -*- coding: utf-8 -*-
"""移工仲介目錄靜態站產生器。
資料來源（不入 repo）：行銷資料夾的電話名單（第1級）× 寄送母檔完整名單（官網/人員數）。
輸出：index.html、a/{許可證}/、city/{縣市}/、data.json、sitemap.xml。
用法：python tools/build.py
"""
import json, re, os, html, datetime
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = r'C:\Users\User\OneDrive\triplehai\翻譯小幫手_行銷'
BASE = 'https://triplehai.com/agencies'
TODAY = datetime.date.today().isoformat()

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
    url = str(r[hdr['公司網址']] or '').strip()
    if url and not url.lower().startswith('http'):
        url = 'http://' + url
    full[str(r[hdr['許可證']]).zfill(4)] = {
        'website': url,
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

tier1.sort(key=lambda x: (-(x['score'] or 0), x['no']))
cities = sorted({a['city'] for a in tier1 if a['city']})
print(f'第1級 {len(tier1)} 家，縣市 {len(cities)} 個')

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

CTA = """<aside class="cta">
  <div class="cta-tag">雇主小提醒</div>
  <h3>聘了移工之後，溝通才是每天的功課</h3>
  <p>「翻譯小幫手」是 LINE 官方認證帳號：雇主與移工各用母語輸入、即時互譯，支援印尼／越南／泰／菲語，內建看護照顧用語詞庫。免下載、免安裝、不綁約。</p>
  <a class="cta-btn" href="https://lin.ee/n9d69oE" rel="noopener">加 LINE 免費試用</a>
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
    cls = 'hi' if a['score'] >= 90 else ('mid' if a['score'] >= 80 else 'lo')
    return f'<span class="badge badge-{cls}">{a["score"]}<small>分</small></span>'

# ── 個別仲介頁 ──────────────────────────────────────────
for a in tier1:
    d = os.path.join(ROOT, 'a', a['no'])
    os.makedirs(d, exist_ok=True)
    score_txt = f'評鑑總分 {a["score"]}（{a["year"]} 年度）' if a['score'] else '尚無公開評鑑分數'
    rows_html = ''
    def row(k, v):
        return f'<div class="frow"><dt>{k}</dt><dd>{v}</dd></div>' if v else ''
    tel_link = f'<a href="tel:{esc(re.sub(r"[^0-9+]","",a["tel"]))}" data-agency="{a["no"]}" class="tel">{esc(a["tel"])}</a>' if a['tel'] else ''
    web_link = f'<a href="{esc(a["website"])}" data-ext data-agency="{a["no"]}" rel="noopener nofollow">{esc(a["website"])}</a>' if a['website'] else ''
    official = f'<a href="{esc(a["official"])}" data-ext rel="noopener">勞動部官方登記資料</a>' if a['official'] else ''
    rows_html = (row('許可證號', a['no']) + row('所在地', f'{esc(a["city"])}{esc(a["district"])}') +
        row('地址', esc(a['addr'])) + row('電話', tel_link) + row('官方網站', web_link) +
        row('就業服務專業人員', f'{a["pro"]} 人' if a['pro'] else '') +
        row('從業人員', f'{a["staff"]} 人' if a['staff'] else '') +
        row('許可證效期至', esc(a['permit_end'])) +
        row('歷年受評次數', f'{a["times"]} 次' if a['times'] else '') + row('查核', official))
    with open(os.path.join(d, 'index.html'), 'w', encoding='utf-8') as f:
        f.write(f"""<!doctype html><html lang="zh-Hant"><head>{HEAD}
<title>{esc(a['name'])}｜{esc(a['city'])}移工仲介｜{score_txt} - 移工仲介目錄</title>
<meta name="description" content="{esc(a['name'])}（許可證 {a['no']}）：{esc(a['city'])}{esc(a['district'])}的合法外籍移工人力仲介，{score_txt}。電話、地址、勞動部登記資料查詢。">
<link rel="canonical" href="{BASE}/a/{a['no']}/">
{GTAG}</head><body>
<header class="site"><a href="/agencies/" class="brand"><span class="seal">介</span>移工仲介目錄</a>
<nav><a href="/agencies/">全部仲介</a><a href="https://triplehai.com/translator/">翻譯小幫手</a></nav></header>
<main class="detail">
<p class="crumb"><a href="/agencies/">目錄</a> / <a href="/agencies/city/{esc(a['city'])}/">{esc(a['city'])}</a></p>
<div class="detail-head">{score_badge(a)}<h1>{esc(a['name'])}</h1>
<p class="sub">{esc(a['city'])}{esc(a['district'])}・勞動部許可私立就業服務機構{'・' + str(a['year']) + ' 年度受評' if a['year'] else ''}</p></div>
<dl class="facts">{rows_html}</dl>
{CTA}
<p class="note">評鑑總分為勞動部「跨國人力仲介評鑑」公開成績（歷史資料），非本站評價。本站不參與聘僱媒合。</p>
</main>{FOOT}</body></html>""")

# ── 縣市頁 ──────────────────────────────────────────
for c in cities:
    subset = [a for a in tier1 if a['city'] == c]
    d = os.path.join(ROOT, 'city', c)
    os.makedirs(d, exist_ok=True)
    items = '\n'.join(
        f'<a class="card" href="/agencies/a/{a["no"]}/">{score_badge(a)}<div><h2>{esc(a["name"])}</h2>'
        f'<p>{esc(a["district"])}・{esc(a["tel"])}</p></div></a>' for a in subset)
    with open(os.path.join(d, 'index.html'), 'w', encoding='utf-8') as f:
        f.write(f"""<!doctype html><html lang="zh-Hant"><head>{HEAD}
<title>{esc(c)}移工仲介推薦名單｜{len(subset)} 家勞動部評鑑合法仲介 - 移工仲介目錄</title>
<meta name="description" content="{esc(c)}共 {len(subset)} 家曾受勞動部跨國人力仲介評鑑的合法移工仲介，依評鑑總分排序，含電話、地址與官方登記資料。">
<link rel="canonical" href="{BASE}/city/{esc(c)}/">
{GTAG}</head><body>
<header class="site"><a href="/agencies/" class="brand"><span class="seal">介</span>移工仲介目錄</a>
<nav><a href="/agencies/">全部仲介</a><a href="https://triplehai.com/translator/">翻譯小幫手</a></nav></header>
<main><p class="crumb"><a href="/agencies/">目錄</a> / {esc(c)}</p>
<h1 class="page-t">{esc(c)}的移工仲介<span class="count">{len(subset)} 家</span></h1>
<p class="lede">依勞動部跨國人力仲介評鑑總分排序。</p>
<div class="cards">{items}</div>
{CTA}</main>{FOOT}</body></html>""")

# ── data.json（首頁篩選用；只含公開欄位）───────────────
data = [{k: a[k] for k in ('no', 'name', 'city', 'district', 'tel', 'score', 'year')} for a in tier1]
with open(os.path.join(ROOT, 'data.json'), 'w', encoding='utf-8') as f:
    json.dump(data, f, ensure_ascii=False, separators=(',', ':'))

# ── 首頁 ──────────────────────────────────────────
city_links = ''.join(f'<a href="/agencies/city/{esc(c)}/">{esc(c)}<b>{sum(1 for a in tier1 if a["city"]==c)}</b></a>' for c in cities)
with open(os.path.join(ROOT, 'index.html'), 'w', encoding='utf-8') as f:
    f.write(f"""<!doctype html><html lang="zh-Hant"><head>{HEAD}
<title>移工仲介目錄｜全台 {len(tier1)} 家勞動部評鑑合法外勞仲介查詢</title>
<meta name="description" content="收錄全台 {len(tier1)} 家曾受勞動部跨國人力仲介評鑑的合法移工仲介：評鑑總分、縣市篩選、電話與官方登記資料，幫雇主快速找到可信賴的外籍看護與外勞仲介。">
<link rel="canonical" href="{BASE}/">
{GTAG}</head><body>
<header class="site"><a href="/agencies/" class="brand"><span class="seal">介</span>移工仲介目錄</a>
<nav><a href="https://triplehai.com/translator/guide-hire-foreign-caregiver.html">看護申請指南</a><a href="https://triplehai.com/translator/guide-helper-application.html">幫傭申請指南</a><a href="https://triplehai.com/translator/">翻譯小幫手</a></nav></header>
<main>
<section class="hero"><h1>找移工仲介，先看勞動部評鑑</h1>
<p class="lede">全台 <b>{len(tier1)}</b> 家曾受勞動部「跨國人力仲介評鑑」的合法仲介，評鑑總分、所在地、電話一次查。資料整理自勞動部公開名冊。</p></section>
<section class="filters" id="filters">
  <input id="q" type="search" placeholder="搜尋仲介名稱…" aria-label="搜尋仲介名稱">
  <select id="city" aria-label="縣市"><option value="">全部縣市</option>{''.join(f'<option>{esc(c)}</option>' for c in cities)}</select>
  <select id="band" aria-label="評鑑分數"><option value="">全部分數</option><option value="90">90 分以上</option><option value="80">80–89.9 分</option><option value="70">70–79.9 分</option></select>
  <span id="stat" class="stat"></span>
</section>
<div class="cards" id="list"></div>
<button id="more" class="more" hidden>顯示更多</button>
<section class="cityindex"><h2>依縣市瀏覽</h2><div class="citylinks">{city_links}</div></section>
{CTA}
<section class="about"><h2>關於這份目錄</h2>
<p>台灣有兩千多家私立就業服務機構，但真正經營外籍移工業務、且接受過勞動部跨國人力仲介評鑑的，是這裡收錄的 {len(tier1)} 家。我們把分散在官方系統的名冊與歷年評鑑成績整理成可搜尋的目錄，幫要申請外籍看護、廠工的雇主省下逐家查證的時間。</p>
<p>本站由「<a href="https://triplehai.com/translator/">翻譯小幫手</a>」團隊維護——我們做的是雇主與移工之間的即時翻譯服務，不是仲介，也不參與任何聘僱媒合，所以這份名單沒有誰付費誰排前面的問題，排序就是評鑑分數。</p></section>
</main>{FOOT}
<script src="/agencies/assets/app.js"></script></body></html>""")

# ── sitemap ──────────────────────────────────────────
urls = [f'{BASE}/'] + [f'{BASE}/city/{c}/' for c in cities] + [f'{BASE}/a/{a["no"]}/' for a in tier1]
with open(os.path.join(ROOT, 'sitemap.xml'), 'w', encoding='utf-8') as f:
    f.write('<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n')
    for u in urls:
        f.write(f'<url><loc>{html.escape(u)}</loc><lastmod>{TODAY}</lastmod></url>\n')
    f.write('</urlset>\n')

print(f'完成：{len(tier1)} 家仲介頁、{len(cities)} 縣市頁、sitemap {len(urls)} 條')
