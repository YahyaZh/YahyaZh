"""Periodic Taif data-jobs collector.

Usage: python3 periodic_jobs.py SINCE(YYYY-MM-DD) [UNTIL(YYYY-MM-DD)] [OUT_DIR]

Collects job ads located in Taif from all sources used in the research
(Telegram "وظائف الطائف 24" + saudijobs24 full text, Sabbar, Tanqeeb, wdeftksa,
ewdifh), keeps ads dated within [SINCE, UNTIL], classifies them into the six
data domains (domains.py), excludes data entry, and writes a small Excel file.
A state file (state.json in OUT_DIR) remembers ads already reported.
"""
import sys, os, re, json, time, subprocess, html as H, datetime as dt
from concurrent.futures import ThreadPoolExecutor

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from domains import domains_of_ad, DOMAINS, DE_RX, IT_RX

SINCE = sys.argv[1]
UNTIL = sys.argv[2] if len(sys.argv) > 2 else dt.date.today().isoformat()
OUT_DIR = sys.argv[3] if len(sys.argv) > 3 else os.path.join(HERE, '..', 'periodic')
os.makedirs(OUT_DIR, exist_ok=True)
TODAY = dt.date.fromisoformat(UNTIL)
STATE_F = os.path.join(OUT_DIR, 'state.json')
state = json.load(open(STATE_F)) if os.path.exists(STATE_F) else {"reported": []}
LOG = []

def log(*a):
    s = ' '.join(str(x) for x in a)
    LOG.append(s)
    print(s, flush=True)

def get(u, t=40):
    r = subprocess.run(['curl', '-sSL', '-m', str(t), '-A', 'Mozilla/5.0', u], capture_output=True)
    return r.stdout.decode('utf-8', 'ignore')

def in_range(d):
    return bool(d) and SINCE <= d[:10] <= UNTIL

# ---------------------------------------------------------------- Arabic date parsing
AR_DIG = str.maketrans('٠١٢٣٤٥٦٧٨٩', '0123456789')
MONTHS = {'يناير': 1, 'فبراير': 2, 'مارس': 3, 'أبريل': 4, 'ابريل': 4, 'مايو': 5, 'يونيو': 6, 'يوليو': 7, 'أغسطس': 8, 'اغسطس': 8,
          'سبتمبر': 9, 'أكتوبر': 10, 'اكتوبر': 10, 'نوفمبر': 11, 'ديسمبر': 12}
WDAYS = {'الإثنين': 0, 'الاثنين': 0, 'الثلاثاء': 1, 'الأربعاء': 2, 'الاربعاء': 2, 'الخميس': 3, 'الجمعة': 4, 'السبت': 5, 'الأحد': 6, 'الاحد': 6}
def ar_date(s):
    s = (s or '').translate(AR_DIG).strip()
    m = re.search(r'(\d{1,2})\s+(\S+)\s+(\d{4})', s)
    if m and m.group(2) in MONTHS:
        return dt.date(int(m.group(3)), MONTHS[m.group(2)], int(m.group(1))).isoformat()
    if re.search(r'منذ|ساعة|ساعات|دقيقة|دقائق|اليوم', s):
        return TODAY.isoformat()
    if 'الأمس' in s or 'أمس' in s:
        return (TODAY - dt.timedelta(days=1)).isoformat()
    for w, n in WDAYS.items():
        if w in s:
            back = (TODAY.weekday() - n) % 7 or 7
            return (TODAY - dt.timedelta(days=back)).isoformat()
    m = re.search(r'(\d{4})-(\d{2})-(\d{2})', s)
    return m.group(0) if m else ''

ORGP = r'((?:الشركة|شركة|مجموعة|مؤسسة|مستشفى|مستشفيات|مجمع|مصنع|مدارس|هيئة|الهيئة|جمعية|مركز|معهد|صيدليات|أسواق|فندق|مطاعم|جامعة|أمانة|وزارة|بنك|مصرف)\s[^\n،,\(\)▪️🔗📍|:]{2,50})'
def org_from(*texts):
    for t in texts[::-1]:
        m = re.search(r'(?:تعلن|يعلن|أعلنت)\s+(?:إدارة\s+)?(.{3,60}?)\s+عن\s+(?:توفر|توفير|حاجتها|فتح)', t or '')
        if m:
            return m.group(1).strip()
    for t in texts:
        m = re.search(r'(?:في|لدى|بـ|عنها|إدارة|بإعلان)\s*' + ORGP, t or '') or re.search(ORGP, t or '')
        if m:
            return re.split(r'\s+(?:توفر|تعلن|تُعلن|يعلن|براتب|برواتب|للعمل|بالطائف|في الطائف|عن)\b', m.group(1))[0].strip()
    return ''

JOBS = []
def add(src, date, org, title, url, body, scope):
    title = re.sub(r'\s+', ' ', title or '').strip()
    if DE_RX.search(title):
        return
    doms = domains_of_ad(title, body)
    it = bool(IT_RX.search(title))
    if not doms and not it:
        return
    req = ''
    m = re.search(r'الشروط الوظيفية:?(.{0,320})', body or '')
    if m:
        req = re.split(r'المهام الوظيفية', m.group(1))[0].strip(' –-')
    JOBS.append(dict(src=src, date=date, org=org or 'غير مذكور', title=title[:220], url=url, doms=doms, it=it, scope=scope, req=req))

MULTI = re.compile(r'عدة مدن|جميع مناطق|كافة مناطق|مختلف مناطق|كل المدن|جميع المدن|مدن المملكة|عن بعد|عن بُعد')
TAIF_BODY = re.compile(r'مدينة الطائف|في الطائف|بالطائف|محافظة الطائف|الطائف')
NONJOB = re.compile(r'دورة|دورات|ورشة|ندوة|ندوات|استبيان|القبول|whatsapp|واتساب|pinned|ابتعاث|تطوع')

# ---------------------------------------------------------------- 1) Telegram + saudijobs24
def telegram():
    posts = {}
    before = None
    for _ in range(200):
        h = get('https://t.me/s/jobstaif' + (f'?before={before}' if before else ''))
        ids, oldest = [], None
        for b in re.split(r'<div class="tgme_widget_message_wrap', h)[1:]:
            p = re.search(r'data-post="[^/]+/(\d+)"', b)
            if not p:
                continue
            pid = int(p.group(1)); ids.append(pid)
            t = re.search(r'<div class="tgme_widget_message_text[^"]*"[^>]*>(.*?)</div>', b, re.S)
            d = re.search(r'<time datetime="([^"]+)"', b)
            txt = re.sub(r'<[^>]+>', '', H.unescape(re.sub(r'<br\s*/?>', '\n', t.group(1)))) if t else ''
            posts[pid] = dict(id=pid, date=(d.group(1)[:10] if d else ''), text=txt.strip())
            if d:
                oldest = min(oldest or d.group(1)[:10], d.group(1)[:10])
        if not ids:
            break
        before = min(ids)
        if oldest and oldest < SINCE:
            break
        time.sleep(0.5)
    sel = [p for p in posts.values() if in_range(p['date']) and p['text'] and not NONJOB.search(p['text'][:300]) and '#عن_بعد' not in p['text']]
    log('Telegram: posts in range', len(sel))
    def fetch(p):
        m = re.search(r'saudijobs24\.com/(t\d+)', p['text'])
        body = ''
        if m:
            t = get('https://www.saudijobs24.com/' + m.group(1) + '-topic')
            t = re.sub(r'<script.*?</script>|<style.*?</style>', '', t, flags=re.S)
            t = H.unescape(re.sub(r'\s+', ' ', re.sub(r'<[^>]+>', ' ', t)))
            i = t.find('بواسطة: وظائف السعودية 24')
            body = t[i + 25:i + 2500] if i >= 0 else ''
        return p, body
    with ThreadPoolExecutor(6) as ex:
        for p, body in ex.map(fetch, sel):
            t = p['text']
            if 'الطائف' in t:
                scope = 'الطائف' if t.count('،') < 4 else 'عدة مدن منها الطائف'
            elif body and TAIF_BODY.search(body[:700]):
                scope = 'عدة مدن منها الطائف' if MULTI.search(body[:500]) else 'الطائف'
            else:
                continue
            add('تليجرام وظائف الطائف 24' + (' + saudijobs24' if body else ''), p['date'], org_from(t, body),
                t.split('\n')[0], f"https://t.me/jobstaif/{p['id']}", body[:1500], scope)

# ---------------------------------------------------------------- 2) Sabbar (sitemap lastmod + JobPosting)
def sabbar():
    x = get('https://sabbar.com/en/jobs/sitemaps/job-details.xml', 90)
    items = re.findall(r'<loc>([^<]*)</loc>\s*<lastmod>([^<]*)</lastmod>', x)
    cand = [u for u, d in items if '/c-taif' in u and d[:10] >= SINCE]
    log('Sabbar: Taif URLs touched since', SINCE, len(cand))
    def fetch(u):
        h = get(u)
        for m in re.finditer(r'<script type="application/ld\+json">(.*?)</script>', h, re.S):
            try:
                d = json.loads(m.group(1))
            except Exception:
                continue
            if d.get('@type') == 'JobPosting':
                return u, d
        return u, None
    with ThreadPoolExecutor(4) as ex:
        for u, d in ex.map(fetch, cand):
            if not d or not in_range(d.get('datePosted', '')):
                continue
            body = re.sub(r'<[^>]+>', ' ', H.unescape(d.get('description', '')))
            add('Sabbar', d.get('datePosted', '')[:10], (d.get('hiringOrganization') or {}).get('name', ''), d.get('title', ''), u, body[:1500], 'الطائف')

# ---------------------------------------------------------------- 3) Tanqeeb (Taif listing, current)
def tanqeeb():
    U = "https://saudi.tanqeeb.com/ar/s/%D9%88%D8%B8%D8%A7%D8%A6%D9%81/%D9%88%D8%B8%D8%A7%D8%A6%D9%81-%D9%81%D9%8A-%D8%A7%D9%84%D8%B7%D8%A7%D8%A6%D9%81"
    seen, n = set(), 0
    probe = subprocess.run(['curl', '-sS', '-m', '30', '-A', 'Mozilla/5.0', '-o', '/dev/null', '-w', '%{http_code}', U], capture_output=True).stdout.decode()
    if probe != '200':
        log('Tanqeeb: محجوب (حماية ضد السحب الآلي، رمز ' + probe + ') — لم يُفحص')
        return
    for p in range(1, 40):
        h = get(U + f'?page_no={p}')
        arts = re.findall(r'<article id="JOB-[^"]*"(.*?)>', h, re.S)
        new = 0
        for a in arts:
            at = dict((k, H.unescape(v)) for k, v in re.findall(r'data-job-([a-z-]+)="([^"]*)"', a))
            if at.get('id') in seen:
                continue
            seen.add(at.get('id')); new += 1
            d = ar_date(at.get('date', ''))
            if not in_range(d) or 'الطائف' not in at.get('location', ''):
                continue
            n += 1
            add('Tanqeeb / ' + at.get('source', ''), d, at.get('company', ''), at.get('name', ''), at.get('share-url', ''),
                ' '.join([at.get('name-alt', ''), at.get('categories', ''), at.get('skills', ''), at.get('keywords', '')]), 'الطائف')
        if not new:
            break
        time.sleep(0.6)
    log('Tanqeeb: Taif ads in range', n)

# ---------------------------------------------------------------- 4) wdeftksa (Taif city archive)
def wdeft():
    base = "https://www.wdeftksa.com/sa/jobs/city-%D9%88%D8%B8%D8%A7%D8%A6%D9%81-%D8%A7%D9%84%D8%B7%D8%A7%D8%A6%D9%81"
    card = re.compile(r'<li><a href="(/sa/jobs/\d+)" class="wd-jobcard">(.*?)</a></li>', re.S)
    n = 0
    for p in range(1, 25):
        h = get(base + (f'?page={p}' if p > 1 else ''))
        cs = card.findall(h)
        if not cs:
            break
        for href, body in cs:
            t = re.search(r'wd-jobcard__title">(.*?)</h3>', body, re.S)
            co = re.search(r'meta-strong">.*?<span>(.*?)</span>', body, re.S)
            loc = re.search(r'meta-location"[^>]*>.*?<span>(.*?)</span>', body, re.S)
            d = re.search(r'<time datetime="(.*?)"', body)
            title = H.unescape(t.group(1)) if t else ''
            locs = H.unescape(loc.group(1)) if loc else ''
            if not d or not in_range(d.group(1)) or 'جميع' in locs:
                continue
            if 'الطائف' not in locs + title:
                continue
            n += 1
            add('وظيفتك علينا', d.group(1), H.unescape(co.group(1)) if co else '', title, 'https://www.wdeftksa.com' + href, '', 'الطائف' if ',' not in locs and '،' not in locs else 'عدة مدن منها الطائف')
        time.sleep(0.5)
    log('wdeftksa: Taif ads in range', n)

# ---------------------------------------------------------------- 5) ewdifh (search الطائف)
def ewdifh():
    ids = []
    for p in range(1, 15):
        h = get("https://www.ewdifh.com/search?word=%D8%A7%D9%84%D8%B7%D8%A7%D8%A6%D9%81&page=" + str(p))
        new = [i for i in dict.fromkeys(re.findall(r'href="https://www\.ewdifh\.com/jobs/(\d+)"', h)) if i not in ids]
        if not new:
            break
        ids += new
        time.sleep(0.4)
    ids = sorted(set(ids), key=int, reverse=True)[:120]
    def det(i):
        h = get("https://www.ewdifh.com/jobs/" + i)
        t = re.sub(r'<script.*?</script>|<style.*?</style>', '', h, flags=re.S)
        title = re.search(r'<h1[^>]*>(.*?)</h1>', t, re.S)
        body = H.unescape(re.sub(r'\s+', ' ', re.sub(r'<[^>]+>', ' ', t)))
        s = body.find('بواسطة')
        d = re.search(r'(\d{2})-(\d{2})-(\d{4})', body)
        return i, (H.unescape(re.sub(r'<[^>]+>', '', title.group(1))).strip() if title else ''), (f"{d.group(3)}-{d.group(2)}-{d.group(1)}" if d else ''), (body[s:s + 2500] if s > 0 else '')
    n = 0
    with ThreadPoolExecutor(4) as ex:
        for i, title, d, body in ex.map(det, ids):
            if not in_range(d):
                continue
            if 'الطائف' not in title and not re.search(r'\(الطائف\)|بالطائف|في الطائف', body):
                continue
            n += 1
            add('أي وظيفة (ewdifh)', d, org_from(title, body), title, 'https://www.ewdifh.com/jobs/' + i, body[:1500],
                'الطائف' if 'الطائف' in title else 'عدة مدن منها الطائف')
    log('ewdifh: Taif ads in range', n)

for fn in (telegram, sabbar, tanqeeb, wdeft, ewdifh):
    try:
        fn()
    except Exception as e:
        log(fn.__name__, 'ERROR', repr(e))

# extra manually-verified rows (from targeted web search), passed via EXTRA json if present
EXTRA_F = os.path.join(OUT_DIR, f'extra_{SINCE}_{UNTIL}.json')
if os.path.exists(EXTRA_F):
    for e in json.load(open(EXTRA_F, encoding='utf-8')):
        JOBS.append(dict(src=e['src'], date=e['date'], org=e['org'], title=e['title'], url=e['url'], doms=domains_of_ad(e['title'], e.get('body', '')) or e.get('doms', []), it=False, scope=e.get('scope', 'الطائف')))

# dedupe (same url, or same org+title)
seen, uniq = set(), []
for j in sorted(JOBS, key=lambda j: j['date'], reverse=True):
    k1 = j['url']; k2 = (re.sub(r'\W', '', j['org'])[:12], re.sub(r'\W', '', j['title'])[:40])
    if k1 in seen or k2 in seen:
        continue
    seen.add(k1); seen.add(k2)
    j['new'] = 'جديد' if k1 not in state['reported'] else 'سبق إرساله'
    uniq.append(j)
json.dump(uniq, open(os.path.join(OUT_DIR, f'jobs_{SINCE}_{UNTIL}.json'), 'w'), ensure_ascii=False, indent=1)
data = [j for j in uniq if j['doms']]
itj = [j for j in uniq if not j['doms'] and j['it']]
log('TOTAL data', len(data), 'IT', len(itj))

# ---------------------------------------------------------------- Excel
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
HF = PatternFill("solid", fgColor="1F4E78"); HFont = Font(bold=True, color="FFFFFF", name="Arial", size=11)
BF = Font(name="Arial", size=10); LF = Font(name="Arial", size=10, color="0563C1", underline="single")
th = Side(style="thin", color="BFBFBF"); BD = Border(left=th, right=th, top=th, bottom=th)
WR = Alignment(wrap_text=True, vertical="top", horizontal="right", readingOrder=2)
CE = Alignment(wrap_text=True, vertical="top", horizontal="center", readingOrder=2)
SHORT = ["تحليل وBI", "هندسة بيانات/ETL/قواعد", "علم بيانات/AI", "حوكمة/جودة/إدارة (DMO)", "إحصاء/معلوماتية صحية", "وثائق وسجلات"]
DN = [d[0] for d in DOMAINS]
wb = Workbook()

def sheet(ws, headers, widths, rows, links=(), centers=(), tname=None, status_col=None):
    ws.sheet_view.rightToLeft = True
    for i, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(row=1, column=i, value=h); c.fill, c.font, c.alignment, c.border = HF, HFont, CE, BD
        ws.column_dimensions[get_column_letter(i)].width = w
    for r, row in enumerate(rows, 2):
        for i, v in enumerate(row, 1):
            c = ws.cell(row=r, column=i, value=v); c.font, c.border = BF, BD
            c.alignment = CE if i in centers else WR
            if i in links and isinstance(v, str) and v.startswith('http'):
                c.hyperlink = v; c.font = LF
    last = max(len(rows) + 1, 2)
    if tname and rows:
        t = Table(displayName=tname, ref=f"A1:{get_column_letter(len(headers))}{last}")
        t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True); ws.add_table(t)
    else:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last}"
    if status_col:
        L = get_column_letter(status_col)
        dv = DataValidation(type="list", formula1='"لم أقدّم,قدّمت,تواصلت,مقابلة,مرفوض,لا يناسبني"', allow_blank=True)
        ws.add_data_validation(dv); dv.add(f"{L}2:{L}1000")
    ws.freeze_panes = "C2"

hdr = ["م", "تاريخ الإعلان", "الجهة", "المسمى / عنوان الإعلان", "مجالات البيانات", "أبرز الشروط", "نطاق المكان", "المصدر", "رابط الإعلان", "جديد؟"] + SHORT + ["حالة التقديم", "ملاحظاتي"]
wid = [5, 13, 32, 55, 30, 60, 16, 24, 44, 12] + [11] * 6 + [14, 24]
rows = [[i, j['date'], j['org'], j['title'], '، '.join(j['doms']), j.get('req', ''), j['scope'], j['src'], j['url'], j['new']] + ['✓' if n in j['doms'] else '' for n in DN] + ['لم أقدّم', '']
        for i, j in enumerate(data, 1)]
ws = wb.active; ws.title = "وظائف البيانات"
sheet(ws, hdr, wid, rows, links={9}, centers={1, 2, 7, 10, 11, 12, 13, 14, 15, 16, 17}, tname="DataJobs", status_col=17)
ws2 = wb.create_sheet("تقنية قريبة من البيانات")
rows2 = [[i, j['date'], j['org'], j['title'], j['scope'], j['src'], j['url'], j['new']] for i, j in enumerate(itj, 1)]
sheet(ws2, ["م", "تاريخ الإعلان", "الجهة", "المسمى / عنوان الإعلان", "نطاق المكان", "المصدر", "رابط الإعلان", "جديد؟"], [5, 13, 32, 60, 16, 24, 44, 12], rows2, links={7}, centers={1, 2, 5, 8}, tname="ITJobs")
ws3 = wb.create_sheet("ملخص الفترة")
ws3.sheet_view.rightToLeft = True
info = [("الفترة", f"من {SINCE} إلى {UNTIL}"), ("المكان", "الطائف فقط"), ("وظائف البيانات (المجالات الست)", len(data))] + \
       [("   " + n, sum(1 for j in data if n in j['doms'])) for n in DN] + \
       [("وظائف تقنية معلومات قريبة (ورقة منفصلة)", len(itj)), ("المستبعد", "إدخال البيانات، والإعلانات خارج الطائف، والدورات والبرامج"),
        ("المصادر اللي فحصتها", "تليجرام (وظائف الطائف 24) مع النص الكامل من saudijobs24، وSabbar، وTanqeeb (يجمع Bayt وجدارات وغيرها)، ووظيفتك علينا، وأي وظيفة، وبحث Google الموجّه")] + \
       [("سجل الفحص", "\n".join(LOG))] + \
       [("قيود", "منشورات LinkedIn وX والإعلانات المنشورة كصور ما تُقرأ آلياً. والتصنيف آلي، فراجع العنوان والرابط.")]
for r, (a, b) in enumerate(info, 1):
    ws3.cell(row=r, column=1, value=a).font = Font(name="Arial", size=10, bold=True)
    c = ws3.cell(row=r, column=2, value=b); c.font = BF; c.alignment = WR
ws3.column_dimensions['A'].width = 40; ws3.column_dimensions['B'].width = 110
out = os.path.join(OUT_DIR, f"وظائف_البيانات_الطائف_{SINCE}_الى_{UNTIL}.xlsx")
wb.save(out)
state['reported'] = sorted(set(state['reported']) | {j['url'] for j in uniq})
state['last_until'] = UNTIL
json.dump(state, open(STATE_F, 'w'), ensure_ascii=False, indent=1)
print('saved', out)
