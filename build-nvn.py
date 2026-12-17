# 베트남 현채인 전용 데이터 만들기 (publish-data.ps1 이 부름)
# 명부에 없는 NVN 직원의 추천·사진만 골라 표준출력으로 냄: 1줄 지문, 2줄 요약, 3줄 JSON(ASCII)
# 추천인·메일·HR 검토 메모·제외 사유·직원 명부는 넣지 않음
import base64, datetime, glob, hashlib, io, json, os, re, sys, unicodedata, zipfile
import openpyxl
from lxml import etree

year, data_dir, edits_path, index_html, *extra = sys.argv[1:]
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
nfc = lambda s: unicodedata.normalize('NFC', str(s if s is not None else ''))
key = lambda s: re.sub(r'\s+', '', nfc(s)).lower()
VN = re.compile(re.search(r'const VN_RE=/(\[.*?\])/i', open(index_html, encoding='utf-8').read())[1], re.I)
NVN = re.compile(r'nvn|베트남|vietnam', re.I)
b64 = lambda b: base64.b64encode(b).decode()
ms = lambda p: int(os.path.getmtime(p) * 1000)

files = {os.path.basename(p): p for p in glob.glob(os.path.join(glob.escape(data_dir), '*')) if os.path.isfile(p)}
files.update({os.path.basename(p): p for p in extra if os.path.isfile(p)})
files = {n: p for n, p in sorted(files.items()) if not n.startswith('~$')}

books, roster = {}, set()
for n, p in files.items():
    if not n.lower().endswith('.xlsx'): continue
    rows = [list(r) for r in openpyxl.load_workbook(p, data_only=True).worksheets[0].iter_rows(values_only=True)]
    hi = next((i for i, r in enumerate(rows[:15]) if '사번' in [nfc(c).strip() for c in r]), None)
    if hi is None: books[n] = rows; continue
    h = [nfc(c).strip() for c in rows[hi]]
    for r in rows[hi + 1:]:
        for col in ('성명', '영문명'):
            if col in h and r[h.index(col)]: roster.add(key(r[h.index(col)]))
if not roster: sys.exit('직원 명부를 찾지 못해 현채인 데이터를 만들지 않았습니다')

edits = json.load(open(edits_path, encoding='utf-8-sig')).get('keys', {}) if edits_path != '-' else {}
linked = {k for kk, v in edits.items() if kk.startswith('award.ov.') for k in v}

def is_local(name, dept):
    """명부에 없고, 이름에 한글이 없는 NVN 직원만 (애매하면 넣지 않음)"""
    name, dept = nfc(name), nfc(dept)
    return bool(name.strip()) and not re.search('[가-힣]', name) and key(name) not in roster and bool(NVN.search(dept) or VN.search(name + ' ' + dept))

out, sig, names, texts = [], [], [], set()
def add(n, p, raw, s, kind=''):
    out.append({'name': n, 'kind': kind, 'lm': ms(p), 'b64': b64(raw)}); sig.append([n, s])

for n, rows in books.items():
    hi = next((i for i, r in enumerate(rows[:15]) if any('어떤 상' in nfc(c) for c in r)), None)
    if hi is None: continue
    h = [nfc(c) for c in rows[hi]]
    find = lambda pat: next((i for i, c in enumerate(h) if re.search(pat, c)), None)
    ni, di = find('동료.*이름|이름.*동료'), find('동료.*소속|소속.*동료')
    if ni is None or di is None: continue
    hide = [i for i, c in enumerate(h) if re.search(r'추천인|메일|^이름$', c.strip())]
    keep = [r for r in rows[hi + 1:] if is_local(r[ni], r[di]) and f'{os.path.splitext(n)[0]}#{r[0]}' not in linked]
    if not keep: continue
    wb = openpyxl.Workbook(); ws = wb.active; ws.append(rows[hi])
    for r in keep:
        r = [None if i in hide else c for i, c in enumerate(r)]
        ws.append(r); names.append(nfc(r[ni]).strip()); texts |= {nfc(c).strip() for c in r if isinstance(c, str)}
        sig.append([str(c) for c in r])
    buf = io.BytesIO(); wb.save(buf); add(n, files[n], buf.getvalue(), 'xlsx')

for n, p in files.items():
    if not n.lower().endswith('.docx'): continue
    with zipfile.ZipFile(p) as z: root = etree.fromstring(z.read('word/document.xml'))
    cell = lambda tc: nfc(''.join(t.text or '' for t in tc.iter(W + 't')))
    rows = [(tr, [tc for tc in tr.iter(W + 'tc')]) for tr in root.iter(W + 'tr')]
    name = dept = site = ''; blank = None
    for i, (tr, tcs) in enumerate(rows):
        t = [cell(c) for c in tcs]; lab = re.sub(r'\s', '', t[0]) if t else ''
        if len(t) >= 3 and '소속' in lab and '성명' in t[1] and i + 1 < len(rows): blank = rows[i + 1][1][:2]; continue
        if len(t) < 2: continue
        v = ' '.join(t[1:]).strip()
        if re.match('성명|이름', lab): name = v
        elif lab.startswith('소속'): dept = v
        elif re.match('사이트|site', lab, re.I): site = ' '.join(re.findall(r'[☑☒■▣✔✓√✅●]\s*([^□☐☑☒■▣✔✓√✅●]+)', v))
    if not is_local(name, site + ' ' + dept): continue
    if blank is None: print(f'추천인 칸을 찾지 못해 제외: {n}', file=sys.stderr); continue
    for tc in blank:
        for t in tc.iter(W + 't'): t.text = ''
    xml = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z: z.writestr('word/document.xml', xml)
    names.append(name.strip()); add(n, p, buf.getvalue(), hashlib.sha256(xml).hexdigest())

want = {key(x) for nm in names for x in re.split(r'\s+và\s+|[,&/]', nm, flags=re.I)}
np = 0
for d in sorted(e.path for e in os.scandir(data_dir) if e.is_dir()):
    for base, _, fs in os.walk(d):
        for f in sorted(fs):
            st, ext = os.path.splitext(f)
            if ext.lower() in ('.jpg', '.jpeg', '.png', '.gif', '.webp', '.bmp') and key(st) in want:
                p = os.path.join(base, f); raw = open(p, 'rb').read(); add(f, p, raw, hashlib.sha256(raw).hexdigest(), 'photo'); np += 1

ok = {}
if 'award.cfg' in edits: ok['award.cfg'] = edits['award.cfg']
tr = {k: v for k, v in edits.get('award.tr', {}).items() if nfc(k) in texts or (k.startswith('N|') and nfc(k[2:]).strip() in names)}
if tr: ok['award.tr'] = tr
fp = hashlib.sha256(json.dumps([year, sig, ok], ensure_ascii=True, sort_keys=True).encode()).hexdigest()
now = datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%S.000Z')
print(fp); print(f'{len(names)} / {np}')
print(json.dumps({'v': 1, 't': now, 'year': year, 'files': out, 'edits': json.dumps({'v': 1, 'cfgT': 0, 'keys': ok}) if ok else None}, ensure_ascii=True))
