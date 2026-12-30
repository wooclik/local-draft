"""docx와 hwpx를 같은 방법으로 읽고 채운다. 파이썬 기본 기능만 쓴다. 고친 문단 말고는 원본 XML을 그대로 둔다."""
import collections, re, zipfile
from pathlib import Path
from xml.dom import minidom

NAMES = {'.docx': dict(p='w:p', r='w:r', t='w:t', tbl='w:tbl', tr='w:tr', tc='w:tc'), '.hwpx': dict(p='hp:p', r='hp:run', t='hp:t', tbl='hp:tbl', tr='hp:tr', tc='hp:tc')}
kids = lambda e, n: [c for c in e.childNodes if c.nodeName == n]
def drop(e): e.parentNode.removeChild(e)
def after(e, n): e.parentNode.insertBefore(n, e.nextSibling); return n
def inside(e, names, top):
    e = e.parentNode
    while e is not None and e is not top:
        if e.nodeName in names: return True
        e = e.parentNode
    return False

class Form:
    def __init__(s, path):
        s.ext = Path(path).suffix.lower()
        if s.ext == '.hwp': raise SystemExit('hwp는 읽지 못한다. 한글에서 "다른 이름으로 저장 > HWPX"로 바꿔 줄 것')
        if s.ext not in NAMES: raise SystemExit('docx와 hwpx만 된다: ' + str(path))
        s.n, s.hw = NAMES[s.ext], s.ext == '.hwpx'
        with zipfile.ZipFile(path) as z: s.files = [(i, z.read(i)) for i in z.infolist()]
        want = re.compile(r'Contents/(section\d+|header)\.xml$' if s.hw else r'word/document\.xml$'); s.x = {}
        for i, b in s.files:
            if want.match(i.filename):
                if b'<!DOCTYPE' in b or b'<!ENTITY' in b: raise SystemExit('안전하지 않은 XML이 들어 있어 열지 않는다')
                s.x[i.filename] = minidom.parseString(b)
        s.light = {}
    def save(s, path):
        with zipfile.ZipFile(path, 'w') as z:
            for i, b in s.files:
                if i.filename in s.x: b = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + s.x[i.filename].documentElement.toxml().encode('utf-8')
                z.writestr(i, b, compress_type=i.compress_type)
    # ---- 읽기 ----
    def blocks(s):
        """본문의 문단과 표를 순서대로. 한글의 표는 문단 안에 들어 있어 꺼내 준다"""
        out = []
        def walk(e):
            for c in e.childNodes:
                if c.nodeName == s.n['tbl']: out.append(c)
                elif c.nodeName == s.n['p']:
                    T = [t for t in c.getElementsByTagName(s.n['tbl']) if not inside(t, (s.n['tbl'],), c)] if s.hw else []
                    out.extend(T)
                    if not T or s.text(c).strip(): out.append(c)
                elif c.nodeName in ('w:sdt', 'w:sdtContent'): walk(c)
        for k in sorted((k for k in s.x if 'header' not in k), key=lambda k: int((re.findall(r'\d+', k) or [0])[-1])):
            r = s.x[k].documentElement; walk(r if s.hw else kids(r, 'w:body')[0])
        return out
    def text(s, p):
        """문단의 글. 문단 안에 든 표의 글은 뺀다"""
        o = []
        for t in p.getElementsByTagName(s.n['t']):
            if not inside(t, (s.n['tbl'], 'mc:Fallback'), p): o += [c.data if c.nodeType in (3, 4) else ' ' for c in t.childNodes]
        return ''.join(o)
    def rows(s, T): return [kids(r, s.n['tc']) for r in kids(T, s.n['tr'])]
    def cell(s, c):
        m = c.getElementsByTagName('w:vMerge')
        if m and m[0].getAttribute('w:val') != 'restart': return '〃'        # 위 칸과 합쳐진 칸
        return '\n'.join(filter(None, (s.text(p).strip() for p in c.getElementsByTagName(s.n['p']))))
    def style(s, p): m = p.getElementsByTagName('w:pStyle'); return m[0].getAttribute('w:val') if m else ''
    # ---- 쓰기 ----
    def plain(s, r):
        """굵은 글씨를 보통 글씨로 바꾼다"""
        d = r.ownerDocument
        if not s.hw:
            q = kids(r, 'w:rPr')
            if q and any(kids(q[0], b) for b in ('w:b', 'w:bCs')):
                for b in ('w:b', 'w:bCs'):
                    for x in kids(q[0], b): x.setAttribute('w:val', '0')
            return
        i = r.getAttribute('charPrIDRef'); h = s.x.get('Contents/header.xml')
        if i not in s.light and h:
            C = h.getElementsByTagName('hh:charPr'); c = next((c for c in C if c.getAttribute('id') == i), None); s.light[i] = i
            if c is not None and kids(c, 'hh:bold'):        # 한글은 글자 모양을 따로 두므로 굵지 않은 모양을 하나 더 만든다
                n = c.cloneNode(True); [drop(b) for b in kids(n, 'hh:bold')]; s.light[i] = str(max(int(c.getAttribute('id')) for c in C) + 1); n.setAttribute('id', s.light[i]); c.parentNode.appendChild(n)
                c.parentNode.setAttribute('itemCnt', str(len(kids(c.parentNode, 'hh:charPr'))))
        r.setAttribute('charPrIDRef', s.light.get(i, i))
    def write(s, p, t):
        """문단의 글을 바꾼다. 첫 글자 모양을 따른다"""
        d = p.ownerDocument; R = [r for r in p.getElementsByTagName(s.n['r']) if not inside(r, (s.n['tbl'],), p)]
        r = next((r for r in R if s.text(r).strip()), R[-1] if R else None)
        if r is None:
            r = d.createElement(s.n['r']); q = [x for y in kids(p, 'w:pPr') for x in kids(y, 'w:rPr')]
            if s.hw: r.setAttribute('charPrIDRef', '0')
            elif q: r.appendChild(q[0].cloneNode(True))
            p.appendChild(r)
        for x in R:
            if x is not r and not s.hw: drop(x)
            elif x is not r: [drop(y) for y in kids(x, 'hp:t')]
        for c in list(r.childNodes):
            if c.nodeName not in ('w:rPr', 'hp:secPr', 'hp:ctrl'): r.removeChild(c)
        n = d.createElement(s.n['t']); n.appendChild(d.createTextNode(t)); r.appendChild(n)
        if not s.hw: n.setAttribute('xml:space', 'preserve')
        for x in kids(p, 'hp:linesegarray'): drop(x)       # 줄 나눔은 한글이 다시 계산한다
        s.plain(r)
    def copy(s, p, t):
        """p와 같은 모양의 새 문단"""
        n = p.cloneNode(True)
        for k in ('w:pStyle', 'w:numPr', 'w:outlineLvl', 'w:keepNext', 'w:pageBreakBefore', 'w:bookmarkStart', 'w:bookmarkEnd', 'w:sectPr', 'hp:secPr', 'hp:ctrl', 'hp:tbl', 'hp:pic', 'w:drawing'):
            for x in list(n.getElementsByTagName(k)): drop(x)
        if s.hw: n.setAttribute('pageBreak', '0')
        s.write(n, t); return n
    def put(s, c, t):
        """빈칸에 글을 넣는다. 안내문(※ 등)이 있으면 그 아래에 쓴다"""
        P = [p for p in c.getElementsByTagName(s.n['p']) if not inside(p, (s.n['tbl'],), c)]; at = P[-1]; L = t.split('\n')
        if not s.text(at).strip(): s.write(at, L.pop(0))
        for l in L: at = after(at, s.copy(at, l))
    def check(s, name):
        """□ 이름 -> ☑ 이름"""
        for p in [p for x in s.x.values() for p in x.getElementsByTagName(s.n['p'])]:
            N = [c for t in p.getElementsByTagName(s.n['t']) for c in t.childNodes if c.nodeType == 3]; full = ''.join(c.data for c in N); m = re.search(r'[□☐]\s*' + re.escape(name) + r'(?![가-힣A-Za-z])', full); i = m.start() if m else -1
            for c in N if m else ():
                if 0 <= i < len(c.data): c.data = c.data[:i] + '☑' + c.data[i + 1:]; return True
                i -= len(c.data)
        return False
    def del_row(s, T, r): T.removeChild(r); s.count(T)
    def count(s, T):
        if not s.hw: return
        R = kids(T, 'hp:tr'); T.setAttribute('rowCnt', str(len(R)))
        for i, r in enumerate(R):
            for a in r.getElementsByTagName('hp:cellAddr'):
                if not inside(a, ('hp:tbl',), r): a.setAttribute('rowAddr', str(i))

# ---- 양식에서 쓸 자리 찾기 ----
MARK = [r'제\s*\d+\s*[장절]', r'[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+[.\s]|[IVX]+\.', r'\d+\.\d+\.?', r'\d+\.(?!\d)', r'[□▢■❏❑◆◈]', r'[가나다라마바사아자차카타파하]\.', r'\d+\)|\(\d+\)', r'[가나다라마바사아자차카타파하]\)', r'[①-⑳]']
GUIDE = re.compile(r'^\s*(?:[※*<\[(（]|예\s*[):]|예시|작성\s*(?:요령|방법|예))')
MINE = re.compile(r'성\s*명|이\s*름|연락처|전화|휴대|이메일|e-?mail|주소|생년|소속|학번|학과|학년|서명|팀\s*명|팀장|팀원|대표자|대표\s*$|일자(?!리)|날짜|작성일|접수|계좌', re.I)
strip = lambda t: re.sub(r'^(?:' + '|'.join(MARK) + r')\s*', '', t.strip())
def kind(f, e):
    """제목이면 제목 기호의 종류, 아니면 None"""
    if e.nodeName != f.n['p']: return None
    t = f.text(e).strip(); m = re.match(r'(?:Heading|제목)\s*(\d)', f.style(e))
    if not t or len(t) > 60: return None
    if m: return 'H' + m[1]
    if re.search(r'[다요]\.$|동의', t) or len(re.findall('[□☐]', t)) > 1: return None
    return next((i for i, r in enumerate(MARK) if re.match(r'(?:' + r + r')\s*\S', t)), None)
empty = lambda t: all(GUIDE.match(l) for l in t.split('\n') if l.strip())
def pairs(f, T):
    """이름 | 빈칸 으로 된 자리"""
    out = []
    for r in f.rows(T):
        v = [f.cell(c) for c in r]; out += [(v[i].replace('\n', ' '), r[i + 1]) for i in range(len(r) - 1) if v[i] and v[i] != '〃' and len(v[i]) < 40 and not empty(v[i]) and empty(v[i + 1])]
    return out
def table(f, T, skip=()):
    """표에서 쓸 자리. 없으면 None"""
    R = f.rows(T); V = [[f.cell(c) for c in r] for r in R]
    if not V or not V[0]: return None
    if len(V) == 1 and len(V[0]) == 1: return dict(종류='상자', 칸=R[0][0]) if empty(V[0][0]) else None
    h = [x.replace('\n', ' ') for x in V[0]]; a = 1 if h[0] in ('번호', '순번', 'No', 'No.', '연번', 'NO') else 0
    if len(V) > 1 and len(h) > a + 1 and all(h) and not any(empty(x) for x in h):
        same = [(i, r, v) for i, (r, v) in enumerate(zip(R, V)) if i and len(v) == len(h)]
        lab = [(v[a].replace('\n', ' '), dict(zip(h[a + 1:], r[a + 1:]))) for _, r, v in same if v[a] and v[a] != '〃' and all(empty(x) for x in v[a + 1:]) and not MINE.search(v[a]) and v[a] not in skip]
        free = [r[0].parentNode for _, r, v in same if not any(v[a:])]
        if lab: return dict(종류='표', 열=h[a:], 줄=lab, 빈줄=[], T=T, 번호=a)
        if free and not any(MINE.search(x) for x in h): return dict(종류='표', 열=h[a:], 줄=[], 빈줄=free, T=T, 번호=a)
        return None
    lab = [(k, {'내용': c}) for k, c in pairs(f, T) if not MINE.search(k) and k not in skip]
    return dict(종류='표', 열=['구분', '내용'], 줄=lab, 빈줄=[], T=T, 번호=0) if lab else None
def slots(f, write=(), skip=()):
    """[자리]. 제목 아래의 빈칸과, write에 적은 이름의 칸"""
    E = f.blocks(); K = [kind(f, e) for e in E]; order = list(dict.fromkeys(k for k in K if k is not None)); H = [i for i, k in enumerate(K) if k is not None]; out = []; seen = collections.Counter()
    def add(k, **o): seen[k] += 1; out.append(dict(이름=k if seen[k] == 1 else f'{k} ({seen[k]})', **o))
    for e in E[:H[0] if H else len(E)]:
        if e.nodeName == f.n['tbl']:
            for k, c in pairs(f, e):
                if k in write: add(k, 종류='상자', 칸=c)
    for i, j in zip(H, H[1:] + [len(E)]):
        k = strip(f.text(E[i])); sec = E[i + 1:j]; T = [e for e in sec if e.nodeName == f.n['tbl']]; P = [e for e in sec if e.nodeName == f.n['p'] and f.text(e).strip()]
        found = [t for t in (table(f, e, skip) for e in T) if t]
        for t in found: add(k, **t)
        if T or any(not GUIDE.match(f.text(p)) for p in P) or MINE.search(k): continue
        if j < len(E) and order.index(K[j]) > order.index(K[i]) and not P: continue        # 아래에 더 작은 제목이 있는 큰 제목
        add(k, 종류='글', 앞=(P or [E[i]])[-1], 모양=E[i])
    return out
def fill(f, slots, items):
    """slots에 items의 글을 넣는다"""
    for s in slots:
        o = items.get(s['이름'])
        if not o: continue
        if s['종류'] == '글':
            at = s['앞']
            for l in filter(None, o.get('글', '').split('\n')): at = after(at, f.copy(s['모양'], l))
        elif s['종류'] == '상자': o.get('글') and f.put(s['칸'], o['글'])
        elif s['줄']:
            D = {r['이름']: r['칸'] for r in o.get('표', [])}
            for l, C in s['줄']:
                for k, c in C.items(): D.get(l, {}).get(k) and f.put(c, D[l][k])
        else:
            T, L, R = s['T'], s['빈줄'], [r for r in o.get('표', []) if r['칸']]
            if not R: continue
            while len(L) < len(R): after(L[-1], L[-1].cloneNode(True)); L.append(L[-1].nextSibling); f.count(T)
            for n, (tr, r) in enumerate(zip(L, R), 1):
                C = kids(tr, f.n['tc']); no = s['번호']
                if no: f.write(C[0].getElementsByTagName(f.n['p'])[0], str(n))
                for c, x in zip(C[no:], [r['이름']] + [r['칸'].get(k, '') for k in s['열'][1:]]): x and f.put(c, x)
            for tr in L[len(R):]: f.del_row(T, tr)
