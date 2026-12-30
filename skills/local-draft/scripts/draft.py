#!/usr/bin/env python3
"""양식(docx, hwpx)의 빈칸을 로컬 모델로 채운다. 문제 있는 칸만 짧게 출력한다.

  draft.py setup --url http://127.0.0.1:11434 --model 이름     모델 서버를 확인하고 저장
  draft.py scan 양식                                           쓸 자리 보기
  draft.py cells 양식 [표 번호 ...]                            칸 번호(표.줄.칸)와 적힌 글 보기
  draft.py set 양식 결과 --cell "3.2.4=1,200,000" [--cells 파일] [--set ...] [--check ...]    모델 없이 정해진 값만 넣기
               ("1.2.1:바꿀 글=새 글"은 칸의 일부만 바꾼다)
  draft.py make 양식 결과 --idea "한 문장" --memo 메모.md [--src 자료 ...] [--set "작품명=..."] [--check "대학생"]
                [--write "제안 배경"] [--only "항목"]
  draft.py fill 양식 결과                                      결과.json을 고친 뒤 문서만 다시 만들기
  draft.py test                                                자체 점검 (모델 필요 없음)"""
import argparse, collections, concurrent.futures as cf, contextlib, difflib, json, os, re, subprocess, sys, time, urllib.error, urllib.request
from pathlib import Path
sys.dont_write_bytecode = True; sys.path.insert(0, str(Path(__file__).parent))
import form

CONF = Path(os.environ.get('LOCAL_DRAFT_CONFIG', Path.home() / '.config/local-draft.json'))
SYS = '너는 보고서와 기획서를 쓰는 도우미다. 주어진 소개와 근거만 사용해 요청한 부분을 한국어로 쓴다. 근거에 없는 수치나 출처는 쓰지 않는다. 근거가 영어여도 한국어로 쓴다.'
TONE = '문체: 차분하고 객관적인 국문 보고서체로 쓴다. 과장, 감탄, 비유, 구어체, 독자에게 말을 거는 표현을 쓰지 않는다. 풀어 쓸 수 있는 말은 한국어로 쓰고, 고유한 이름과 널리 쓰는 약어만 영문으로 둔다.\n'
STYLE = '형식: 완성된 문장 3~6개를 한 줄에 하나씩 쓴다. 모든 문장은 "~다."로 끝낸다. 제목, 번호, 기호, 소제목은 쓰지 않는다. 이 항목이 묻는 것에만 답한다.\n' + TONE
PICK = '너는 자료에서 근거를 찾는 도우미다. 요청한 항목을 쓰는 데 직접 필요한 줄의 번호만 고른다. 맞는 줄이 없으면 빈 목록을 낸다. JSON만 낸다.'
JUDGE = '너는 사실 확인 담당자다. 근거와 글의 문장을 견주어, 근거에 없는 사실을 말하거나 근거와 어긋나는 문장의 번호만 고른다. 말만 바꾼 것과 앞 내용을 이어 주는 말은 고르지 않는다. 없으면 빈 목록을 낸다. JSON만 낸다.'
NAMES = '너는 표의 뼈대를 짜는 도우미다. 짧은 명사구만 쓴다. JSON만 낸다.'
NONE, SAME = '자료에 근거 없음, 비워 둠', '앞줄과 거의 같은 내용'
text = lambda n: dict(type='string', minLength=2, maxLength=n)
arr = lambda it, lo, hi: dict(type='array', items=it, minItems=lo, maxItems=hi)
alike = lambda a, b, r: difflib.SequenceMatcher(None, a, b).ratio() > r
bullet = lambda L: '\n'.join('* ' + x for x in L)

# ---------- 자료 읽기 ----------
def source(paths):
    """자료를 한 줄에 한 사실로 나눈다. 표는 '열: 값'으로 풀어 준다"""
    L = []
    for f in map(str, paths):
        if Path(f).suffix.lower() in ('.docx', '.hwpx', '.hwp'):
            d = form.Form(f); raw = []
            for e in d.blocks():
                if e.nodeName == d.n['p']: raw.append(d.text(e))
                else:
                    V = [[d.cell(c).replace('\n', ' ') for c in r] for r in d.rows(e)]
                    raw += [x for v in V for c in v for x in [c]] if len(V) == 1 else ['| ' + ' | '.join(v) + ' |' for v in V] + ['']
        elif Path(f).suffix.lower() in ('.md', '.txt', '.csv', ''): raw = Path(f).read_text(encoding='utf-8').splitlines()
        else: sys.exit('자료는 md, txt, docx, hwpx만 된다: ' + f)
        head, sec, code = None, '', False
        for x in raw:
            x = x.strip()
            if x.startswith('```'): code = not code; continue
            if not x: head = None
            if code or not x or re.fullmatch(r'[-=*_ ]+', x): continue
            if x.startswith('|'):
                c = [re.sub(r'[`*]', '', y).strip() for y in x.strip('|').split('|')]
                if all(re.fullmatch(r':?-+:?', y) for y in c): continue
                if head is None: head = c; continue
                L.append((f'({sec}) ' if sec else '') + ', '.join(f'{a}: {b}' if a else b for a, b in zip(head, c) if b)); continue
            head = None; y = re.sub(r'[`*]|^#+ |^[-+·•] |^> ', '', x).strip()
            if x.startswith('#'): sec = form.strip(y); continue
            L += [s for s in re.split(r'(?<=[.다요])\s+(?=[가-힣A-Z])', y) if len(s) > 5] if len(y) > 160 else [y]
    return list(dict.fromkeys(x for x in L if x))

# ---------- 검사 ----------
NUM, ENG = r'\d[\d,]*(?:\.\d+)?', r'[A-Za-z][A-Za-z0-9+-]{1,}'
def bad(t, ev):
    """근거에 없는 수치와 영문 이름, 같은 줄 반복을 찾는다"""
    n = lambda s: {x.replace(',', '').rstrip('.') for x in re.findall(NUM, s)}; w = lambda s: {x.lower() for x in re.findall(ENG, s)}
    out = ['근거에 없는 수치 ' + x for x in sorted(n(t) - n(ev))] + ['근거에 없는 이름 ' + x for x in sorted(w(t) - w(ev) - {'ai'})]; s = [x.strip() for x in t.split('\n') if x.strip()]
    return out + ['같은 줄 반복'] * (len(set(s)) < len(s))
def clean(t):
    """번호, 기호, 소제목을 뺀다"""
    t = [re.sub(r'\*\*|`|^\s*#+\s*|^\*', '', re.sub(r'^\s*(?:[-·*•]\s*)?(?:\d+[.)]\s+|[①-⑳]\s*|[가-하][.)]\s+)?', '', x)).strip() for x in t.split('\n')]
    return '\n'.join(x for x in t if len(x) > 15 and not x.endswith(':'))
LOUD = re.compile(r'획기적|혁신적인|압도적|완벽(?:한|하게)|놀라운|최고의|최첨단|무궁무진|폭발적|게임 ?체인저|한 단계 (?:더 )?도약|[!~♥★]|(?:해|돼|거든|잖아)요|우리(?:는|의|가) |여러분')
def loud(t, ev): return [f'과장이나 구어체 "{x}"' for x in dict.fromkeys(m[0].strip() for m in LOUD.finditer(t)) if x not in ev]
polite = lambda t: bool(re.search(r'(?:니다|세요|어요|해요)[.\s]?(?=$|\n|\s)', t))

# ---------- 모델 ----------
@contextlib.contextmanager
def server(c):
    """c에 ssh와 start가 있으면 그 컴퓨터에서 서버를 켜고, 끝나면 끈다"""
    if not c.get('ssh'): yield c['url'].rstrip('/'); return
    port = int(c.get('port', 8099)); cmd = 'exec 3<&0; ( %s ) </dev/null & p=$!; { cat <&3; kill $p; } >/dev/null 2>&1 & wait $p' % c['start']        # 연결이 끊기면 서버도 끝나고, 서버가 죽으면 연결도 끝난다
    p = subprocess.Popen(['ssh', '-q', '-o', 'ConnectTimeout=10', '-o', 'ExitOnForwardFailure=yes', '-L', f'{port}:127.0.0.1:{port}', c['ssh'], cmd], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True); u = f'http://127.0.0.1:{port}'
    try:
        for _ in range(240):
            if p.poll() is not None: sys.exit('모델 서버가 켜지지 않았다: ' + ((p.stdout.read().strip().split('\n') or [''])[-1][:200] or 'ssh 연결과 start 명령을 확인할 것'))
            try: urllib.request.urlopen(u + '/v1/models', timeout=2); break
            except OSError: time.sleep(1)
        else: sys.exit('모델 서버가 4분 안에 켜지지 않았다')
        yield u
    finally:
        p.stdin.close()
        try: p.wait(20)
        except subprocess.TimeoutExpired: p.kill()
class Model:
    def __init__(s, u, name): s.u, s.name, s.inp, s.out = u, name, 0, 0
    def __call__(s, sys_, user, schema=None, seed=0, t=.7, n=900):
        key = schema and schema['type'] == 'array'; q = dict(model=s.name, messages=[dict(role='system', content=sys_), dict(role='user', content=user)], temperature=t, top_p=.95, seed=seed, max_tokens=n, reasoning_effort='none', chat_template_kwargs=dict(enable_thinking=False))
        if schema: q['response_format'] = dict(type='json_schema', json_schema=dict(name='o', strict=True, schema=dict(type='object', properties={'목록': schema}, required=['목록'], additionalProperties=False) if key else schema))
        try: r = json.load(urllib.request.urlopen(urllib.request.Request(s.u + '/v1/chat/completions', json.dumps(q).encode(), {'Content-Type': 'application/json'}), timeout=600))
        except urllib.error.HTTPError as e: sys.exit(f'모델 서버 오류 {e.code}: {e.read().decode(errors="replace")[:300]}')
        except OSError as e: sys.exit(f'모델 서버({s.u})에 연결하지 못했다: {e}')
        i = r.get('usage', {}); s.inp += i.get('prompt_tokens', 0); s.out += i.get('completion_tokens', 0)
        if 0 < i.get('prompt_tokens', 0) < len(user) / 6: sys.exit(f'모델 서버가 글을 잘라 읽었다({len(user):,}자 가운데 {i["prompt_tokens"]:,}토큰). 서버의 문맥 길이를 32768 이상으로 늘릴 것')
        a = re.sub(r'<think>.*?</think>', '', r['choices'][0]['message'].get('content') or '', flags=re.S).strip()
        if not schema: return a
        try: v = json.loads(re.sub(r'^```(?:json)?|```$', '', a).strip()); return (v['목록'] if isinstance(v, dict) else v) if key else {k: str(v[k]) for k in schema['required']}
        except (ValueError, KeyError, TypeError): return None

# ---------- 쓰기 ----------
def make(S, idea, memo, src, m, tries=3, workers=4):
    """자리마다 근거 줄을 고르고, 그 근거로만 여러 번 써서 문제가 가장 적은 것을 고른다"""
    src = memo + src; doc = f'자료 (0~{len(memo) - 1}번은 기획자가 직접 쓴 요점이므로 먼저 고른다):\n' + '\n'.join(f'{i}: {x}' for i, x in enumerate(src)) + f'\n\n아이디어: {idea}\n'; heads = [s['이름'] for s in S]
    def pick(what, hi=8):
        r = m(PICK, doc + f'항목: {what}\n이 항목을 쓰는 데 필요한 줄 번호를 중요한 순서로 최대 {hi}개 고른다.', arr(dict(type='integer', minimum=0, maximum=len(src) - 1), 0, hi), t=0) or []
        return [src[i] for i in dict.fromkeys(r) if isinstance(i, int) and 0 <= i < len(src)]
    def wrong(t, ev):
        L = [x for y in t.split('\n') for x in re.split(r'(?<=[.다요])\s+', y) if len(x) > 8]
        j = L and m(JUDGE, f'근거:\n* {idea}\n{bullet(ev)}\n\n글:\n' + '\n'.join(f'{i}: {x}' for i, x in enumerate(L)), arr(dict(type='integer', minimum=0, maximum=len(L) - 1), 0, len(L)), t=0) or []
        return [f'근거 확인 필요 "{L[i]}"' for i in dict.fromkeys(j) if isinstance(i, int) and 0 <= i < len(L)]
    def best(prompt, ev, cols=None):
        C = []; base = idea + '\n' + prompt + '\n'.join(ev)
        for sd in range(tries):
            a = m(SYS, prompt + '근거:\n' + bullet(ev), cols and dict(type='object', properties={k: text(160) for k in cols}, required=list(cols), additionalProperties=False), sd)
            a = a if cols or not a else clean(a)
            if not a: continue
            t = '\n'.join(a.values()) if cols else a; w = bad(t, base) + loud(t, base) + wrong(t, ev) + ['높임말'] * polite(t); C.append((len(w), -min(len(t), 400), sd, a, w))
        return min(C, key=lambda c: c[:3])[3:] if C else ({} if cols else '', ['모델이 답을 내지 못함'])
    hint = lambda g: f'양식의 안내(근거에 있는 내용이면 반드시 담는다): {g}\n' if g else ''
    def one(s):
        k = s['이름']; u = f'아이디어: {idea}\n쪽 제목: {k}\n'
        if s['종류'] != '표':
            ev = pick(k + (f' (안내: {s["안내"]})' if s.get('안내') else ''))
            if not ev: return dict(글='', 근거=[], 문제=[NONE])
            a, w = best(u + hint(s.get('안내')) + STYLE + '다른 항목에서 다룰 내용은 되풀이하지 않는다: ' + ', '.join(x for x in heads if x != k) + '\n', ev); return dict(글=a, 근거=ev, 문제=w)
        h, names = s['열'], [l for l, _ in s['줄']]
        if not names:
            ev = pick(f'{k} (표의 열: {", ".join(h)})', 12); n = len(s['빈줄'])
            for sd in range(tries if ev else 0):
                a = m(NAMES, f'{u}이 표의 열은 {", ".join(h)}이다. 이 가운데 첫 열 "{h[0]}" 아래에 들어갈 줄 이름을 정한다. 줄마다 다른 측면을 다루고, 2~15자의 명사구로 쓴다. 열 이름({", ".join(h)}), 문장, 설명, 사용자 이름은 넣지 않는다.\n좋은 예(다른 주제): 비교표 "처리 속도, 필요한 장비, 오류 확인" / 기술표 "음성 인식, 문서 요약" / 제약표 "학습 데이터 부족, 인터넷 연결" / 데이터표 "기상청 관측 자료"\n근거:\n{bullet(ev)}', arr(text(30), min(2, n), max(3, min(5, n))), sd, t=.7 if sd else 0) or []
                names = list(dict.fromkeys(x.strip() for x in a if isinstance(x, str) and len(x) < 28 and x.strip() not in h and not re.search(r'[”"{}]', x)))
                if len(names) >= min(2, n): break
            if not names: return dict(표=[], 근거=[], 문제=[NONE])
        R = []
        for l in names:       # 한 번에 쓰면 칸이 섞이고, 따로 쓰면 되풀이하므로 앞줄을 보여 주며 한 줄씩 쓴다
            ev = pick(f'{k} 표의 "{l}" 줄 ({(s.get("안내") or {}).get(l) or ", ".join(h[1:])})', 5)
            if not ev: R.append(dict(이름=l, 칸={}, 근거=[], 문제=[NONE])); continue
            done = '\n'.join('- ' + x['이름'] + ': ' + ' / '.join(x['칸'].values()) for x in R if x['칸'])
            a, w = best(u + hint((s.get('안내') or {}).get(l)) + f'형식: 표의 한 줄. {h[0]}: {l}. {", ".join(h[1:])} 칸을 각각 짧은 한 문장으로 쓰고 "~다."로 끝낸다. 이 줄에만 맞는 내용을 쓴다.\n{TONE}표의 줄: {", ".join(names)}\n' + (f'이미 쓴 줄(되풀이하지 않고 이어지게 쓴다):\n{done}\n' if done else ''), ev, h[1:])
            a = {x: re.sub(r'^[-·\s]*' + re.escape(l) + r'\s*:\s*', '', y).strip() for x, y in a.items()}
            if any(alike(' '.join(a.values()), ' '.join(y['칸'].values()), .7) for y in R if y['칸']): w = w + [SAME]
            R.append(dict(이름=l, 칸=a, 근거=ev, 문제=w))
        return dict(표=R if s['줄'] else [x for x in R if SAME not in x['문제']])        # 줄 이름을 모델이 정한 표는 겹치는 줄을 뺀다
    with cf.ThreadPoolExecutor(workers) as ex: O = dict(zip(heads, ex.map(one, S)))
    return O
def overlap(O):
    """서로 다른 항목에 거의 같은 문장이 있으면 알린다"""
    seen = {}
    for k, o in O.items():
        if '글' not in o: continue
        o['문제'] = [w for w in o['문제'] if '겹치는 문장' not in w]
        for l in filter(None, o['글'].split('\n')):
            z = next((v for t, v in seen.items() if v != k and alike(t, l, .85)), None); w = f'"{z}" 항목과 겹치는 문장 있음'
            if z and w not in o['문제']: o['문제'].append(w)
            seen.setdefault(l, k)
def report(O):
    n = ok = 0
    for k, o in O.items():
        for x in (o['표'] if o.get('표') else [o]):
            n += 1
            if not x.get('문제'): ok += 1; continue
            print('- ' + k + (' > ' + x['이름'] if '이름' in x else '') + ': ' + ', '.join(x['문제']))
    print(f'자동 검사 통과 {ok}/{n}칸. 뜻이 맞는지는 검사하지 않으므로 글을 읽어 확인할 것')

def test():
    """모델 없이 양식 읽기, 검사, 채우기, 모델 서버와 주고받기를 확인한다"""
    import http.server, tempfile, threading, zipfile
    W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'; p = lambda t: '<w:p><w:r><w:rPr><w:b/><w:color w:val="0059FF"/></w:rPr><w:t>%s</w:t></w:r></w:p>' % t if t else '<w:p/>'
    tb = lambda R: '<w:tbl>' + ''.join('<w:tr>' + ''.join('<w:tc>' + p(c) + '</w:tc>' for c in r) + '</w:tr>' for r in R) + '</w:tbl>'
    hp = lambda t: '<hp:p paraPrIDRef="0"><hp:run charPrIDRef="1">%s</hp:run><hp:linesegarray/></hp:p>' % ('<hp:t>' + t + '</hp:t>' if t else '')
    ht = lambda R: '<hp:p paraPrIDRef="0"><hp:run charPrIDRef="1"><hp:tbl rowCnt="%d">' % len(R) + ''.join('<hp:tr>' + ''.join('<hp:tc><hp:subList>' + hp(c) + '</hp:subList><hp:cellAddr colAddr="%d" rowAddr="%d"/></hp:tc>' % (j, i) for j, c in enumerate(r)) + '</hp:tr>' for i, r in enumerate(R)) + '</hp:tbl></hp:run></hp:p>'
    body = lambda P, T: T([['작품명', ''], ['참가 부문', '□ 대학생 □ 일반'], ['제안 배경', '']]) + P('1. 개요') + P('가. 문제') + P('나. 이유') + P('2. 효과') + T([['구분', '내용'], ['편익', ''], ['확산', '이미 적힌 글'], ['성명', '']]) + P('3. 데이터') + T([['번호', '데이터명', '출처'], ['', '', ''], ['', '', ''], ['', '', '']]) + P('4. 접목방안') + T([['※ 작성요령: 자세히']]) + P('5. 적힌 항목') + P('이미 쓴 글이다.')
    with tempfile.TemporaryDirectory() as D:
        D = Path(D)
        with zipfile.ZipFile(D / 'a.docx', 'w') as z: z.writestr('word/document.xml', f'<w:document {W}><w:body>{body(p, tb)}<w:sectPr/></w:body></w:document>')
        with zipfile.ZipFile(D / 'a.hwpx', 'w') as z:
            z.writestr('mimetype', 'application/hwp+zip'); z.writestr('Contents/section0.xml', f'<hs:sec xmlns:hs="s" xmlns:hp="p">{body(hp, ht)}</hs:sec>'); z.writestr('Contents/header.xml', '<hh:head xmlns:hh="h"><hh:charProperties itemCnt="2"><hh:charPr id="0"/><hh:charPr id="1" textColor="#0059FF"><hh:italic/><hh:bold/></hh:charPr></hh:charProperties></hh:head>')
        ask = []
        class Fake(http.server.BaseHTTPRequestHandler):
            def log_message(s, *a): pass
            def do_POST(s):
                q = json.loads(s.rfile.read(int(s.headers['Content-Length']))); u = q['messages'][1]['content']; ask.append(u); sy = q['messages'][0]['content']; f = q.get('response_format')
                a = json.dumps({'목록': [0]} if sy == PICK else {'목록': []} if sy == JUDGE else {'목록': ['데이터명', '가 자료', '나 자료']} if sy == NAMES else {k: '공공 저장소에서 받는다.' if '표의 한 줄. 데이터명: 가' in u else k + ' 칸에는 직접 모은 기록을 쓴다.' for k in f['json_schema']['schema']['required']}) if f else '## 소제목\n1. 모델이 이 항목에 쓴 첫 문장이다.\n- 두 번째로 이어서 쓴 문장이다.'
                b = json.dumps(dict(choices=[dict(message=dict(content=a))], usage=dict(prompt_tokens=len(u), completion_tokens=9))).encode(); s.send_response(200); s.end_headers(); s.wfile.write(b)
        H = http.server.ThreadingHTTPServer(('127.0.0.1', 0), Fake); threading.Thread(target=H.serve_forever, daemon=True).start(); m = Model(f'http://127.0.0.1:{H.server_port}', 'x')
        for e in ('docx', 'hwpx'):
            f = form.Form(D / f'a.{e}'); S = form.slots(f, ['제안 배경']); assert [(s['이름'], s['종류']) for s in S] == [('제안 배경', '상자'), ('문제', '글'), ('이유', '글'), ('효과', '표'), ('데이터', '표'), ('접목방안', '상자')], S
            assert [l for l, _ in S[3]['줄']] == ['편익'] and len(S[4]['빈줄']) == 3; O = make(S, '아이디어', ['요점'], [], m); overlap(O); assert '겹치는 문장' in O['이유']['문제'][0]
            assert S[5]['안내'] == '작성요령: 자세히' and any('양식의 안내' in x and '작성요령: 자세히' in x for x in ask); form.fill(f, S, O); basics(f, {'작품명': '이름'}, ['대학생']); f.save(D / f'b.{e}'); g = form.Form(D / f'b.{e}'); B = g.blocks(); X = [g.text(x) if x.nodeName == g.n['p'] else [[g.cell(c) for c in r] for r in g.rows(x)] for x in B]
            assert X[0][0] == ['작품명', '이름'] and X[0][1][1] == '■ 대학생 □ 일반' and X[0][2][1].count('\n') == 1, X[0]
            assert X[2:5] == ['가. 문제', '모델이 이 항목에 쓴 첫 문장이다.', '두 번째로 이어서 쓴 문장이다.'], X
            assert X[9][1][1] == '내용 칸에는 직접 모은 기록을 쓴다.' and X[9][2:] == [['확산', '이미 적힌 글'], ['성명', '']], X[9]
            assert X[11] == [['번호', '데이터명', '출처'], ['1', '가 자료', '공공 저장소에서 받는다.'], ['2', '나 자료', '출처 칸에는 직접 모은 기록을 쓴다.']], X[11]
            assert X[13][0][0].startswith('※ 작성요령: 자세히\n모델이') and X[-1] == '이미 쓴 글이다.', X[13]
            g.replace(g.at('2.2.2'), '1,200\n둘째'); assert g.cell(g.at('2.2.2')) == '1,200\n둘째' and g.cell(g.at('2.3.2')) == '이미 적힌 글'
            g.swap(g.at('2.3.2'), '적힌', '바뀐'); assert g.cell(g.at('2.3.2')) == '이미 바뀐 글'
            if e == 'hwpx':
                r = B[3].getElementsByTagName('hp:run')[0]; n = g.x['Contents/header.xml'].getElementsByTagName('hh:charPr')[2]; assert n.getAttribute('textColor') == '#000000' and not n.childNodes and r.getAttribute('charPrIDRef') == '2' and B[11].getAttribute('rowCnt') == '3' and not B[3].getElementsByTagName('hp:linesegarray')
            (D / 'v.txt').write_text('# 값\n2.2.2=1,200\n2.3.2:적힌=바뀐\n', encoding='utf-8'); r = subprocess.run([sys.executable, __file__, 'set', str(D / f'a.{e}'), str(D / f'c.{e}'), '--cells', str(D / 'v.txt'), '--set', '작품명=이름'], capture_output=True, text=True); g = form.Form(D / f'c.{e}'); assert [g.cell(g.at(k)) for k in ('1.1.2', '2.2.2', '2.3.2')] == ['이름', '1,200', '이미 바뀐 글'], r.stderr
            f = form.Form(D / f'a.{e}'); f.replace(f.at('0.8'), 'ㅇ 주요 내용(자세히):'); f.write(f.at('0.3'), ' ㅇ '); S = form.slots(f, ['주요 내용']); assert next(s for s in S if s['이름'] == '주요 내용')['안내'] == '자세히'
            form.fill(f, S, {'주요 내용': dict(글='가나'), '문제': dict(글='다라\n마바')}); L = [f.text(p) for p in f.body()]; assert L == ['1. 개요', '가. 문제', ' ㅇ 다라', ' ㅇ 마바', '2. 효과', '3. 데이터', '4. 접목방안', '5. 적힌 항목', 'ㅇ 주요 내용(자세히):', '  - 가나'], L; f.replace(f.at('0.1'), '\f1. 개요'); assert f.text(f.at('0.1')) == '1. 개요' and (f.at('0.1').getAttribute('pageBreak') == '1' or f.at('0.1').getElementsByTagName('w:pageBreakBefore'))
        H.shutdown()
    assert form.mine('담 당 자') and form.mine('작성일자') and not form.mine('일자리 창출') and not form.mine('대표 기능') and form.norm('대  회 명') == '대회명' and not form.label('ㅇ ㅇ ㅇ')
    assert bad('정확도 91.5%를 YOLO로 얻는다', '정확도 90%') == ['근거에 없는 수치 91.5', '근거에 없는 이름 yolo'] and not bad('1,000개를 센다', '1000개')
    assert loud('획기적인 서비스다!', '') == ['과장이나 구어체 "획기적"', '과장이나 구어체 "!"'] and not loud('정확도는 90~95%이며 필요한 서비스다.', '90~95%')
    assert clean('다. 이 서비스는 대학생이 쓰는 도구다.\n## 제목\n1. 짧은 메모를 넣으면 초안을 쓴다.') == '이 서비스는 대학생이 쓰는 도구다.\n짧은 메모를 넣으면 초안을 쓴다.'
    print('자체 점검 통과')
def basics(f, sets, checks):
    """이름이 같은 칸에 값을 넣고 □를 ■로 바꾼다. 못 찾은 것을 돌려준다"""
    miss = [k for k in sets if k not in {a for e in f.blocks() if e.nodeName == f.n['tbl'] for a, _ in form.pairs(f, e)}]
    for e in f.blocks():
        if e.nodeName == f.n['tbl']:
            for k, c in form.pairs(f, e): k in sets and f.put(c, sets[k])
    return miss + ['□ ' + x for x in checks if not f.check(x)]

def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter); q = p.add_subparsers(dest='c', required=True); q.add_parser('test'); q.add_parser('scan').add_argument('form')
    x = q.add_parser('setup'); [x.add_argument('--' + k) for k in ('url', 'model', 'ssh', 'start', 'port')]
    x = q.add_parser('cells'); x.add_argument('form'); x.add_argument('n', nargs='*', type=int)
    for c in ('make', 'fill', 'set'):
        x = q.add_parser(c); x.add_argument('form'); x.add_argument('out')
        if c == 'make': x.add_argument('--idea', required=True); x.add_argument('--memo', required=True); x.add_argument('--src', nargs='*', default=[]); 
        if c != 'fill': x.add_argument('--cells', default='', help='한 줄에 하나씩 "표.줄.칸=값"(표 밖의 글은 "0.줄=값")을 적은 파일. 줄바꿈은 \\n, 새 쪽에서 시작하려면 값 앞에 \\f'); [x.add_argument('--' + k, action='append', default=[]) for k in ('set', 'check', 'cell') + (('write', 'only') if c == 'make' else ())]
    a = p.parse_args()
    if a.c == 'test': return test()
    if a.c == 'setup':
        c = {k: v for k, v in vars(a).items() if v and k != 'c'}
        if not (c.get('url') or (c.get('ssh') and c.get('start'))): sys.exit('--url 또는 --ssh와 --start가 필요하다')
        if c.get('url'): c['url'] = re.sub(r'/v1/?$', '', c['url'])
        with server(c) as u:
            try: M = [x['id'] for x in json.load(urllib.request.urlopen(u + '/v1/models', timeout=20))['data']]
            except (OSError, ValueError, KeyError) as e: sys.exit(f'모델 서버({u})에 연결하지 못했다: {e}')
            if not c.get('model'): c['model'] = M[0] if len(M) == 1 else sys.exit('--model을 고를 것: ' + ', '.join(M))
            r = Model(u, c['model'])(PICK, '자료:\n0: 하늘은 파랗다\n1: 이 서비스는 대학생이 쓴다\n\n항목: 사용자\n줄 번호를 고른다.', arr(dict(type='integer', minimum=0, maximum=1), 0, 2), t=0)
        if r is None: sys.exit('이 서버나 모델은 정해진 JSON 형식으로 답하지 못한다. 다른 모델을 고를 것')
        CONF.parent.mkdir(parents=True, exist_ok=True); CONF.write_text(json.dumps(c, ensure_ascii=False, indent=1), encoding='utf-8'); print('저장:', CONF, '| 모델:', c['model']); return
    f = form.Form(a.form)
    if a.c == 'cells':
        if not a.n or 0 in a.n: print('[표 밖의 글]', *(f'  0.{i} {f.text(p).strip()[:60]}' for i, p in enumerate(f.body(), 1)), sep='\n')
        for i, T in enumerate(f.tables(), 1):
            if a.n and i not in a.n: continue
            print(f'[표 {i}]')
            for j, r in enumerate(f.rows(T), 1): print('  ' + ' | '.join(f'{i}.{j}.{k} ' + (' '.join(f.text(p).strip() for p in f.own(c)).strip()[:40] or '_') for k, c in enumerate(r, 1)))
        return
    if a.c == 'scan':
        T = [k for e in f.blocks() if e.nodeName == f.n['tbl'] for k, _ in form.pairs(f, e)]; S = form.slots(f); used = {l for s in S for l, _ in s.get('줄', [])}
        if B := [k for k in dict.fromkeys(T) if k not in used]: print('직접 넣을 칸(--set) 또는 모델이 쓸 칸(--write):', ', '.join(B))
        for s in S: print(s['종류'], '|', s['이름'], *(['|', ', '.join(s['열']), '|', '줄: ' + ', '.join(l for l, _ in s['줄']) if s['줄'] else f'빈 줄 {len(s["빈줄"])}개'] if s['종류'] == '표' else []))
        return S or B or print('쓸 자리를 찾지 못했다. 제목이 1., 가., □ 같은 기호나 워드 제목 스타일로 되어 있는지 볼 것')
    out = Path(a.out); J = out.with_suffix('.json')
    if out.resolve() == Path(a.form).resolve(): sys.exit('양식 파일에는 덮어쓰지 않는다')
    if out.suffix.lower() != f.ext: sys.exit(f'결과 파일도 {f.ext}로 끝나야 한다')
    old = json.loads(J.read_text(encoding='utf-8')) if a.c in ('set', 'make') and J.exists() else {}       # set으로 넣어 둔 값을 make가 이어받는다
    if a.c == 'fill': cells = json.loads(J.read_text(encoding='utf-8')).get('칸', {})
    else: cells = {**old.get('칸', {}), **dict(x.split('=', 1) for x in ([y.strip().replace('\\n', '\n').replace('\\f', '\f') for y in Path(a.cells).read_text(encoding='utf-8').split('\n') if re.match(r'\s*\d+\.\d+(\.\d+)?[=:]', y)] if a.cells else []) + a.cell)}
    for c, (_, d, was), v in [(f.at(k.split(':', 1)[0]), k.partition(':'), v) for k, v in cells.items()]: f.swap(c, was, v) if d else f.replace(c, v)       # 줄을 늘리기 전에 넣어야 번호가 맞는다
    if a.c == 'set': O = dict(old, 기본={**old.get('기본', {}), **dict(x.split('=', 1) for x in a.set)}, 체크=old.get('체크', []) + a.check, 칸=cells); O.setdefault('쓸칸', []); O.setdefault('항목', {}); O.setdefault('사용량', {}); J.write_text(json.dumps(O, ensure_ascii=False, indent=1), encoding='utf-8')
    if a.c == 'make':
        if not CONF.exists(): sys.exit('모델 서버가 정해지지 않았다. 먼저 setup을 실행할 것')
        c = json.loads(CONF.read_text(encoding='utf-8')); sets = dict(x.split('=', 1) for x in a.set)
        S = form.slots(f, a.write or old.get('쓸칸', []), sets); names = [s['이름'] for s in S]; todo = [s for s in S if not a.only or s['이름'] in a.only]
        if lost := [k for k in a.only + a.write if k not in names]: sys.exit('양식에 없는 이름: ' + ', '.join(lost))
        if not todo: sys.exit('쓸 자리가 없다. scan으로 확인할 것')
        memo, src = source([a.memo]), source(a.src); n = sum(map(len, memo + src))
        if n > 30000: sys.exit(f'자료가 너무 길다({n:,}자). 30,000자 아래로 필요한 파일만 넣을 것')
        t0 = time.time()
        with server(c) as u: m = Model(u, c.get('model', '')); N = make(todo, a.idea, memo, src, m)
        O = dict(기본={**old.get('기본', {}), **sets}, 체크=old.get('체크', []) + a.check, 칸=cells, 쓸칸=a.write or old.get('쓸칸', []), 항목={k: N.get(k) or old['항목'][k] for k in names if N.get(k) or old.get('항목', {}).get(k)}, 사용량=dict(로컬_입력=m.inp, 로컬_출력=m.out, 초=round(time.time() - t0)))
        J.write_text(json.dumps(O, ensure_ascii=False, indent=1), encoding='utf-8')
    O = json.loads(J.read_text(encoding='utf-8')); form.fill(f, form.slots(f, O['쓸칸'], O['기본']), O['항목'])
    if miss := basics(f, O['기본'], O['체크']): print('양식에서 못 찾음:', ', '.join(miss))
    f.save(out); overlap(O['항목']); O['항목'] and report(O['항목']); print('저장:', out, '| 고칠 글:', J, '|', O['사용량'])
if __name__ == '__main__': main()
