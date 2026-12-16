"""hr-risk — 퇴직 위험 분류 (PLAN.md 2026-12-07 기준, prompt3 설정 반영)

표준 라이브러리만 씀(pandas · openpyxl 없이 동작). 설정은 hr-risk/설정.json, 실행 옵션이 우선.
  python hr-risk/scripts/hr_risk.py --input docs/HR.xlsx --asof 2026-04-30
옵션
  --period 90일·180일·270일·1년·전체·기간비교   --type 자발·전체
  --leave 포함·제외(휴직자)   --criteria 고정·분기검토·자동   --criteria-file 기준.json
  --switch 묻기·자동·끔(검증 미통과 때 B·C 전환)   --method A·B·C(등급 방식)
  --keep 1·2·3(보관)   --root 결과 폴더   --confirm-delete(보관 정리 삭제 실행)
  --share 공유.json   --hi --mid --off --org-hi --org-mid   --train 지난 데이터   --prev 지난달 폴더
"""
import argparse, collections as C, csv, datetime as dt, math, os, random, re, statistics as st, sys, zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

sys.stdout.reconfigure(encoding='utf-8'); sys.stderr.reconfigure(encoding='utf-8')
NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
M = '{%s}' % NS['m']
REQUIRED = ['v_employees_current', 'v_attendance_monthly', 'hr_compensation_history', 'hr_performance_reviews']
PERIODS = {'90일': 90, '180일': 180, '270일': 270, '1년': 365, '전체': None}
CRITERIA = ['근속', '평가', '야근', '인상률', 'NPS', '승진', '직급']
RATING = {'S': 5, 'A': 4, 'B': 3, 'C': 2, 'D': 1}
ACTION = {'근속': '경력 경로 · 역할 재설계 면담', '평가': '성장 면담 · 피드백', '야근': '업무량 조정 · 인력 재배치',
          '인상률': '보상 검토(다음 보상 회의)', 'NPS': '팀 펄스 재설문 · 팀장 코칭', '승진': '승진 요건 문서 안내 · 성장 면담',
          '직급': '역할 확대 · 경력 면담', '계약': '재계약 여부 미리 논의', '설문': '팀 펄스 재설문 · 팀장 코칭', '근태': '업무량 · 근무 여건 확인'}
EXCLUDED = '이름 · 사번 · 생년월일 · 거주지(개인정보) / 성별 · 결혼 · 나이 · 학력(차별 소지) / 병가 사용 내역(건강 정보) · 설문 미응답 여부(응답하지 않을 자유) / 국적 · 근무형태 등 값이 하나뿐인 컬럼'
# 점수 입력에 쓰면 안 되는 민감 속성 — 지표 이름 · 기준 파일에 이 말이 들어가면 멈춘다
SENSITIVE = ('병가', '미응답', '성별', '결혼', '나이', '생년', '학력', '거주', '이름', '사번')
SCORE_NOTE = "점수와 등급은 퇴사 확률이 아니라 HR이 먼저 확인할 순서입니다. '상'은 먼저 살펴볼 사람이지 곧 떠날 사람이라는 뜻이 아닙니다."
RETAIN_NOTE = '꼭 붙잡아야 할 사람(핵심 인재 · 유지 우선순위)은 HR이 따로 정합니다. 위험 점수에 섞지 않았습니다.'
# 시점 점검: (시트, 날짜 컬럼, 점수에 쓰는지)
DATED = [('v_attendance_monthly', 'pay_month', '씀'), ('hr_compensation_history', 'effective_from', '씀'), ('hr_performance_reviews', 'finalized_at', '씀'),
         ('hr_promotion_reviews', 'decided_at', '씀'), ('hr_personnel_actions', 'effective_date', '승진만 씀(퇴사 발령은 안 씀)'), ('hr_leave_requests', 'requested_at', '씀'),
         ('hr_training_enrollments', 'completed_at', '씀'), ('hr_oncall_shifts', 'week_start', '씀'), ('hr_surveys', 'closed_at', '씀'), ('퇴사라벨', 'left_date', '안 씀(점검에만)')]


# ---------------- 읽기 ----------------
def read_xlsx(path):
    z = zipfile.ZipFile(path)
    ss = [''.join(t.text or '' for t in si.iter(M + 't')) for si in ET.fromstring(z.read('xl/sharedStrings.xml')).findall('m:si', NS)] if 'xl/sharedStrings.xml' in z.namelist() else []
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    rels = {r.get('Id'): r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    def colno(ref):
        n = 0
        for ch in re.match(r'[A-Z]+', ref).group(): n = n * 26 + ord(ch) - 64
        return n - 1
    out = {}
    for sh in wb.find('m:sheets', NS):
        p = 'xl/' + rels[sh.get('{%s}id' % NS['r'])].lstrip('/').replace('xl/', '')
        rows = []
        for r in ET.fromstring(z.read(p)).iter(M + 'row'):
            d = {}
            for c in r.findall('m:c', NS):
                v = c.find('m:v', NS); t = c.get('t')
                if t == 'inlineStr': val = ''.join(x.text or '' for x in c.iter(M + 't'))
                elif v is None: continue
                elif t == 's': val = ss[int(v.text)]
                elif t in ('str', 'b', 'e'): val = v.text
                else:
                    f = float(v.text); val = int(f) if f.is_integer() else f
                d[colno(c.get('r'))] = val
            rows.append(d)
        rows = [r for r in rows if r]
        if not rows: out[sh.get('name')] = []; continue
        w = max(max(r) for r in rows) + 1; h = [rows[0].get(i) for i in range(w)]
        out[sh.get('name')] = [{h[i]: r.get(i) for i in range(w) if h[i] is not None} for r in rows[1:]]
    return out

def read_csv_dir(path):
    out = {}
    for f in os.listdir(path):
        if f.lower().endswith('.csv'):
            with open(os.path.join(path, f), encoding='utf-8-sig', newline='') as fh:
                rows = []
                for r in csv.DictReader(fh):
                    for k, v in r.items():
                        if v == '': r[k] = None; continue
                        try: f_ = float(v); r[k] = int(f_) if f_.is_integer() and not re.match(r'^0\d', v) and not k.endswith('_id') else (v if k.endswith('_id') else f_)
                        except ValueError: pass
                    rows.append(r)
                out[f[:-4]] = rows
    return out

def load(path):
    return read_csv_dir(path) if os.path.isdir(path) else read_xlsx(path)

def todate(v):
    if v in (None, ''): return None
    if isinstance(v, (int, float)): return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    s = str(v)[:10]
    try: return dt.date.fromisoformat(s)
    except ValueError:
        try: return dt.date.fromisoformat(s[:7] + '-01')
        except ValueError: return None

def num(v):
    try: return float(v) if v not in (None, '') else None
    except (TypeError, ValueError): return None


# ---------------- 라벨 ----------------
def observation(X, asof):
    lab = X.get('퇴사라벨') or []
    meta = {r.get('항목'): r.get('내용') for r in X.get('개요', [])}
    end = todate(lab[0].get('observed_until')) if lab else todate(meta.get('관측 종료일'))
    return (end - asof).days if end else None

def labels(X, asof, days, kind):
    lab = X.get('퇴사라벨') or []
    if not lab: return None
    y = {}
    for r in lab:
        d = todate(r.get('left_date')); t = r.get('left_type') or ''
        ok = d is not None and (days is None or (d - asof).days <= days) and (kind == '전체' or t.startswith('자발'))
        y[str(r['employee_id'])] = 1 if ok else 0
    return y


# 근거 점수 기준 7개 — 결과 엑셀 '근거 값' 시트의 열 이름. make_dashboard 점수표(dash_data.RULES)와 이름이 같아야 한다.
WHY_AXES = ('직급', '근속연수', '인상률', 'NPS', '최근 평가', '승진 보류', '야근 3개월')


# ---------------- 지표 ----------------
def features(X, asof):
    E = {str(r['employee_id']): dict(r) for r in X['v_employees_current']}
    am = asof.strftime('%Y-%m')
    def since(d, days): return d is not None and asof - dt.timedelta(days=days) < d <= asof
    att = C.defaultdict(list)
    for r in X['v_attendance_monthly']:
        if str(r['pay_month'])[:7] <= am: att[str(r['employee_id'])].append(r)
    comp = C.defaultdict(list)
    for r in X['hr_compensation_history']:
        if (todate(r.get('effective_from')) or asof + dt.timedelta(1)) <= asof: comp[str(r['employee_id'])].append(r)
    perf = C.defaultdict(list)
    for r in X['hr_performance_reviews']:
        if (todate(r.get('finalized_at')) or asof + dt.timedelta(1)) <= asof: perf[str(r['employee_id'])].append(r)
    promo = C.Counter(str(r['employee_id']) for r in X.get('hr_promotion_reviews', []) if r.get('result') == '보류' and (todate(r.get('decided_at')) or asof + dt.timedelta(1)) <= asof)
    lastpromo = {}
    for r in X.get('hr_personnel_actions', []):
        d = todate(r.get('effective_date'))
        if r.get('action_type') == '승진' and d and d <= asof: lastpromo[str(r['employee_id'])] = max(d, lastpromo.get(str(r['employee_id']), d))
    leave = C.Counter(str(r['employee_id']) for r in X.get('hr_leave_requests', []) if r.get('status') in ('반려', '취소') and since(todate(r.get('requested_at')), 365))
    train = C.Counter()
    for r in X.get('hr_training_enrollments', []):
        if since(todate(r.get('completed_at')), 365): train[str(r['employee_id'])] += num(r.get('hours')) or 0
    oncall = C.Counter(str(r['employee_id']) for r in X.get('hr_oncall_shifts', []) if since(todate(r.get('week_start')), 365))
    # 설문: 기준일 전 마감된 설문 중 최근 것 + 그 이전 것
    closed = sorted(((todate(r.get('closed_at')), r['survey_id']) for r in X.get('hr_surveys', []) if todate(r.get('closed_at')) and todate(r.get('closed_at')) <= asof))
    q = {r['question_id']: (r['survey_id'], r.get('dimension'), r.get('scale')) for r in X.get('hr_survey_questions', [])}
    sv = C.defaultdict(lambda: C.defaultdict(dict))
    for r in X.get('hr_survey_answers', []):
        if r['question_id'] in q:
            s, dim, sc = q[r['question_id']]; sv[s][str(r['employee_id'])][dim] = num(r.get('value'))
    latest = closed[-1][1] if closed else None; prev = closed[-2][1] if len(closed) > 1 else None
    dims = sorted({d for (s, d, sc) in q.values() if sc != 'nps0_10'}) if q else []
    npsdim = next((d for (s, d, sc) in q.values() if sc == 'nps0_10'), None)

    F = {}
    for k, e in E.items():
        f = {}
        hd = todate(e.get('hire_date'))
        f['근속연수'] = round((asof - hd).days / 365.25, 2) if hd and hd <= asof else num(e.get('tenure_years'))
        f['직급'] = num(e.get('grade_level'))
        f['팀장'] = 1.0 if e.get('role_title') == '팀장' else 0.0
        pr = sorted(perf[k], key=lambda r: todate(r.get('finalized_at')))
        last = RATING.get(pr[-1]['final_rating']) if pr else RATING.get(str(e.get('last_rating')))  # 기준일 전 확정된 평가가 우선
        f['최근 평가'] = float(last) if last else None
        f['평가 변화'] = (RATING.get(pr[-1]['final_rating'], 0) - RATING.get(pr[-2]['final_rating'], 0)) if len(pr) > 1 else None
        f['자기평가 차이'] = (num(pr[-1].get('self_score')) - RATING.get(pr[-1]['final_rating'], 0)) if pr and num(pr[-1].get('self_score')) is not None else None
        a = sorted(att[k], key=lambda r: str(r['pay_month']))
        o = [num(r.get('overtime_hours')) or 0 for r in a]
        f['야근 3개월'] = st.mean(o[-3:]) if o else None
        f['야근 증가율'] = (st.mean(o[-3:]) / st.mean(o[-12:]) - 1) if len(o) >= 6 and st.mean(o[-12:]) > 0 else None
        f['야근 15시간 달 수'] = float(sum(1 for x in o[-12:] if x >= 15)) if o else None
        f['지각 6개월'] = float(sum(num(r.get('late_count')) or 0 for r in a[-6:])) if a else None
        f['결근 6개월'] = float(sum(num(r.get('absent_days')) or 0 for r in a[-6:])) if a else None
        cp = sorted(comp[k], key=lambda r: todate(r.get('effective_from')))
        rs = [num(r.get('change_pct')) for r in cp if r.get('change_reason') == '정기인상' and num(r.get('change_pct')) is not None]
        f['인상률'] = rs[-1] if rs else None
        if cp and num(cp[-1].get('band_min_krw10k')) and num(cp[-1].get('band_max_krw10k')):
            mid = (num(cp[-1]['band_min_krw10k']) + num(cp[-1]['band_max_krw10k'])) / 2
            f['밴드 위치'] = (num(e.get('base_annual_krw10k')) or num(cp[-1].get('base_annual_krw10k'))) / mid
        else: f['밴드 위치'] = None
        f['승진 보류'] = float(promo.get(k, 0))
        ref = lastpromo.get(k) or todate(e.get('hire_date'))
        f['승진 뒤 개월'] = (asof - ref).days / 30.4 if ref else None
        g = num(e.get('annual_leave_granted')); u = num(e.get('annual_leave_used'))
        f['연차 사용률'] = u / g if g else None
        f['연차 반려 · 취소'] = float(leave.get(k, 0))
        f['교육 시간'] = float(train.get(k, 0))
        f['당직 주 수'] = float(oncall.get(k, 0))
        ce = todate(e.get('contract_end_date'))
        f['계약 남은 일수'] = float((ce - asof).days) if ce and '기간제' in str(e.get('employment_type')) else None
        ans = sv[latest].get(k) if latest else None
        f['NPS'] = ans.get(npsdim) if ans and npsdim else None
        for d in dims: f['설문 ' + d] = ans.get(d) if ans else None
        pa = sv[prev].get(k) if prev else None
        f['설문 변화'] = (st.mean(v for d, v in ans.items() if d != npsdim) - st.mean(v for d, v in pa.items() if d != npsdim)) if ans and pa else None
        F[k] = f
    no_ans = {k for k in E if not (latest and sv[latest].get(k))}  # 안내용 인원수에만 씀, 점수 입력 아님
    return E, F, {'latest_survey': latest, 'prev_survey': prev, 'no_answer': no_ans}


# ---------------- C 점수 · 지표 ----------------
def fit_c(Xm, y, l2=1.0, it=400, lr=0.2):
    n, p = len(Xm), len(Xm[0])
    mu = [st.mean(row[j] for row in Xm) for j in range(p)]
    sd = [st.pstdev([row[j] for row in Xm]) or 1 for j in range(p)]
    Z = [[(row[j] - mu[j]) / sd[j] for j in range(p)] for row in Xm]
    b = [0.0] * p; b0 = math.log((sum(y) + .5) / (n - sum(y) + .5))
    for _ in range(it):
        g = [0.0] * p; g0 = 0.0
        for zi, yi in zip(Z, y):
            pr = 1 / (1 + math.exp(-(b0 + sum(bj * zj for bj, zj in zip(b, zi)))))
            e = pr - yi; g0 += e
            for j in range(p): g[j] += e * zi[j]
        b0 -= lr * g0 / n
        for j in range(p): b[j] -= lr * (g[j] / n + l2 * b[j] / n)
    return {'mu': mu, 'sd': sd, 'b': b, 'b0': b0}

def pred_c(m, row):
    z = [(row[j] - m['mu'][j]) / m['sd'][j] for j in range(len(row))]
    return 1 / (1 + math.exp(-(m['b0'] + sum(bj * zj for bj, zj in zip(m['b'], z)))))

def auc(s, y):
    pos = [a for a, b in zip(s, y) if b]; neg = [a for a, b in zip(s, y) if not b]
    if not pos or not neg: return None
    return sum((p > q) + .5 * (p == q) for p in pos for q in neg) / (len(pos) * len(neg))

def prec_top(s, y, k):
    if k <= 0: return None
    idx = sorted(range(len(s)), key=lambda i: -s[i])[:k]
    return sum(y[i] for i in idx) / k

# ---------------- 엑셀 쓰기 ----------------
def cname(i):
    s = ''; i += 1
    while i: i, r = divmod(i - 1, 26); s = chr(65 + r) + s
    return s

def write_xlsx(path, sheets):
    def sx(rows, widths):
        cols = ''.join(f'<col min="{i+1}" max="{i+1}" width="{w}" customWidth="1"/>' for i, w in enumerate(widths))
        out = []
        for ri, row in enumerate(rows, 1):
            cells = []
            bold = ri == 1 or (row and isinstance(row[0], str) and row[0].startswith('['))
            for ci, v in enumerate(row):
                if v is None or v == '': continue
                ref = f'{cname(ci)}{ri}'; s = ' s="1"' if bold else ''
                if isinstance(v, (int, float)) and not isinstance(v, bool): cells.append(f'<c r="{ref}"{s}><v>{round(v, 4) if isinstance(v, float) else v}</v></c>')
                else: cells.append(f'<c r="{ref}" t="inlineStr"{s}><is><t xml:space="preserve">{escape(str(v))}</t></is></c>')
            out.append(f'<row r="{ri}">{"".join(cells)}</row>')
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
                f'<cols>{cols}</cols><sheetData>{"".join(out)}</sheetData></worksheet>')
    n = len(sheets)
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as o:
        o.writestr('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                   + ''.join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(1, n + 1)) + '</Types>')
        o.writestr('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        o.writestr('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
                   + ''.join(f'<sheet name="{escape(nm)}" sheetId="{i}" r:id="rId{i}"/>' for i, (nm, _, _) in enumerate(sheets, 1)) + '</sheets></workbook>')
        o.writestr('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + ''.join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1, n + 1))
                   + f'<Relationship Id="rId{n+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')
        o.writestr('xl/styles.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="맑은 고딕"/></font><font><b/><sz val="11"/><name val="맑은 고딕"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf fontId="0"/><xf fontId="1" applyFont="1"/></cellXfs></styleSheet>')
        for i, (_, rows, w) in enumerate(sheets, 1): o.writestr(f'xl/worksheets/sheet{i}.xml', sx(rows, w))



# ---------------- 기준(A 점수) ----------------
DEFAULT_CRITERIA = [
    {'이름': '근속', '지표': '근속연수', '조건': '구간', '값': [[3, 5], [8, None]], '조치': '근속'},
    {'이름': '평가', '지표': '최근 평가', '조건': '<=', '값': 2, '조치': '평가'},
    {'이름': '야근', '지표': '야근 3개월', '조건': '>=', '값': 15, '조치': '야근'},
    {'이름': '인상률', '지표': '인상률', '조건': '<', '값': 2, '조치': '인상률'},
    {'이름': 'NPS', '지표': 'NPS', '조건': '<', '값': 5, '조치': 'NPS'},
    {'이름': '승진', '지표': '승진 보류', '조건': '>=', '값': 1, '조치': '승진'},
    {'이름': '직급', '지표': '직급', '조건': '>=', '값': 3, '조치': '직급'},
]
UNIT = {'근속연수': '년', '인상률': '%', '야근 3개월': '시간', '승진 보류': '회'}
LETTER = {v: k for k, v in RATING.items()}

def key_of(n):
    return ('NPS' if n == 'NPS' else '설문' if n.startswith('설문') else '야근' if n.startswith('야근') or n == '당직 주 수'
            else '근태' if n in ('지각 6개월', '결근 6개월') else '계약' if n.startswith('계약')
            else '인상률' if n in ('인상률', '밴드 위치') else '평가' if '평가' in n else '승진' if '승진' in n
            else '근속' if n == '근속연수' else '직급' if n in ('직급', '팀장') else '근태')

def hit(c, f):
    v = f.get(c['지표'])
    if v is None: return False
    op, x = c['조건'], c['값']
    if op == '구간': return any(lo <= v and (hi is None or v < hi) for lo, hi in x)
    return {'>=': v >= x, '>': v > x, '<=': v <= x, '<': v < x}[op]

def why(c, f):
    v = f.get(c['지표']); n = c['지표']
    if n == '최근 평가': return f'최근 평가 {LETTER.get(int(v), v)}'
    if n == '직급': return f'직급 L{v:.0f}'
    return f'{n} {v:.1f}{UNIT.get(n, "")}' if isinstance(v, float) and not v.is_integer() else f'{n} {v:g}{UNIT.get(n, "")}'

def auto_criteria(F, keys, y, names, k=7):
    """라벨과 상관이 큰 지표 k개 → 사분위 문턱 기준"""
    out = []
    for n in names:
        pr = [(F[i][n], y[i]) for i in keys if F[i][n] is not None]
        if len(pr) < 20: continue
        xs = sorted(x for x, _ in pr)
        mx = st.mean(xs); my = st.mean(b for _, b in pr)
        sx = math.sqrt(sum((x - mx) ** 2 for x, _ in pr)); sy = math.sqrt(sum((b - my) ** 2 for _, b in pr))
        if not sx or not sy: continue
        r = sum((x - mx) * (b - my) for x, b in pr) / (sx * sy)
        q = xs[int(len(xs) * .75)] if r > 0 else xs[int(len(xs) * .25)]
        if q == xs[0] and r < 0 or q == xs[-1] and r > 0: continue
        out.append((abs(r), {'이름': n, '지표': n, '조건': '>=' if r > 0 else '<=', '값': q, '조치': key_of(n), '상관': round(r, 3)}))
    out.sort(key=lambda t: -t[0])
    return [c for _, c in out[:k]]

def fit_b(rows, y, names):
    w = {}
    for i, k in enumerate(names):
        on = [y[j] for j, r in enumerate(rows) if r[i]]; offs = [y[j] for j, r in enumerate(rows) if not r[i]]
        p1 = (sum(on) + .5) / (len(on) + 1); p0 = (sum(offs) + .5) / (len(offs) + 1)
        w[k] = max(0.0, math.log(p1 / p0))
    return w

def score_b(r, w, names): return sum(w[k] for i, k in enumerate(names) if r[i])

def rank_tiers(s, keys, n_hi, n_mid):
    """B · C 등급: A의 상 · 중 인원만큼 점수 높은 순으로"""
    order_ = sorted(keys, key=lambda k: -s[k])
    return {k: '상' if i < n_hi else '중' if i < n_hi + n_mid else '하' for i, k in enumerate(order_)}

def rates(tiers, y, keys):
    out = {}
    for T in '상중하':
        g = [k for k in keys if tiers[k] == T]
        out[T] = sum(y[k] for k in g) / len(g) if g else None
    return out

def passes(r, base):
    return r['상'] is not None and base > 0 and r['상'] >= 2 * base and (r['하'] is None or r['하'] <= base)

def cross_val(fl, Xm, y, names, n_hi, n_mid, reps=10, folds=5):
    if sum(y) < folds: return None
    res = {'B': C.defaultdict(list), 'C': C.defaultdict(list)}
    idx = list(range(len(y)))
    for rep in range(reps):
        rnd = random.Random(rep)
        pos = [i for i in idx if y[i]]; neg = [i for i in idx if not y[i]]
        rnd.shuffle(pos); rnd.shuffle(neg)
        fold = {i: n % folds for n, i in enumerate(pos)}; fold.update({i: n % folds for n, i in enumerate(neg)})
        sb, sc = {}, {}
        for f in range(folds):
            tr = [i for i in idx if fold[i] != f]; te = [i for i in idx if fold[i] == f]
            w = fit_b([fl[i] for i in tr], [y[i] for i in tr], names)
            m = fit_c([Xm[i] for i in tr], [y[i] for i in tr], it=150)
            for i in te: sb[i] = score_b(fl[i], w, names); sc[i] = pred_c(m, Xm[i])
        yd = dict(enumerate(y))
        for nm, s in (('B', sb), ('C', sc)):
            t = rank_tiers(s, idx, n_hi, n_mid); r = rates(t, yd, idx)
            res[nm]['auc'].append(auc([s[i] for i in idx], y)); res[nm]['상'].append(r['상'] or 0); res[nm]['하'].append(r['하'] or 0)
    return {nm: {k: st.mean(v) for k, v in d.items()} for nm, d in res.items()}


# ---------------- 설정 ----------------
HERE = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(HERE)
DEFAULT_SETTINGS = {'예측 기간': '90일', '퇴사 유형': '자발', '휴직자': '포함', '기준 운영': '고정', '방식 전환': '묻기', '등급 방식': 'A',
                    '보관': 1, '결과 폴더': '결과', '평가 방식': '절대', '상 비율': 0.15, '중 비율': 0.30, '상대 범위': '부서', '비율 설정': '전체', '절대평가 인원 기준': 5, '등급 문턱 상': 3, '등급 문턱 중': 2, '끈 기준': [], '조직 문턱 상': 0.25, '조직 문턱 중': 0.10, '퇴사라벨': '씀'}
DEFAULT_SHARE = {'HR 담당자': '전체', '본부장': '조치 방향만', '팀장': '자기 팀 조치 방향만'}

def load_json(path, default):
    if path and os.path.exists(path):
        import json
        with open(path, encoding='utf-8') as fh: d = json.load(fh)
        return {**default, **{k: v for k, v in d.items() if not k.startswith('_')}} if isinstance(default, dict) else d
    return dict(default)

def month_add(ym, n):
    y, m = map(int, ym.split('-')); m += n
    while m <= 0: m += 12; y -= 1
    while m > 12: m -= 12; y += 1
    return f'{y:04d}-{m:02d}'


# ---------------- 실행 ----------------
def main():
    import json, shutil
    ap = argparse.ArgumentParser()
    ap.add_argument('--input', required=True); ap.add_argument('--asof', required=True)
    for o in ('period', 'type', 'leave', 'criteria', 'switch', 'method', 'root', 'off', 'train', 'labels', 'prev', 'settings', 'share', 'criteria-file'): ap.add_argument('--' + o)
    ap.add_argument('--eval'); ap.add_argument('--scope'); ap.add_argument('--hi-ratio', type=float); ap.add_argument('--mid-ratio', type=float); ap.add_argument('--small-team', type=int); ap.add_argument('--ratio-mode')
    ap.add_argument('--keep', type=int); ap.add_argument('--hi', type=int); ap.add_argument('--mid', type=int)
    ap.add_argument('--org-hi', type=float); ap.add_argument('--org-mid', type=float)
    ap.add_argument('--confirm-delete', action='store_true')
    a = ap.parse_args()
    S = load_json(a.settings or os.path.join(SKILL_DIR, '설정.json'), DEFAULT_SETTINGS)
    pick = lambda cli, key: cli if cli is not None else S[key]
    period, kind = pick(a.period, '예측 기간'), pick(a.type, '퇴사 유형')
    leave, cmode, smode, method = pick(a.leave, '휴직자'), pick(a.criteria, '기준 운영'), pick(a.switch, '방식 전환'), pick(a.method, '등급 방식')
    keep, root = int(pick(a.keep, '보관')), pick(a.root, '결과 폴더')
    evm, scope, rmode = pick(a.eval, '평가 방식'), pick(a.scope, '상대 범위'), S.get('비율 설정', '전체') if a.ratio_mode is None else a.ratio_mode
    r_hi, r_mid, small_n = float(pick(a.hi_ratio, '상 비율')), float(pick(a.mid_ratio, '중 비율')), int(pick(a.small_team, '절대평가 인원 기준'))
    if not (0 < r_hi < 1 and 0 <= r_mid < 1 and r_hi + r_mid <= 1): sys.exit(f'상 비율 · 중 비율은 0~1, 합이 1 이하 (지금 {r_hi} · {r_mid})')
    hi, mid = pick(a.hi, '등급 문턱 상'), pick(a.mid, '등급 문턱 중')
    org_hi, org_mid = pick(a.org_hi, '조직 문턱 상'), pick(a.org_mid, '조직 문턱 중')
    labmode = str(pick(a.labels, '퇴사라벨')).replace(' ', '')
    if labmode not in ('씀', '안씀'): sys.exit(f'퇴사라벨은 씀 · 안 씀 중 하나 (지금 {labmode})')
    lab_off = labmode == '안씀'
    off = {s.strip() for s in (a.off.split(',') if a.off is not None else S['끈 기준']) if s.strip()}
    for nm, v, ok in (('예측 기간', period, list(PERIODS) + ['기간비교']), ('퇴사 유형', kind, ['자발', '전체']), ('휴직자', leave, ['포함', '제외']),
                      ('기준 운영', cmode, ['고정', '분기검토', '분기 검토', '자동']), ('방식 전환', smode, ['묻기', '자동', '끔']),
                      ('등급 방식', method, ['A', 'B', 'C']), ('보관', keep, [1, 2, 3]), ('평가 방식', evm, ['절대', '상대']), ('상대 범위', scope, ['전체', '부서']), ('비율 설정', rmode, ['전체', '부서별'])):
        if v not in ok: sys.exit(f'{nm}는 {ok} 중 하나 (지금 {v})')
    cmode = '분기 검토' if cmode == '분기검토' else cmode
    asof = dt.date.fromisoformat(a.asof); month = a.asof[:7]
    out = os.path.join(root, month)

    X = load(a.input)
    miss = [s for s in REQUIRED if s not in X]
    if miss: sys.exit('꼭 있어야 할 시트가 없습니다: ' + ', '.join(miss))
    meta = {r.get('항목'): r.get('내용') for r in X.get('개요', [])}
    if meta.get('기준일') and str(meta['기준일'])[:10] != a.asof:
        sys.exit(f"기준일이 다릅니다: 입력 {a.asof} · 개요 시트 {meta['기준일']} — 확인 후 다시 실행")
    # 퇴사라벨 끔: 기준일 뒤 기록(퇴사라벨)을 읽지 않는다 — B · C 학습 · 상관 · 검증을 모두 생략하고 A 등급만 낸다
    lab_rows = len(X.pop('퇴사라벨', None) or []) if lab_off else 0
    if lab_off and a.train: print('퇴사라벨 끔 — --train(지난 데이터 라벨)도 쓰지 않습니다'); a.train = None

    check = [['시트', '행 수', '직원 수', 'employee_id 중복', '빈 칸 수']]
    for s, rows in X.items():
        ids = [str(r.get('employee_id')) for r in rows if r.get('employee_id') is not None]
        dup = len(ids) - len(set(ids)) if s in ('v_employees_current', 'hr_employees', '퇴사라벨') else ''
        check.append([s, len(rows), len(set(ids)) or '', dup, sum(1 for r in rows for v in r.values() if v in (None, ''))])

    E, F, info = features(X, asof)
    on_leave = {k for k, e in E.items() if e.get('employment_status') == '휴직'}
    if leave == '제외':
        for k in on_leave: E.pop(k); F.pop(k)
    keys = sorted(E); feat_names = list(next(iter(F.values())).keys())
    bad = [n for n in feat_names if any(w in n for w in SENSITIVE)]
    if bad: sys.exit('민감 정보가 점수 입력에 들어 있습니다: ' + ', '.join(bad))
    obs = observation(X, asof)
    main_period = '90일' if period == '기간비교' else period
    pdays = PERIODS[main_period]; note_obs = ''
    if pdays and obs is not None and pdays > obs:
        note_obs = f'관측 부족 — {main_period}을 셀 수 없어(관측 {obs}일) 전체 관측 기간으로 대신함. 기준일이 더 이전인 데이터가 필요함'
        pdays = None
    target = f'{main_period}-{kind}'

    T = X; Ty = labels(X, asof, pdays, kind); src_note = '입력 데이터의 퇴사라벨'
    if Ty is None and a.train:
        T = load(a.train); tasof = todate(({r.get('항목'): r.get('내용') for r in T.get('개요', [])}).get('기준일'))
        Ty = labels(T, tasof, pdays, kind); src_note = f'지난 데이터 {os.path.basename(a.train)}'
        TE, TF, _ = features(T, tasof)
    else:
        TE, TF = E, F
    tk = sorted(k for k in TF if k in TE)

    # 기준 운영
    crit_note = ''
    if cmode == '분기 검토':
        cf = a.criteria_file or os.path.join(SKILL_DIR, '기준.json')
        CJ = load_json(cf, {'버전': '기본', '기준': DEFAULT_CRITERIA}); crits = CJ['기준']
        crit_note = f"기준 파일 {os.path.basename(cf)} · 버전 {CJ.get('버전')} · 바꾼 사람 {CJ.get('바꾼 사람') or '-'}"
    elif cmode == '자동' and Ty:
        crits = auto_criteria(TF, tk, Ty, feat_names); crit_note = '자동 — 라벨과 상관이 큰 지표 7개(사분위 문턱). 같은 라벨로 골라 검증이 낙관적임'
    else:
        crits = DEFAULT_CRITERIA
        if cmode == '자동': crit_note = '자동을 골랐지만 라벨이 없어 고정 기준으로 대신함'
    for c in crits:
        if any(w in c['지표'] or w in c['이름'] for w in SENSITIVE): sys.exit(f"기준 '{c['이름']}': 민감 정보({c['지표']})는 점수에 넣을 수 없습니다 — 기준 파일에서 빼 주세요")
        if c['지표'] not in feat_names: sys.exit(f"기준 '{c['이름']}'의 지표 '{c['지표']}'가 없습니다. 쓸 수 있는 지표: {', '.join(feat_names)}")
    names = [c['이름'] for c in crits]
    if off - set(names): sys.exit(f'끌 기준은 {names} 중에서')
    act = [c for c in crits if c['이름'] not in off]; anames = [c['이름'] for c in act]

    med = {n: (st.median([TF[k][n] for k in tk if TF[k][n] is not None]) if any(TF[k][n] is not None for k in tk) else 0.0) for n in feat_names}
    vec = lambda f: [f[n] if f[n] is not None else med[n] for n in feat_names]
    fl = {k: [hit(c, F[k]) for c in act] for k in keys}
    A = {k: sum(fl[k]) for k in keys}
    tierA = {k: '상' if A[k] >= hi else '중' if A[k] >= mid else '하' for k in keys}
    n_hi = sum(1 for k in keys if tierA[k] == '상'); n_mid = sum(1 for k in keys if tierA[k] == '중')

    B = Cp = cv = w = model = None
    if Ty:
        ty = [Ty.get(k, 0) for k in tk]; tfl = [[hit(c, TF[k]) for c in act] for k in tk]; tX = [vec(TF[k]) for k in tk]
        w = fit_b(tfl, ty, anames); model = fit_c(tX, ty)
        B = {k: score_b(fl[k], w, anames) for k in keys}; Cp = {k: pred_c(model, vec(F[k])) for k in keys}
        if T is X: cv = cross_val(tfl, tX, ty, anames, n_hi, n_mid)
    bmax = max(B.values()) if B and max(B.values()) > 0 else 1

    # 검증 · 방식 전환
    y_in = labels(X, asof, pdays, kind)
    if y_in and leave == '제외': y_in = {k: v for k, v in y_in.items() if k in E}
    verdict = {}; suggest = None; used = method; fail_msg = ''
    if y_in:
        base = sum(y_in[k] for k in keys) / len(keys)
        rA = rates(tierA, y_in, keys)
        verdict['A'] = {'auc': auc([A[k] for k in keys], [y_in[k] for k in keys]), '상': rA['상'], '하': rA['하'], '통과': passes(rA, base)}
        if cv:
            for m in 'BC': verdict[m] = {'auc': cv[m]['auc'], '상': cv[m]['상'], '하': cv[m]['하'], '통과': passes({'상': cv[m]['상'], '하': cv[m]['하']}, base)}
        cur = verdict.get(method, verdict['A'])
        if not cur['통과']:
            fail_msg = f"'상' 실제 퇴사 비율 {cur['상'] or 0:.0%} (기준 ≥ {2*base:.0%}) · '하' {cur['하'] or 0:.0%} (기준 ≤ {base:.0%})"
            cands = sorted((m for m in 'ABC' if m != method and m in verdict and verdict[m]['통과']), key=lambda m: -verdict[m]['auc'])
            if cands and smode != '끔':
                suggest = cands[0]
                if smode == '자동': used = suggest
    if used == 'B' and B: tier = rank_tiers(B, keys, n_hi, n_mid)
    elif used == 'C' and Cp: tier = rank_tiers(Cp, keys, n_hi, n_mid)
    else: tier = tierA; used = 'A' if used != 'A' and not (B or Cp) else used
    # 평가 방식: 절대(점수 문턱) · 상대(비율로 자름 — 전체 순위 또는 부서 안 순위, 작은 부서는 절대)
    ev = {k: '절대' for k in keys}
    DEPT = {k_: v_ for k_, v_ in (S.get('부서별') or {}).items() if not k_.startswith('_')} if rmode == '부서별' else {}
    dept_note = '부서별을 골랐지만 설정.json "부서별"에 부서가 없어 전체 값으로 처리' if rmode == '부서별' and not DEPT else ''
    def cfg_for(d, t):
        c = {'평가 방식': evm, '상 비율': r_hi, '중 비율': r_mid, '절대평가 인원 기준': small_n, '등급 문턱 상': hi, '등급 문턱 중': mid}
        for key in (d, t, f'{d}/{t}'):
            c.update({kk: vv for kk, vv in (DEPT.get(key) or {}).items() if not kk.startswith('_')})
        c['설정'] = any(key in DEPT for key in (d, t, f'{d}/{t}'))
        return c
    sc_ = {'B': B, 'C': Cp}.get(used) or A
    key_ = lambda k: (-sc_[k], -(Cp[k] if Cp else 0), -A[k], k)
    tier = dict(tier)
    def cut(g, rh, rm, label):
        g = sorted(g, key=key_); n = len(g); nh = round(n * rh); nm = round(n * (rh + rm)) - nh
        for i_, k in enumerate(g): tier[k] = '상' if i_ < nh else '중' if i_ < nh + nm else '하'; ev[k] = label
    def absolute(g, c, label):
        for k in g: tier[k] = '상' if A[k] >= c['등급 문턱 상'] else '중' if A[k] >= c['등급 문턱 중'] else '하'; ev[k] = label
    grp = C.defaultdict(list)
    for k in keys: grp[(E[k].get('division_name'), E[k].get('org_unit_name'))].append(k)
    pool = []
    for (d, t), g in grp.items():
        c = cfg_for(d, t); tag = ' · 부서 설정' if c['설정'] else ''
        if c['평가 방식'] not in ('절대', '상대'): sys.exit(f"부서별 설정 {d}/{t}의 평가 방식은 절대 · 상대 중 하나")
        if c['평가 방식'] == '절대':
            if c['설정']: absolute(g, c, '절대' + tag)
            continue
        if len(g) <= int(c['절대평가 인원 기준']): absolute(g, c, f"절대({int(c['절대평가 인원 기준'])}명 이하 부서{tag})"); continue
        if scope == '전체' and not c['설정']: pool += g; continue
        cut(g, float(c['상 비율']), float(c['중 비율']), f'상대(부서 순위{tag})')
    if pool: cut(pool, r_hi, r_mid, '상대(전체 순위)')
    status_ok = bool(y_in) and verdict.get(used, verdict.get('A', {})).get('통과', False)
    if (evm == '상대' or DEPT) and y_in:
        base_ = sum(y_in[k] for k in keys) / len(keys); rr_ = rates(tier, y_in, keys); status_ok = passes(rr_, base_)
        fail_msg = '' if status_ok else f"'상' 실제 퇴사 비율 {rr_['상'] or 0:.0%} (기준 ≥ {2*base_:.0%}) · '하' {rr_['하'] or 0:.0%} (기준 ≤ {base_:.0%}) — 상대평가 기준"
    if used != method and smode == '자동': fail_msg += f' → {used}로 자동 전환(통과)'

    contrib = {}
    if model:
        for k in keys:
            z = [(v - model['mu'][j]) / model['sd'][j] for j, v in enumerate(vec(F[k]))]
            contrib[k] = sorted(((model['b'][j] * z[j], n) for j, n in enumerate(feat_names)), reverse=True)
    def drivers(k):
        ws = [(c['조치'], why(c, F[k]), w.get(c['이름'], 0) if w else 0) for c, h in zip(act, fl[k]) if h]
        ws.sort(key=lambda x: -x[2]); out_ = [(c, t) for c, t, _ in ws[:3]]
        for v, n in contrib.get(k, []):
            if len(out_) >= 3 or v <= 0.15: break
            kk = key_of(n)
            if all(kk != o[0] for o in out_):
                val = F[k][n]; out_.append((kk, f'{n} {val:.1f}' if isinstance(val, float) else n))
        return out_
    order = {'상': 0, '중': 1, '하': 2}
    sc_main = {'A': A, 'B': B, 'C': Cp}.get(used) or A
    ks = sorted(keys, key=lambda k: (order[tier[k]], -sc_main[k], -A[k], str(E[k].get('division_name')), str(E[k].get('org_unit_name'))))
    no = {k: f'R-{i:03d}' for i, k in enumerate(ks, 1)}
    emp_rows = [['번호', '본부', '팀', '직급', '상태', f'등급({used})', '평가', f'점수 A(0~{len(act)})', '점수 B(0~100)', '점수 C(0~100, 순서용)', '주요 근거', '조치 방향', '자료 없음']]
    for k in ks:
        d = drivers(k)
        emp_rows.append([no[k], E[k].get('division_name'), E[k].get('org_unit_name'), f"L{F[k]['직급'] or 0:.0f}",
                         '휴직(근태 · 야근 값 낮게 나옴)' if k in on_leave else '재직', tier[k], ev[k], A[k],
                         round(100 * B[k] / bmax) if B else '학습 데이터 없음', round(100 * Cp[k], 1) if Cp else '학습 데이터 없음',
                         ' · '.join(t for _, t in d) or '해당 기준 없음', ' / '.join(dict.fromkeys(ACTION.get(c, '정기 관찰') for c, _ in d)) or '정기 관찰',
                         ', '.join(n for n in ('인상률', 'NPS', '야근 3개월') if F[k][n] is None)])
    # 근거 값 — 번호별 기준 7개의 값(점수 아님). make_dashboard가 점수표로 0~5점을 매겨 개인 · 팀 칠각형을 그린다.
    # 사번 없이 번호로만 이어지므로 대응표를 열지 않아도 된다. 빈 칸 = 자료 없음(설문 미응답 NPS 등).
    why_rows = [['번호'] + list(WHY_AXES)] + [[no[k]] + [round(F[k][n], 2) if F[k].get(n) is not None else '' for n in WHY_AXES] for k in ks]

    team = C.defaultdict(list)
    for k in keys: team[(E[k].get('division_name'), E[k].get('org_unit_name'))].append(k)
    otier = lambda rate: '상' if rate >= org_hi else '중' if rate >= org_mid else '하'
    org = []
    for (d, t), g in team.items():
        c = C.Counter(tier[k] for k in g); rate = c['상'] / len(g)
        org.append([d, t, len(g), c['상'], c['중'], c['하'], round(rate, 3), round(100 * st.mean(Cp[k] for k in g), 1) if Cp else '', otier(rate), '표본 적음' if len(g) < 5 else '', ev[g[0]]])
    org.sort(key=lambda r: (order[r[8]], -r[6], -r[3]))
    org_rows = [['본부', '팀', '인원', '상', '중', '하', '상 비율', '평균 점수 C(0~100)', '조직 등급', '표본', '평가']] + org + [[], ['[본부 합계]']]
    div = C.defaultdict(list)
    for k in keys: div[E[k].get('division_name')].append(k)
    for d, g in sorted(div.items(), key=lambda x: -sum(tier[k] == '상' for k in x[1]) / len(x[1])):
        c = C.Counter(tier[k] for k in g); rate = c['상'] / len(g)
        org_rows.append([d, '(전체)', len(g), c['상'], c['중'], c['하'], round(rate, 3), round(100 * st.mean(Cp[k] for k in g), 1) if Cp else '', otier(rate), ''])
    def team_actions(g):
        top = C.Counter(c for k in g if tier[k] in ('상', '중') for c, _ in drivers(k)).most_common(2)
        return ' / '.join(ACTION.get(c, '정기 관찰') for c, _ in top) or '정기 관찰'

    def corr(xs, ys):
        pr = [(x, y) for x, y in zip(xs, ys) if x is not None]
        if len(pr) < 10: return None
        mx = st.mean(x for x, _ in pr); my = st.mean(y for _, y in pr)
        sx = math.sqrt(sum((x - mx) ** 2 for x, _ in pr)); sy = math.sqrt(sum((y - my) ** 2 for _, y in pr))
        return sum((x - mx) * (y - my) for x, y in pr) / (sx * sy) if sx and sy else None
    ind_rows = [['지표', '빈 칸 수', '평균', f'{target} 상관', '이번 달', 'C 계수(표준화)', 'A 기준에 씀']]
    strong = []
    for j, n in enumerate(feat_names):
        vals = [F[k][n] for k in keys]; nn = [v for v in vals if v is not None]
        r = corr(vals, [y_in[k] for k in keys]) if y_in else None
        used_c = any(c['지표'] == n for c in act)
        if r is not None and abs(r) >= 0.15 and not used_c: strong.append((abs(r), n, r))
        ind_rows.append([n, len(vals) - len(nn), round(st.mean(nn), 3) if nn else '', round(r, 3) if r is not None else '',
                         ('약함' if abs(r) < 0.1 else '') if r is not None else '라벨 없음', round(model['b'][j], 3) if model else '', '예' if used_c else ''])
    strong.sort(reverse=True)

    # 검증 시트
    val_rows = [['항목', '값'], ['고른 대상', target], ['라벨 출처', src_note if Ty else ('라벨 없음 — 퇴사라벨 끔(설정), B · C 점수 · 상관 · 등급 점검 생략' if lab_off else '라벨 없음 — B · C 점수와 등급 점검 생략')],
                ['관측 기간', f'{obs}일' if obs is not None else '알 수 없음'], ['휴직자', f"{leave} ({len(on_leave)}명)"]]
    if note_obs: val_rows.append(['관측', note_obs])
    if y_in:
        base = sum(y_in[k] for k in keys) / len(keys)
        val_rows += [[], [f'[등급별 실제 퇴사 비율 — 등급 방식 {used}, 분류에는 쓰지 않음]'], ['등급', '인원', '퇴사', '비율', '전체 평균 대비']]
        for T_ in '상중하':
            g = [k for k in keys if tier[k] == T_]
            if g: s_ = sum(y_in[k] for k in g); val_rows.append([T_, len(g), s_, round(s_ / len(g), 3), round(s_ / len(g) / base, 2) if base else ''])
        val_rows.append(['통과 기준', "'상' 비율 ≥ 평균 × 2 · '하' ≤ 평균"])
        val_rows += [[], ['[방식 비교]'], ['방식', 'AUC', "'상' 실제 퇴사 비율", "'하' 실제 퇴사 비율", '통과', '비고']]
        for m, v in verdict.items():
            val_rows.append([{'A': 'A 합산', 'B': 'B 가중', 'C': 'C 로지스틱'}[m], round(v['auc'], 3) if v['auc'] is not None else '', round(v['상'] or 0, 3), round(v['하'] or 0, 3),
                             '통과' if v['통과'] else '⚠ 미통과', '전체 데이터 그대로' if m == 'A' else '5조각 교차 검증 10회 평균 · A와 같은 상 · 중 인원'])
        if w: val_rows.append(['B 무게', ' · '.join(f'{k} {v:.2f}' for k, v in w.items())])
        fp = [k for k in keys if tier[k] == '상' and not y_in[k]]; fn = [k for k in keys if tier[k] == '하' and y_in[k]]
        def diff(g):
            o_ = []
            for n in feat_names:
                a1 = [F[k][n] for k in g if F[k][n] is not None]; a0 = [F[k][n] for k in keys if F[k][n] is not None]
                if len(a1) >= 3 and len(a0) > 3 and st.pstdev(a0): o_.append(((st.mean(a1) - st.mean(a0)) / st.pstdev(a0), n))
            o_.sort(key=lambda x: -abs(x[0]))
            return ' · '.join(f"{n} {'높음' if v > 0 else '낮음'}({v:+.1f}σ)" for v, n in o_[:3])
        val_rows += [[], ['[반례]'], ['상인데 남음', f'{len(fp)}명', diff(fp)], ['하인데 떠남', f'{len(fn)}명', diff(fn)]]
    val_rows += [[], ['[미래 정보 제외 — 시점 점검]'], ['시트', '날짜 컬럼', '전체 행', f'기준일({a.asof}) 뒤 행', '날짜 없음 행', '점수에']]
    for sh, col, use in DATED:
        rows_ = X.get(sh) or []
        if not rows_: continue
        if col == 'pay_month':
            after = sum(1 for r in rows_ if str(r.get(col))[:7] > asof.strftime('%Y-%m')); none_ = sum(1 for r in rows_ if not r.get(col))
        else:
            dd = [todate(r.get(col)) for r in rows_]
            after = sum(1 for d in dd if d and d > asof); none_ = sum(1 for d in dd if d is None)
        val_rows.append([sh, col, len(rows_), after, none_, use + (' — 뒤 행 · 날짜 없음 행은 제외함' if use == '씀' and (after or none_) else '')])
    if lab_off: val_rows.append(['퇴사라벨', 'left_date', lab_rows, '', '', '안 읽음 — 퇴사라벨 끔'])
    val_rows += [['v_employees_current', '(기준일 스냅숏)', len(X['v_employees_current']), '', '', '근속은 입사일로 다시 셈 · 평가는 기준일 전 확정분 우선(기준일 뒤 확정 평가는 안 씀)']]
    val_rows += [['[한계]'], ['한계', '합성 데이터일 수 있음 · 퇴사자 수가 적으면 비율이 크게 흔들림 · 관계가 있다고 원인은 아님']]
    val_rows += [[], ['[데이터 점검]']] + check

    extra = []
    if period == '기간비교' and X.get('퇴사라벨'):
        cmp_rows = [['기간', '유형', '퇴사 인원', '상 비율', '중 비율', '하 비율', 'A AUC', '가장 강한 지표(상관)', '비고']]
        for pn, pdv in PERIODS.items():
            for ty_ in ('자발', '전체'):
                if pdv and obs is not None and pdv > obs: cmp_rows.append([pn, ty_, '', '', '', '', '', '', f'관측 부족(관측 {obs}일)']); continue
                yy = labels(X, asof, pdv, ty_); rr = rates(tier, yy, keys)
                best = max(((abs(corr([F[k][n] for k in keys], [yy[k] for k in keys]) or 0), n) for n in feat_names))
                cmp_rows.append([pn, ty_, sum(yy[k] for k in keys), *[round(rr[t], 3) if rr[t] is not None else '' for t in '상중하'],
                                 round(auc([A[k] for k in keys], [yy[k] for k in keys]) or 0, 3), f'{best[1]} ({best[0]:.2f})', ''])
        extra = [('기간 비교', cmp_rows, [8, 6, 10, 9, 9, 9, 9, 28, 22])]

    crit_rows = [['항목', '지금 값', '기본값'], ['예측 대상', target, '90일-자발'], ['등급 방식', used + (' (자동 전환)' if used != method else ''), 'A'],
                 ['방식 전환', smode, '묻기'], ['휴직자', leave, '포함'], ['퇴사라벨', '안 씀' if lab_off else '씀', '씀'], ['기준 운영', cmode + (f' — {crit_note}' if crit_note else ''), '고정'],
                 ['비율 설정', rmode + (f' — 부서 {len(DEPT)}곳 따로: ' + ', '.join(DEPT) if DEPT else (f' — {dept_note}' if dept_note else ' (모든 부서 같은 비율)')), '전체'], ['평가 방식', evm + (f' · {scope} 순위 · 상 {r_hi:.0%} · 중 {r_mid:.0%}' + (f' · {small_n}명 이하 부서는 절대' if scope == '부서' else '') if evm == '상대' else ' (점수 문턱)'), '절대'], ['등급 문턱(A, 절대평가)', f'상 {hi}점↑ · 중 {mid}점↑', '상 3 · 중 2'], ['끈 기준', ', '.join(sorted(off)) or '없음', '없음'],
                 ['조직 등급 문턱', f'{org_hi:.0%} · {org_mid:.0%}', '25% · 10%'], ['보관', {1: '1 월별 보관', 2: '2 결과 계속 · 대응표 즉시 삭제', 3: '3 보관 안 함'}[keep], '1'],
                 ['기준일', a.asof, ''], ['원본', os.path.basename(a.input), ''], ['만든 날', dt.date.today().isoformat(), ''],
                 ['설문', f"최근 {info['latest_survey']} · 이전 {info['prev_survey']}", ''], [], ['[A 기준 — 해당하면 1점]'], ['이름', '지표 · 조건', '켬']]
    for c in crits:
        cond = ' 또는 '.join(f"{lo}~{hi_ if hi_ is not None else ''}" for lo, hi_ in c['값']) if c['조건'] == '구간' else f"{c['조건']} {c['값']}"
        crit_rows.append([c['이름'], f"{c['지표']} {cond}" + (f" (상관 {c['상관']})" if '상관' in c else ''), '끔' if c['이름'] in off else '켬'])
    crit_rows += [[], ['[B · C]'], ['B 가중', '기준별 무게 = ln(해당 그룹 퇴사율 ÷ 비해당 그룹 퇴사율), 0~100으로 환산'],
                  ['C 로지스틱', f'지표 {len(feat_names)}개 표준화 · L2 규제, 빈 칸은 중앙값(자료 없음 칸에 표시)'],
                  ['B · C 등급', 'A의 상 · 중 인원만큼 점수 높은 순'], [], ['쓰지 않은 컬럼', EXCLUDED]]

    # 상태 시트(첫 시트)
    badge = '✅ 검증 통과' if status_ok else ('⚠ 검증 미통과' if y_in else ('— 라벨 없음(퇴사라벨 끔 · 검증 생략)' if lab_off else '— 라벨 없음(검증 생략)'))
    state_rows = [['상태', badge], ['못 넘은 기준', fail_msg or ''], ['등급 방식', used], ['예측 대상', target], ['점수의 뜻', SCORE_NOTE], ['유지 우선순위', RETAIN_NOTE]]
    if suggest and smode == '묻기':
        state_rows += [['방식 전환 제안', f"{suggest}로 바꾸면 통과 (AUC {verdict[suggest]['auc']:.2f}, '상' 퇴사 비율 {verdict[suggest]['상']:.0%})"],
                       ['바꾸는 법', f'--method {suggest} 로 다시 실행 (대시보드에서는 팝업 버튼)']]
    if strong: state_rows.append(['참고 지표(기준 밖 강한 신호)', ' · '.join(f'{n} ({r:+.2f})' for _, n, r in strong[:5])])

    # 보관 · 지난달
    # 대응표(번호 ↔ 사번)는 결과 폴더 밖 private/YYYY-MM/ — 결과 폴더를 통째로 넘겨도 사번이 따라가지 않게
    priv_root = os.path.join(os.path.dirname(os.path.abspath(root)), 'private'); priv = os.path.join(priv_root, month)
    os.makedirs(priv, exist_ok=True); os.makedirs(out, exist_ok=True)
    def map_dir(m):  # 그 달 대응표 폴더(새 위치 우선, 예전 위치 결과/YYYY-MM/private도 읽음)
        for d_ in (os.path.join(priv_root, m), os.path.join(root, m, 'private')):
            if os.path.isdir(d_) and any(f.startswith('대응표_') for f in os.listdir(d_)): return d_
        return None
    prev_dir = a.prev
    if not prev_dir and keep in (1, 2) and os.path.isdir(root):
        olds = sorted(d for d in os.listdir(root) if re.match(r'^\d{4}-\d{2}$', d) and d < month and map_dir(d))
        prev_dir = os.path.join(root, olds[-1]) if olds else None
    change = []
    pmd = map_dir(os.path.basename(os.path.normpath(prev_dir))) if prev_dir else None
    if pmd:
        pm = sorted(f for f in os.listdir(pmd) if f.startswith('대응표_'))
        if pm:
            pv = {str(r['employee_id']): r.get('등급') or r.get('등급(A)') for r in read_xlsx(os.path.join(pmd, pm[-1]))['대응표']}
            up = sum(1 for k in keys if k in pv and pv[k] in order and order[tier[k]] < order[pv[k]]); dn = sum(1 for k in keys if k in pv and pv[k] in order and order[tier[k]] > order[pv[k]])
            change = [f'{os.path.basename(prev_dir)} 대비 등급이 오른 사람 {up}명 · 내려간 사람 {dn}명 · 새로 들어온 사람 {sum(1 for k in keys if k not in pv)}명']

    base_name = f'퇴직위험_{a.asof}_{target}' + ('_기간비교' if period == '기간비교' else '')
    out_x = os.path.join(out, base_name + '.xlsx')
    write_xlsx(out_x, [('상태', state_rows, [26, 90]), ('직원', emp_rows, [8, 14, 14, 6, 12, 8, 10, 12, 13, 52, 44, 16]),
                       ('근거 값', why_rows, [8] + [11] * len(WHY_AXES)),
                       ('조직', org_rows, [14, 14, 6, 5, 5, 5, 8, 16, 9, 10]), ('지표', ind_rows, [18, 9, 9, 14, 10, 14, 10]),
                       ('검증', val_rows, [26, 12, 18, 18, 10, 40]), ('기준', crit_rows, [20, 60, 14])] + extra)
    out_m = os.path.join(priv, f'대응표_{a.asof}.xlsx')
    write_xlsx(out_m, [('대응표', [['번호', 'employee_id', '등급']] + [[no[k], k, tier[k]] for k in ks], [8, 14, 8])])
    if suggest and smode == '묻기':
        with open(os.path.join(out, base_name + '_전환제안.json'), 'w', encoding='utf-8') as fh:
            json.dump({'현재': used, '제안': suggest, '비교': {m: {kk: (round(vv, 3) if isinstance(vv, float) else vv) for kk, vv in v.items()} for m, v in verdict.items()},
                       '바꾸면': dict(C.Counter((tierA if suggest == 'A' else rank_tiers({'B': B, 'C': Cp}[suggest], keys, n_hi, n_mid)).values())), '명령': f'--method {suggest}'}, fh, ensure_ascii=False, indent=1)

    # 공유 대상별 파일
    SH = load_json(a.share or os.path.join(SKILL_DIR, '공유.json'), DEFAULT_SHARE)
    shared = []
    sd = os.path.join(out, '공유'); os.makedirs(sd, exist_ok=True)
    mask = lambda r: ['5명 미만'] * 3 if r[2] < 5 else [r[3], r[4], r[5]]
    if SH.get('본부장', '안 받음') != '안 받음':
        for d, g in div.items():
            L = [f'# 퇴직 위험 — {d} (본부장용, 기준일 {a.asof})', '', f'- 대상 {target} · {badge}', '']
            if SH['본부장'] == '조직 시트와 조치 방향':
                L += ['| 팀 | 인원 | 상 | 중 | 하 | 조직 등급 |', '|---|---|---|---|---|---|']
                L += [f'| {r[1]} | {r[2]} | ' + ' | '.join(map(str, mask(r))) + f' | {r[8]} |' for r in org if r[0] == d]
                L.append('')
            L += ['## 조치 방향', ''] + [f'- {t}: {team_actions(team[(d, t)])}' for (dd, t) in sorted(team) if dd == d]
            L += ['', '개인 등급 · 번호는 넣지 않았습니다. 지원 조치를 위한 자료이며 평가 · 징계 근거로 쓰지 않습니다.', SCORE_NOTE, RETAIN_NOTE]
            p = os.path.join(sd, f'본부장_{d}.md'); open(p, 'w', encoding='utf-8').write('\n'.join(L) + '\n'); shared.append(p)
    if SH.get('팀장', '안 받음') != '안 받음':
        for (d, t), g in sorted(team.items()):
            L = [f'# 조치 방향 — {d} {t} (팀장용, 기준일 {a.asof})', '', f'- {team_actions(g)}', '',
                 '팀 등급 · 개인 정보는 넣지 않았습니다. 지원 조치를 위한 자료이며 평가 · 징계 근거로 쓰지 않습니다.', SCORE_NOTE, RETAIN_NOTE]
            p = os.path.join(sd, f'팀장_{d}_{t}.md'); open(p, 'w', encoding='utf-8').write('\n'.join(L) + '\n'); shared.append(p)

    # 보관 정리(삭제는 확인 뒤)
    dels = []
    if os.path.isdir(root):
        for d in sorted(os.listdir(root)):
            pth = os.path.join(root, d)
            if not re.match(r'^\d{4}-\d{2}$', d) or d >= month or not os.path.isdir(pth): continue
            maps = [os.path.join(dd_, f) for dd_ in (os.path.join(priv_root, d), os.path.join(pth, 'private')) if os.path.isdir(dd_) for f in os.listdir(dd_)]
            if keep == 1 and d < month_add(month, -2): dels += maps
            if keep == 2: dels += maps
            if keep == 3: dels += [os.path.join(pth, f) for f in os.listdir(pth) if f != 'private']
    if dels and a.confirm_delete:
        for p in dels: shutil.rmtree(p) if os.path.isdir(p) else os.remove(p)
    del_note = (f'보관 {keep}: 지운 것 {len(dels)}개' if a.confirm_delete else f'보관 {keep}: 지울 것 {len(dels)}개 — 확인 뒤 --confirm-delete로 다시 실행') if dels else ''

    # 개인정보 점검: 결과 폴더의 모든 파일(엑셀 · 보고서 · 공유 · json)에서 사번 · 이름 · 생년월일 · 거주지를 찾는다
    PII = {'사번': {str(r['employee_id']) for s in ('v_employees_current', 'hr_employees') for r in X.get(s, []) if r.get('employee_id') is not None},
           '이름': {str(r['name']) for s in ('hr_employees', 'v_employees_current') for r in X.get(s, []) if r.get('name')},
           '생년월일': {str(todate(r['birth_date']) or r['birth_date']) for r in X.get('hr_employees', []) if r.get('birth_date')},
           '거주지': {str(r['residence_district']) for r in X.get('hr_employees', []) if r.get('residence_district')}}
    def read_any(f):
        if f.endswith('.xlsx'):
            with zipfile.ZipFile(f) as z_: return ' '.join(z_.read(n).decode('utf-8', 'ignore') for n in z_.namelist() if n.endswith('.xml'))
        return open(f, encoding='utf-8', errors='ignore').read()
    def scan_out():
        res = {}
        for d_, _, fs in os.walk(out):
            for f in fs:
                fp = os.path.join(d_, f); t = read_any(fp)
                res[os.path.relpath(fp, out)] = {kind: sum(1 for v in vals if re.search(r'(?<![\w.\-])' + re.escape(v) + r'(?![\w.])', t)) for kind, vals in PII.items()}
        return res
    leak = []  # 보고서를 쓴 뒤 scan_out()으로 채움

    cnt = C.Counter(tier[k] for k in keys)
    hi_teams = [r for r in org if r[8] == '상']; mid_teams = [r for r in org if r[8] == '중']
    hi_why = C.Counter(c for k in keys if tier[k] == '상' for c, _ in drivers(k))
    lines = [f'# 퇴직 위험 보고서 — 기준일 {a.asof}', '']
    if y_in and not status_ok: lines += [f'> **⚠ 검증 미통과** — {fail_msg}', '']
    if suggest and smode == '묻기': lines += [f'> **방식 전환 제안:** {suggest}로 바꾸면 통과합니다 (AUC {verdict[suggest]["auc"]:.2f}). 바꾸려면 `--method {suggest}`로 다시 실행.', '']
    lines += [f'- 예측 대상: **{target}** · 등급 방식 {used} · 평가 ' + (f'상대({scope} 순위, 상 {r_hi:.0%} · 중 {r_mid:.0%}' + (f', {small_n}명 이하 부서 절대' if scope == '부서' else '') + ')' if evm == '상대' else '절대') + f' · 비율 설정 {rmode}' + (f'(부서 {len(DEPT)}곳 따로)' if DEPT else '') + f' · 휴직자 {leave} · 기준 운영 {cmode} · 끈 기준: {", ".join(sorted(off)) or "없음"}',
              f'- 원본: {os.path.basename(a.input)} · 만든 날 {dt.date.today().isoformat()}', '']
    if note_obs: lines += [f'> {note_obs}', '']
    if crit_note: lines += [f'> 기준: {crit_note}', '']
    lines += ['## 핵심 요약', '',
              f'1. 직원 {len(keys)}명 중 상 {cnt["상"]}명({cnt["상"]/len(keys):.0%}) · 중 {cnt["중"]}명 · 하 {cnt["하"]}명. 상의 주요 근거: ' + (', '.join(f'{c} {n}명' for c, n in hi_why.most_common(3)) or '없음') + '.',
              '2. 조직 상: ' + (', '.join(f'{r[0]} {r[1]}({r[2]}명 중 {r[3]}명, {r[6]:.0%})' for r in hi_teams) or '없음') + f' · 중 {len(mid_teams)}개 팀.']
    if y_in:
        g = [k for k in keys if tier[k] == '상']; base = sum(y_in[k] for k in keys) / len(keys); rr = sum(y_in[k] for k in g) / len(g) if g else 0
        lines.append(f"3. 지난 정답과 비교하면 '상'의 실제 퇴사 비율은 {rr:.0%}로 전체 평균 {base:.0%}의 {rr/base if base else 0:.1f}배" + (' · AUC ' + ' / '.join(f"{m} {v['auc']:.2f}" for m, v in verdict.items() if v['auc'] is not None) + '.' if verdict else '.'))
    else:
        lines.append('3. 퇴사라벨을 끈 설정이라(기준일 뒤 기록을 쓰지 않음) 등급 점검은 하지 않았습니다(다음 달 퇴사 결과로 점검).' if lab_off else '3. 정답 라벨이 없는 달이라 등급 점검은 하지 않았습니다(다음 달 퇴사 결과로 점검).')
    lines += ['', f'> ※ {SCORE_NOTE}']
    lines += ['', '## 조직별 조치 방향', '', '| 대상 조직 | 할 일 | 언제까지 |', '|---|---|---|']
    for r in (hi_teams + mid_teams)[:5]:
        lines.append(f"| {r[0]} {r[1]} (상 {r[3]}명) | {team_actions(team[(r[0], r[1])])} | {'이번 달 둘째 주' if r[8] == '상' else '이번 달 안'} |")
    if strong: lines += ['', '## 참고 지표 (A 기준 밖 강한 신호)', '', ' · '.join(f'{n} ({r:+.2f})' for _, n, r in strong[:5])]
    lines += ['', '## 지난달 대비', '', change[0] if change else '지난달 결과가 없어 비교하지 않았습니다.', '', '## 확인 필요', '']
    nr = len(info['no_answer'] & set(keys)); lines.append(f'- 설문 미응답 {nr}명 — 미응답 자체는 점수에 넣지 않았고, NPS 기준은 해당 없음으로 셈.')
    if on_leave and leave == '포함': lines.append(f'- 휴직자 {len(on_leave)}명 포함 — 근태 · 야근 값이 낮게 나와 점수가 낮을 수 있음(직원 시트 상태 칸).')
    small = [f'{r[1]}({r[2]}명)' for r in org if r[9]]
    if small: lines.append('- 표본 적은 팀: ' + ', '.join(small))
    if del_note: lines.append('- ' + del_note)
    lines.append('- 개인정보 점검: @@PII@@')
    lines += ['', f'공유 파일 {len(shared)}개는 `공유/` 폴더에 있습니다. 대응표(번호 ↔ 사번)는 결과 폴더 밖 `private/{month}/`에 따로 있고, HR 담당자만 봅니다. 결과 폴더를 넘길 때 private 폴더는 넘기지 않습니다.',
              '이 결과는 면담 · 보상 · 업무 조정 같은 지원 조치를 위한 것이며 평가 · 징계 근거로 쓰지 않습니다.', RETAIN_NOTE]
    out_r = os.path.join(out, base_name + '_보고서.md')
    open(out_r, 'w', encoding='utf-8').write('\n'.join(lines) + '\n')
    scan = scan_out()
    leak = [(f, kind, n) for f, c in scan.items() for kind, n in c.items() if n]
    msg = f'이상 없음 (결과 폴더 파일 {len(scan)}개 · 사번 · 이름 · 생년월일 · 거주지 0건)' if not leak else '발견 — ' + ', '.join(f'{f} {kind} {n}건' for f, kind, n in leak) + ' — 공유 전 확인'
    lines = [l.replace('@@PII@@', msg) for l in lines]
    open(out_r, 'w', encoding='utf-8').write('\n'.join(lines) + '\n')

    print('상태', badge, fail_msg)
    if suggest and smode == '묻기': print(f'방식 전환 제안 {suggest} — 사용자에게 물은 뒤 --method {suggest}로 다시 실행')
    if dels: print(del_note); [print('  ', p) for p in dels[:10]]
    print('결과', out_x); print('보고서', out_r); print('대응표', out_m); print('공유 파일', len(shared))
    print('개인정보 점검', '없음' if not leak else '발견'); [print(f'   {f} {kind} {n}건') for f, kind, n in leak]
    print('개인정보 점검 표 (결과 폴더)'); [print(f'   {f}: ' + ' · '.join(f'{k} {v}' for k, v in c.items())) for f, c in sorted(scan.items())]
    i0 = lines.index('## 핵심 요약'); print('\n'.join(lines[i0 + 2: i0 + 5] + lines[i0 + 6: i0 + 7]))


if __name__ == '__main__':
    main()
