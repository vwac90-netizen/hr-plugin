"""대시보드에 넣을 데이터를 모은다 — 결과 엑셀(필수) + 원본 인사 데이터(선택).

- 결과 엑셀만으로 모든 화면 데이터가 나온다.
- 원본이 있으면 근거 점수(기준 7개 × 0~5점)를 본부 · 팀 단위로 더한다. private/ 대응표는 읽지 않는다
  (그래서 원본 값을 직원 한 명에게 붙이지 않는다 — DASHBOARD_PLAN.md 0장 (나)).
- 공유용 데이터에는 개인 행이 없다. 팀 단위 합계만 넣고, 5명 미만 팀은 본부별 '가린 팀 묶음' 하나로 합친다.
"""
import calendar, datetime as dt, glob, json, os, re
from xlsx_read import sheets, table

GRADES = '상중하'
_grade = lambda v: v in ('상', '중', '하')  # 빈칸 · 다른 값은 미분류('' in '상중하'가 True라 문자열 비교를 쓰지 않음)
SMALL = 5  # 이보다 작은 팀은 공유용에서 가림

# 근거 점수표 — md/평가 주요 근거 점수기준표.md (2026-12-07, 검토용)
def _band(x, cuts):
    for hi, p in cuts:
        if x < hi: return p
    return cuts[-1][1]

def _na(f):
    """빈칸(None)은 점수를 매기지 않고 None('자료 없음')을 돌려준다 — 0점은 '위험이 가장 낮음'이라 빈칸을 0으로 채우지 않는다
    (hr-risk SKILL.md '빈 칸은 0으로 채우지 않고 자료 없음'). 설문 미응답도 위험으로도 안전으로도 세지 않는다('응답하지 않을 자유')."""
    return lambda x: None if x is None else f(x)

RULES = {
    '직급': _na(lambda x: {1: 0, 2: 1, 3: 3, 4: 4}.get(int(round(x)), 5)),
    '근속연수': _na(lambda x: _band(x, [(1, 0), (2, 1), (3, 2), (5, 3), (8, 2), (12, 3), (15, 4), (1e9, 5)])),
    '인상률': _na(lambda x: 5 if x <= 0 else _band(x, [(1, 4), (2, 3), (3, 2), (5, 1), (1e9, 0)])),
    'NPS': _na(lambda x: _band(x, [(3, 5), (4, 4), (5, 3), (7, 2), (9, 1), (1e9, 0)])),
    '최근 평가': _na(lambda x: {1: 5, 2: 3, 3: 2, 4: 1, 5: 0}.get(int(round(x)), 2)),
    '승진 보류': _na(lambda x: _band(x, [(1, 0), (2, 3), (3, 4), (1e9, 5)])),
    '야근 3개월': _na(lambda x: _band(x, [(5, 0), (10, 1), (15, 2), (20, 3), (30, 4), (1e9, 5)])),
}


def _team(d, t):
    """팀 합계 칸 — s = 기준별 점수 합, m = 기준별 자료가 있는 인원(평균의 분모). n = 팀 인원."""
    return {'d': d, 't': t, 'n': 0, 's': [0] * len(RULES), 'm': [0] * len(RULES)}


def _add(t, scores):
    t['n'] += 1
    for i, p in enumerate(scores):
        if p is not None: t['s'][i] += p; t['m'][i] += 1


def _avg(s, m):
    return [round(a / b, 4) if b else None for a, b in zip(s, m)]

NAME_PATTERNS = (  # 결과 엑셀 이름 — 원문(prompt10)과 지금 hr-risk 이름 둘 다 읽는다
    (re.compile(r'퇴직위험_결과_(\d{4})(\d{2})$'), 'ym'),
    (re.compile(r'퇴직위험_(\d{4}-\d{2}-\d{2})_(.+)$'), 'date'),
)


def find_result(arg=None):
    """파일이면 그대로, 폴더면 그 안에서, 없으면 결과/ 아래 가장 최근 달에서 결과 엑셀을 찾는다."""
    if arg and os.path.isfile(arg): return arg
    d = arg or max((p for p in glob.glob(os.path.join('결과', '*')) if re.search(r'\d{4}-\d{2}$', p)), default=None)
    if not d or not os.path.isdir(d): return None
    xs = [p for p in glob.glob(os.path.join(d, '퇴직위험_*.xlsx')) if any(rx.match(os.path.basename(p)[:-5]) for rx, _ in NAME_PATTERNS)]
    return sorted(xs, key=os.path.getmtime)[-1] if xs else None


def _asof_target(base, st, asof):
    for rx, kind in NAME_PATTERNS:
        m = rx.match(base)
        if not m: continue
        if kind == 'date': return asof or m.group(1), m.group(2)
        y, mo = int(m.group(1)), int(m.group(2))
        return asof or f'{y:04d}-{mo:02d}-{calendar.monthrange(y, mo)[1]:02d}', str(st.get('예측 대상', ''))
    return asof or '', str(st.get('예측 대상', ''))


# 주요 근거 값 → 점수(점수기준표 4장 '주요 근거에 쓰는 법'). 단위가 맞을 때만 — 같은 이름의 C 모델 지표 값(예: '야근 3개월 0.5')은 점수 없음
_VAL = {
    '직급': (r'L(\d+)$', float), '근속연수': (r'([\d.]+)년$', float), '인상률': (r'(-?[\d.]+)%$', float), 'NPS': (r'([\d.]+)$', float),
    '최근 평가': (r'([SABCD])$', lambda g: {'S': 5, 'A': 4, 'B': 3, 'C': 2, 'D': 1}[g]), '승진 보류': (r'(\d+)회$', float), '야근 3개월': (r'([\d.]+)시간$', float),
}
def _fmt(k, x):
    """근거 값 → 화면 글자(주요 근거와 같은 모양). 빈 칸은 '자료 없음'."""
    if x is None: return '자료 없음'
    n = lambda v: f'{v:.1f}'.rstrip('0').rstrip('.')
    return {'직급': lambda: f'L{x:.0f}', '근속연수': lambda: f'{x:.1f}년', '인상률': lambda: n(x) + '%',
            '최근 평가': lambda: {5: 'S', 4: 'A', 3: 'B', 2: 'C', 1: 'D'}.get(int(round(x)), n(x)),
            '승진 보류': lambda: f'{x:.0f}회', '야근 3개월': lambda: f'{x:.1f}시간'}.get(k, lambda: n(x))()


def why_score(k, v):
    if k not in _VAL or not v: return None
    m = re.match(_VAL[k][0], str(v).strip())
    return RULES[k](_VAL[k][1](m.group(1))) if m else None


def _why(t):
    """'근속연수 4.6년 · 직급 L3' → [['근속연수', '4.6년'], ['직급', 'L3']] (값이 없는 근거는 이름만)"""
    out = []
    for it in [x.strip() for x in str(t).replace('반려 · 취소', '반려·취소').split(' · ') if x.strip()]:
        k, _, v = it.rpartition(' ')
        out.append([k, v] if k and it not in RULES and re.match(r'[-+\d.]|[A-Z]$|L\d', v) else [it, ''])
    return out


def load_result(path, asof=None):
    d = os.path.dirname(path); base = os.path.basename(path)[:-5]
    X = sheets(path)
    st = {r[0]: (r[1] if len(r) > 1 else '') for r in X['상태'] if r}
    _, emp = table(X['직원']); _, org = table(X['조직'])
    head = X['직원'][0]
    col = lambda p: next(k for k in head if str(k).startswith(p))
    gcol, acol, ccol = col('등급'), col('점수 A'), col('점수 C')
    asof, target = _asof_target(base, st, asof)
    cmp_rows, on = [], False
    for r in X.get('검증', []):
        if r and r[0] == '[방식 비교]': on = True; continue
        if on:
            if not r or (isinstance(r[0], str) and r[0].startswith('[')): break
            r = (list(r) + [''] * 6)[:6]
            if r[0] != '방식' and re.fullmatch(r'[\d.]+', str(r[1]).strip()): cmp_rows.append(r[:5])
    # 검증 근거(배지 '검증 통과'를 누르면 보이는 창) — 결과 엑셀 '검증' · '기준' 시트 값 그대로, 다시 계산하지 않는다
    vf = {'meta': {}, 'title': '', 'rows': [], 'rule': '', 'time': [], 'limit': ''}
    sec_ = ''
    for r in X.get('검증', []):
        if not r: continue
        h = str(r[0]); v = r[1] if len(r) > 1 else ''
        if h.startswith('['): sec_ = h; vf['title'] = h.strip('[]') if '등급별' in h else vf['title']; continue
        if not sec_:
            if h != '항목': vf['meta'][h] = v
        elif '등급별' in sec_:
            if h in GRADES and len(r) >= 5: vf['rows'].append([h] + list(r[1:5]))
            elif h == '통과 기준': vf['rule'] = str(v)
        elif '미래 정보' in sec_ and h != '시트' and len(r) >= 6: vf['time'].append([h, r[3], r[5]])
        elif '한계' in sec_ and h == '한계': vf['limit'] = str(v)
    crit = {r[0]: (r[1] if len(r) > 1 else '') for r in X.get('기준', []) if r}
    vf['eval'] = str(crit.get('평가 방식', '') or ''); vf['ratio'] = str(crit.get('비율 설정', '') or '')
    acts = {}
    for f in glob.glob(os.path.join(d, '공유', '팀장_*.md')):
        L = open(f, encoding='utf-8').read().splitlines()
        m = re.match(r'# 조치 방향 — (\S+) (\S+) ', L[0]) if L else None
        if m: acts[(m.group(1), m.group(2))] = next((l[2:] for l in L if l.startswith('- ')), '')
    # 근거 값(번호별 기준 7개 값) — 최신 hr-risk 결과에만 있다. 없으면 None → 개인은 주요 근거 값만, 팀 평균은 원본이 있어야 나옴
    vals = None
    if X.get('근거 값'):
        vh, vr = X['근거 값'][0], X['근거 값'][1:]
        if all(a in vh for a in RULES):
            num = lambda v: None if v is None or str(v).strip() == '' else float(v)
            vals = {str(r[0]): [num((list(r) + [None] * len(vh))[vh.index(a)]) for a in RULES] for r in vr if r and r[0]}
    sw = os.path.join(d, base + '_전환제안.json')
    report = base + '_보고서.md'
    return {
        'dir': d, 'base': base, 'file': os.path.basename(path), 'asof': asof, 'target': target, 'st': st,
        'emp': emp, 'org': org, 'gcol': gcol, 'acol': acol, 'ccol': ccol, 'cmp': cmp_rows, 'acts': acts, 'vals': vals,
        'vf': vf, 'switch': json.load(open(sw, encoding='utf-8')) if os.path.exists(sw) else None,
        'report': report if os.path.exists(os.path.join(d, report)) else None,
    }


def load_origin(src, asof, root):
    """원본 인사 데이터 → 팀별 근거 점수 합계. 사번 · 이름은 돌려주는 값에 넣지 않고, 점검용 목록(secret)으로만 따로 준다."""
    import sys
    sys.path.insert(0, os.path.join(root, 'hr-risk', 'scripts'))
    import hr_risk as H  # hr-risk의 지표 계산을 그대로 쓴다(읽기만, 고치지 않음)
    X = H.load(src); E, F, _ = H.features(X, dt.date.fromisoformat(asof))
    teams = {}
    for k in E:
        key = (str(E[k].get('division_name', '')), str(E[k].get('org_unit_name', '')))
        _add(teams.setdefault(key, _team(*key)), [RULES[c](F[k].get(c)) for c in RULES])
    secret = {'id': {str(k) for k in E}, 'name': {str(r.get('name')) for r in X.get('v_employees_current', []) if r.get('name')}}
    return {'axes': list(RULES), 'teams': list(teams.values()), 'n': len(E)}, secret


def _ref(st):
    return [[k.strip(), float(v)] for k, v in re.findall(r'([^·()]+?)\s*\(([+-][\d.]+)\)', str(st.get('참고 지표(기준 밖 강한 신호)', '')))]


def _vf(v, hr):
    """검증 근거. 공유용에는 등급별 인원 · 퇴사 수를 넣지 않고 비율 · 배수만 둔다."""
    rows = [[g, n, k, rt, x] if hr else [g, '', '', rt, x] for g, n, k, rt, x in v['rows']]
    return {**v, 'rows': rows, 'time': v['time'] if hr else [], 'hr': hr}


def build(R, hr, origin=None):
    """화면 하나(HR용 또는 공유용)에 넣을 데이터. 공유용에는 개인 행이 없다."""
    st = R['st']; g, a, c = R['gcol'], R['acol'], R['ccol']
    size = {(o['본부'], o['팀']): int(o['인원'] or 0) for o in R['org']}
    small = {k for k, n in size.items() if n < SMALL}
    meta = {
        'hr': hr, 'asof': R['asof'], 'target': R['target'], 'method': str(st.get('등급 방식', '')),
        'ok': str(st.get('상태', '')).startswith('✅'), 'fail': str(st.get('못 넘은 기준', '') or ''),
        'file': R['file'], 'src': origin is not None, 'n': len(R['emp']), 'teams': len(R['org']),
        'report': R['report'] if hr else None, 'small': SMALL, 'axes': list(RULES),
        'nolabel': '라벨 없음' in str(st.get('상태', '')), 'vf': _vf(R['vf'], hr),
        # 지금 등급 방식의 AUC — 검증 라벨 옆 숫자(공유용에도). '검증' 시트 [방식 비교] 값 그대로
        'auc': next((r[1] for r in R['cmp'] if str(st.get('등급 방식', '')).strip() and str(r[0]).strip().startswith(str(st.get('등급 방식', '')).strip())), None),
    }
    org = []
    for o in R['org']:
        k = (o['본부'], o['팀']); hide = (not hr) and k in small
        org.append({'d': o['본부'], 't': o['팀'], 'n': size[k], 'og': str(o.get('조직 등급', '')), 'act': R['acts'].get(k, ''), 'small': hide,
                    'c': None if hide else {x: int(o[x] or 0) for x in GRADES}})
    if hr:
        units = [{'id': r['번호'], 'd': r['본부'], 't': r['팀'], 'lv': str(r['직급']), 'st': str(r['상태']), 'g': r[g] if _grade(r[g]) else '',
                  'a': int(r[a]) if str(r[a]).strip() != '' else None, 'c': r[c], 'w': _why(r['주요 근거']), 'act': r['조치 방향']} for r in R['emp']]
        for u in units:
            u['dk'] = [x[0] for x in u['w']]
            for x in u['w']: x.append(why_score(x[0], x[1]))
            v = (R['vals'] or {}).get(str(u['id']))  # 기준 7개 [값 글자, 점수] — HR용에만 넣는다
            if v: u['x'] = [[_fmt(k, x), RULES[k](x)] for k, x in zip(RULES, v)]
    else:
        grp = {}
        for r in R['emp']:
            k = (r['본부'], r['팀']); key = (k[0], None) if k in small else k
            u = grp.setdefault(key, {'d': key[0], 't': key[1], 'n': 0, 'u': 0, 'c': {x: 0 for x in GRADES}, 'h': {x: [0] * 8 for x in GRADES}, 'dr': {}})
            u['n'] += 1  # 빈 등급도 전체 인원에 넣고 미분류('u')로 센다 — 상 · 중 · 하 칸과 그림에는 넣지 않는다
            if _grade(r[g]):
                u['c'][r[g]] += 1
                if str(r[a]).strip() != '': u['h'][r[g]][min(max(int(r[a]), 0), 7)] += 1  # 빈 점수는 0점 칸에 넣지 않음
            else: u['u'] += 1
            if r[g] == '상':
                for nm, _ in _why(r['주요 근거']): u['dr'][nm] = u['dr'].get(nm, 0) + 1
        units = list(grp.values())
    hx = None
    teams_src = origin['teams'] if origin else None
    if not origin and R['vals']:  # 원본이 없으면 결과 엑셀의 근거 값으로 팀 합계를 만든다(원본으로 센 것과 같은 값)
        acc = {}
        for r in R['emp']:
            v = R['vals'].get(str(r['번호']))
            if not v: continue
            _add(acc.setdefault((r['본부'], r['팀']), _team(r['본부'], r['팀'])), [RULES[k](x) for k, x in zip(RULES, v)])
        teams_src = list(acc.values())
    meta['hxsrc'] = '원본' if origin else ('결과' if teams_src else None)
    if teams_src:
        tm, dv, al = {}, {}, _team('', '')
        for t in teams_src:
            k = (t['d'], t['t']); key = (k[0], None) if (not hr and k in small) else k
            for x in (tm.setdefault(key, _team(*key)), dv.setdefault(k[0], _team(k[0], None)), al):
                x['n'] += t['n']; x['s'] = [p + q for p, q in zip(x['s'], t['s'])]; x['m'] = [p + q for p, q in zip(x['m'], t['m'])]
        # 평균은 기준마다 '자료가 있는 인원'으로 나눈다(빈칸을 0으로 세지 않음). 본부 · 회사 평균도 여기서 낸다.
        # 공유용에는 평균만 넣고 합계 s · 응답 수 m은 넣지 않는다 — 작은 팀에서 누가 설문에 답하지 않았는지 짐작할 수 있기 때문.
        out = lambda x: {'n': x['n'], 'v': _avg(x['s'], x['m']), **({'m': x['m']} if hr else {})}
        hx = {'axes': list(RULES), 'teams': [{'d': x['d'], 't': x['t'], **out(x)} for x in tm.values()],
              'div': {d: out(x) for d, x in dv.items()}, 'all': out(al)}
    data = {'meta': meta, 'ref': _ref(st), 'org': org, 'units': units, 'hx': hx}
    if hr:
        data['cmp'] = R['cmp']; data['switch'] = R['switch']
    return data
