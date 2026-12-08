"""make_dashboard — hr-risk 결과 엑셀로 HR 리스크 대시보드 HTML 2개를 만든다 (파이썬 표준 라이브러리만).

  python make_dashboard/scripts/make_dashboard.py [--result <결과 엑셀 또는 결과 폴더>] [--source <원본 인사 데이터>] [--asof YYYY-MM-DD]

- dashboard.html       : HR 담당자용 — 대시보드 그림 · 인원 · 본부 · 조직 · 근거 점수 · 직원(R-번호) · 공통 필터 · HR 메모 · 방식 전환 팝업
- dashboard_share.html : 공유용 — 본부 · 팀 요약만(직원 행 · 번호 · 메모 없음, 5명 미만 팀 가림)
두 파일은 결과 엑셀과 같은 폴더에 생긴다. 외부 주소 없음. private/ 대응표는 읽지 않는다.
기획서: make_dashboard/DASHBOARD_PLAN.md
"""
import argparse, glob, os, re, sys
sys.stdout.reconfigure(encoding='utf-8')
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from xlsx_read import sheets, table, e  # noqa: F401  (시안 코드가 MD.sheets · MD.table · MD.e로 씀)
from dash_page import SCORE_NOTE, RETAIN_NOTE, render  # noqa: F401
import dash_data

ROOT = os.path.abspath(os.path.join(HERE, '..', '..'))
OUT = ('dashboard.html', 'dashboard_share.html')


def trend(R):
    """같은 결과/ 아래 다른 달 결과로 월별 상 · 중 · 하 인원(회사 전체). 한 달뿐이면 이유를 적는다."""
    top = os.path.dirname(R['dir']); rows = []
    for d in sorted(p for p in glob.glob(os.path.join(top, '*')) if re.search(r'\d{4}-\d{2}$', p)):
        x = dash_data.find_result(d)
        if not x: continue
        try:
            X = sheets(x); _, emp = table(X['직원']); g = next(k for k in X['직원'][0] if str(k).startswith('등급'))
            rows.append({'m': os.path.basename(d), 'c': {k: sum(1 for r in emp if r[g] == k) for k in dash_data.GRADES}, 'n': len(emp)})
        except Exception as ex:  # 다른 달 파일이 깨져도 이번 달 대시보드는 만든다
            print('월별 변화: 읽지 못함', x, ex)
    return rows


def check(path, hr, secret):
    t = open(path, encoding='utf-8').read()
    r = {'외부 주소': len(re.findall(r'https?://|src="//|href="//', t)), '<a': len(re.findall(r'<a[\s>]', t)),
         'R-번호': len(re.findall(r'R-\d{3}', t)), '메모 코드': t.count('hrdash-memo')}
    if secret:
        r['사번'] = sum(t.count(s) for s in secret['id'] if len(s) >= 4)
        r['이름'] = sum(t.count(s) for s in secret['name'] if len(s) >= 2)
    bad = r['외부 주소'] or r['<a'] or r.get('사번') or r.get('이름') or (not hr and (r['R-번호'] or r['메모 코드']))
    return r, not bad


def main():
    ap = argparse.ArgumentParser(description='hr-risk 결과로 HR 리스크 대시보드 HTML 2개를 만든다')
    ap.add_argument('--result', '--dir', dest='result', help='결과 엑셀 또는 결과 폴더(안 주면 결과/ 아래 가장 최근 달)')
    ap.add_argument('--source', help='원본 인사 데이터 엑셀(선택) — 있으면 근거 점수를 본부 · 팀 단위로 보여 줌')
    ap.add_argument('--asof', help='기준일 YYYY-MM-DD (결과 파일 이름에 날짜가 없을 때)')
    a = ap.parse_args()
    path = dash_data.find_result(a.result)
    if not path: sys.exit('결과 엑셀(퇴직위험_*.xlsx)을 찾지 못했습니다 — 먼저 hr-risk를 실행하세요.')
    R = dash_data.load_result(path, a.asof)
    if not re.fullmatch(r'\d{4}-\d{2}-\d{2}', R['asof'] or ''): sys.exit('기준일을 알 수 없습니다 — --asof YYYY-MM-DD를 주세요.')
    origin = secret = None
    if a.source:
        if not os.path.isfile(a.source): sys.exit(f'원본 파일이 없습니다: {a.source}')
        # 예외 규칙 5-1: 개요 시트 기준일 확인 — 다르거나 확인할 수 없으면 두 파일 모두 만들지 않고 멈춤
        sys.path.insert(0, os.path.join(ROOT, 'hr-risk', 'scripts')); import hr_risk as H
        meta = {r.get('항목'): r.get('내용') for r in H.load(a.source).get('개요', [])}
        src_asof = str(H.todate(meta.get('기준일')) or '')
        fix = '같은 기준일의 결과와 원본을 넣거나, --source 없이 결과만으로 만드세요.'
        if not src_asof:
            sys.exit(f'원본 기준일을 확인할 수 없습니다: 원본 개요 시트에 기준일이 없습니다(결과 {R["asof"]}) — 대시보드를 만들지 않았습니다. {fix}')
        if src_asof != R['asof']:
            sys.exit(f'기준일이 다릅니다: 결과 {R["asof"]} · 원본 개요 시트 {src_asof} — 대시보드를 만들지 않았습니다. {fix}')
        origin, secret = dash_data.load_origin(a.source, R['asof'], ROOT)
        if origin['n'] != len(R['emp']): print(f'주의: 원본 대상 {origin["n"]}명 · 결과 {len(R["emp"])}명 — 근거 점수는 원본 기준으로 셉니다.')
    tr = trend(R)
    ok_all = True
    for name, hr in zip(OUT, (True, False)):
        d = dash_data.build(R, hr, origin); d['trend'] = tr
        p = os.path.join(R['dir'], name)
        open(p, 'w', encoding='utf-8', newline='\n').write(render(d))
        r, ok = check(p, hr, secret); ok_all &= ok
        masked = sum(1 for o in d['org'] if o['small'])
        print(f'{p}  ' + ' · '.join(f'{k} {v}' for k, v in r.items()) + f' · 원본 사용 {"예" if origin else "아니오"}' + ('' if hr else f' · {dash_data.SMALL}명 미만 팀 가림 {masked}곳') + ('  ✅' if ok else '  ⚠ 점검 실패'))
    if not ok_all: sys.exit('점검 실패 — 위 줄을 확인하세요(공유하지 마세요).')


if __name__ == '__main__':
    main()
