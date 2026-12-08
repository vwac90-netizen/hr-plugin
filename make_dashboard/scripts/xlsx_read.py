"""hr-risk가 쓴 엑셀(inlineStr · 숫자)을 표준 라이브러리만으로 읽는다."""
import html, re, zipfile
import xml.etree.ElementTree as ET

M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
e = lambda x: html.escape('' if x is None else str(x))


def sheets(path):
    """시트 이름 → 행 목록(각 행은 값 목록)."""
    z = zipfile.ZipFile(path)
    names = re.findall(r'<sheet name="([^"]+)"', z.read('xl/workbook.xml').decode('utf-8'))
    out = {}
    for i, n in enumerate(names, 1):
        rows = []
        for r in ET.fromstring(z.read(f'xl/worksheets/sheet{i}.xml')).iter(M + 'row'):
            row = {}
            for c in r.iter(M + 'c'):
                col = re.match(r'[A-Z]+', c.get('r')).group(); idx = 0
                for ch in col: idx = idx * 26 + ord(ch) - 64
                t = ''.join(x.text or '' for x in c.iter(M + 't')) if c.get('t') == 'inlineStr' else (c.find(M + 'v').text if c.find(M + 'v') is not None else '')
                if c.get('t') != 'inlineStr':
                    try: f = float(t); t = int(f) if f.is_integer() else f
                    except (TypeError, ValueError): pass
                row[idx - 1] = t
            rows.append([row.get(j, '') for j in range(max(row) + 1)] if row else [])
        out[html.unescape(n)] = rows
    return out


def table(rows):
    """첫 행 = 머리. 빈 행이나 '['로 시작하는 행에서 멈춘다."""
    head = rows[0]; body = []
    for r in rows[1:]:
        if not r or (isinstance(r[0], str) and r[0].startswith('[')): break
        body.append(dict(zip(head, r + [''] * (len(head) - len(r)))))
    return head, body
