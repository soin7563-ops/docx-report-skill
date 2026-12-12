#!/usr/bin/env python3
"""build_report.py·finalize.py의 원고 해석과 정리 기능을 확인하는 테스트.

사용법:  python tests/test_build.py      (Word 없이 돌아간다. 실패하면 종료 코드 1)

코드 검토에서 찾은 문제(원고가 조용히 깨지는 경우)를 하나씩 재현해, 고친 뒤에도 다시 생기지 않는지 본다.
"""
import os
import re
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, '..', 'scripts'))

from docx import Document  # noqa: E402

import build_report as B  # noqa: E402
import finalize as F  # noqa: E402

sys.stdout.reconfigure(encoding='utf-8')
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
failures = []


def check(name, cond, detail=''):
    print(('PASS  ' if cond else 'FAIL  ') + name + ('' if cond else f'  → {detail}'))
    if not cond:
        failures.append(name)


def render(text):
    """한 문단을 그려 (보이는 글, [(링크 대상, 링크 글)], 굵은 글, refs)를 돌려준다."""
    doc = Document()
    p = doc.add_paragraph()
    refs = B.Refs()
    B.add_inline(p, text, refs)
    rels = p.part.rels
    shown, links, bold = [], [], []
    for el in p._p:
        if el.tag == W + 'r':
            t = ''.join(x.text or '' for x in el.iter(W + 't'))
            shown.append(t)
            if el.find(f'{W}rPr/{W}b') is not None:
                bold.append(t)
        elif el.tag == W + 'hyperlink':
            t = ''.join(x.text or '' for x in el.iter(W + 't'))
            rid = el.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
            links.append((rels[rid].target_ref, t))
            shown.append(t)
    return ''.join(shown), links, bold, refs


# M1: 맨 주소 뒤 마침표가 사라지지 않는다
shown, links, _, _ = render('출처는 https://a.com/x. 다음 문장')
check('M1 맨 주소 뒤 마침표 유지', shown == '출처는 https://a.com/x. 다음 문장' and links[0][0] == 'https://a.com/x', (shown, links))

# M2: <주소>로 감싸면 뒤에 붙은 조사가 주소에 들어가지 않는다
shown, links, _, _ = render('<https://example.com>에서 본다')
check('M2 <주소> 자동 링크', shown == 'https://example.com에서 본다' and links == [('https://example.com', 'https://example.com')], (shown, links))

# M3: **굵게** 안의 링크도 링크가 되고 참고문헌에 들어간다
shown, links, bold, refs = render('**자세히는 [식약처](https://www.mfds.go.kr/)를 보라**')
check('M3 굵게 안의 링크', shown == '자세히는 식약처를 보라' and links[0][0] == 'https://www.mfds.go.kr/'
      and 'https://www.mfds.go.kr/' in refs.items and '자세히는 ' in bold, (shown, links, bold))

# M4: 괄호가 든 주소
shown, links, _, _ = render('[위키](https://en.wikipedia.org/wiki/Python_(programming_language))를 보라')
check('M4 괄호 든 주소', links[0][0].endswith('Python_(programming_language)') and shown == '위키를 보라', (shown, links))

# 맨 주소가 괄호 안에 있으면 닫는 괄호는 본문으로 남는다
shown, links, _, _ = render('(https://a.com/x)')
check('맨 주소를 감싼 괄호', shown == '(https://a.com/x)' and links[0][0] == 'https://a.com/x', (shown, links))

# M5: 짧은 칸이 많아도 표가 본문 폭(16cm)을 넘지 않는다
for n_short in (9, 12):
    rows = [['C10H14O4'] * n_short + ['긴 설명이 들어가는 칸입니다 ' * 3]] * 3
    w = B.column_widths(rows)
    check(f'M5 짧은 칸 {n_short}개 + 긴 칸 → 폭 16cm', abs(sum(w) - 16.0) < 0.01 and min(w) > 0, round(sum(w), 2))
# 예시 보고서 표 4: 짧은 칸(분자식·분자량·XLogP)은 내용 전체 너비를 그대로 받아 줄바꿈되지 않는다
_md = open(os.path.join(HERE, '..', 'examples', 'otc-report', 'report.md'), encoding='utf-8').read()
_t4 = [b for b in B.parse(_md)[1] if b[0] == 'table' and 'PubChem 특성' in b[1]][0][2]
w = B.column_widths(_t4)
need = [max(B.text_cm(B.visible(r[ci])) * (1.05 if ri == 0 else 1.0) for ri, r in enumerate(_t4)) + B.CELL_PAD_CM for ci in (2, 3, 4)]
check('표 4 짧은 칸 너비 보장', all(w[ci] >= n - 1e-6 for ci, n in zip((2, 3, 4), need)) and abs(sum(w) - 16.0) < 0.01,
      ([round(x, 2) for x in w], [round(x, 2) for x in need]))
for rows in ([['a', 'b']], [['가' * 80, '나' * 80]], [['', '']], [['a', 'b', 'c'], ['d']]):
    w = B.column_widths(rows)
    check(f'칸 너비 경계 사례 {len(rows[0])}칸', abs(sum(w) - 16.0) < 0.01 and min(w) > 0, w)

# M6: 표 제목과 표 사이의 빈 줄 / 표가 없는 '표:' 문장
try:
    meta, blocks = B.parse('표: 캡션\n\n| a | b |\n|---|---|\n| 1 | 2 |\n')
except SystemExit as e:  # 멈추지 않고 실패로 기록한다
    blocks = f'SystemExit: {e}'
check('M6 표 제목 뒤 빈 줄', blocks == [('table', '캡션', [['a', 'b'], ['1', '2']])], blocks)
try:
    B.parse('표: 위와 같다고 정리할 수 있다.\n\n다음 문단\n')
    check('M6 표 없는 표: 문장은 알림', False, '조용히 지나감')
except SystemExit as e:
    check('M6 표 없는 표: 문장은 알림', '표' in str(e), e)

# M7: 날짜로 시작하는 줄은 번호 목록이 아니다
meta, blocks = B.parse('2026. 12. 12. 기준으로 정리했다.\n')
check('M7 날짜로 시작하는 줄', blocks == [('p', '2026. 12. 12. 기준으로 정리했다.')], blocks)
meta, blocks = B.parse('이 문장은 길어서\n3. 다음 줄로 이어진다.\n')
check('M7 문단 중간 숫자 줄', blocks == [('p', '이 문장은 길어서 3. 다음 줄로 이어진다.')], blocks)
meta, blocks = B.parse('1. 첫째\n2. 둘째\n')
check('번호 목록은 그대로', blocks == [('ol', ['첫째', '둘째'])], blocks)
# 항목이 소수로 시작해도 목록이다(용량을 다루는 보고서에서 흔하다)
meta, blocks = B.parse('1. 2.5mL씩 먹는다\n2. 하루 3번\n')
check('소수로 시작하는 첫 항목', blocks == [('ol', ['2.5mL씩 먹는다', '하루 3번'])], blocks)
meta, blocks = B.parse('1. 첫째\n2. 0.5g을 먹는다\n3. 셋째\n')
check('소수로 시작하는 중간 항목', blocks == [('ol', ['첫째', '0.5g을 먹는다', '셋째'])], blocks)
meta, blocks = B.parse('12. 25. 성탄절에 정리했다.\n')
check('월·일 날짜로 시작하는 줄', blocks == [('p', '12. 25. 성탄절에 정리했다.')], blocks)

# L1: 참고문헌 제목은 나중에 나온 따옴표 제목도 쓴다(순서는 처음 차례)
_, _, _, refs = render('[정상](https://a.com/s) 그리고 [b](https://b.com) [정상](https://a.com/s "전체 제목")')
check('L1 나중 따옴표 제목', list(refs.items.items()) == [('https://a.com/s', '전체 제목'), ('https://b.com', 'b')], refs.items)

# L3: 표 안 링크도 표 글자 크기
doc = Document()
p = doc.add_paragraph()
B.add_inline(p, '[a](https://a.com)', B.Refs(), size=9.5)
sz = p._p.find(f'.//{W}hyperlink//{W}sz')
check('L3 표 안 링크 글자 크기', sz is not None and sz.get(W + 'val') == '19', None if sz is None else sz.get(W + 'val'))

# 주소 바꾸기: 한글 경로는 %로, 한글 도메인은 punycode로, 이미 바뀐 %XX는 그대로
check('한글 경로', B.encode_url('https://www.law.go.kr/법령/약사법') == 'https://www.law.go.kr/%EB%B2%95%EB%A0%B9/%EC%95%BD%EC%82%AC%EB%B2%95')
check('L5 한글 도메인', B.encode_url('https://한글.kr/a').startswith('https://xn--'), B.encode_url('https://한글.kr/a'))
check('%XX 이중 변환 없음', B.encode_url('https://a.com/%EB%B2%95') == 'https://a.com/%EB%B2%95')
u = B.encode_url('https://Example.한국/x')
check('대문자 섞인 한글 도메인', u.startswith('https://example.xn--') or u.startswith('https://Example.xn--'), u)
u = B.encode_url('https://user@한글.kr:8080/a')
check('사용자·포트 있는 한글 도메인', u.startswith('https://user@xn--') and u.endswith('.kr:8080/a'), u)
check('끝의 빈 ? 유지', B.encode_url('https://a.com/path?') == 'https://a.com/path?')
try:
    B.encode_url('https://한글..kr/')
    check('잘못된 한글 도메인은 알림', False, '지나감')
except SystemExit as e:
    check('잘못된 한글 도메인은 알림', '도메인' in str(e), e)
except Exception as e:  # noqa: BLE001
    check('잘못된 한글 도메인은 알림', False, repr(e))
try:
    B.encode_url('https://[abc/x')
    check('형식이 잘못된 주소는 알림', False, '지나감')
except SystemExit as e:
    check('형식이 잘못된 주소는 알림', '주소' in str(e), e)
except Exception as e:  # noqa: BLE001
    check('형식이 잘못된 주소는 알림', False, repr(e))
sys.path.insert(0, os.path.join(HERE, '..', 'scripts'))
import check_report as C  # noqa: E402
check('검사기: 형식이 잘못된 주소는 실패', C.fetch_status('https://[abc/x') == 'InvalidURL')
check('검사기: 잘못된 한글 도메인은 실패', C.fetch_status('https://한글..kr/') == 'InvalidHost')

# 전체 만들기 + L10 문서 정보 + M8 작성자 이름의 백슬래시
with tempfile.TemporaryDirectory() as tmp:
    src = os.path.join(tmp, 'r.md')
    out = os.path.join(tmp, 'r.docx')
    with open(src, 'w', encoding='utf-8') as f:
        f.write('---\ntitle: 시험\nauthor: CORP\\hong\\1\n---\n\n# 1. 장\n\n본문 [링크](https://a.com).\n')
    meta, blocks = B.parse(open(src, encoding='utf-8').read())
    B.build(meta, blocks, tmp, out)
    core = zipfile.ZipFile(out).read('docProps/core.xml').decode()
    check('L10 작성일이 지금', '2013-12-23' not in core and 'python-docx' not in core, re.findall(r'<dcterms:created[^>]*>[^<]*', core))
    # Word가 저장하면서 넣은 계정 이름을 흉내 낸 뒤 정리한다
    with zipfile.ZipFile(out) as z:
        parts = {i.filename: z.read(i.filename) for i in z.infolist()}
    parts['docProps/core.xml'] = re.sub(rb'<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>',
                                        lambda _: '<cp:lastModifiedBy>Office 계정</cp:lastModifiedBy>'.encode(), parts['docProps/core.xml'])
    with zipfile.ZipFile(out, 'w') as z:
        for k, v in parts.items():
            z.writestr(k, v)
    try:
        F.clean_after_word(out)
        core = zipfile.ZipFile(out).read('docProps/core.xml').decode()
        settings = zipfile.ZipFile(out).read('word/settings.xml').decode()
        check('M8 백슬래시 든 작성자', '<cp:lastModifiedBy>CORP\\hong\\1</cp:lastModifiedBy>' in core and 'updateFields' not in settings, core)
    except Exception as e:  # noqa: BLE001
        check('M8 백슬래시 든 작성자', False, repr(e))

print(f'\n{"모두 통과" if not failures else f"실패 {len(failures)}개: {failures}"}')
sys.exit(1 if failures else 0)
