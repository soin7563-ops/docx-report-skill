#!/usr/bin/env python3
"""DOCX 보고서가 규칙(references/rules.md)을 지켰는지 검사한다.

사용법:
    python scripts/check_report.py 보고서.docx [--check-urls]

R1~R5는 통과/실패, R6(사람이 읽기 쉬운 글)은 경고로 알려 준다. 실패가 하나라도 있으면 종료 코드 1.
"""
import argparse
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
import zipfile

from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PR = 'http://schemas.openxmlformats.org/package/2006/relationships'
NS = {'w': W, 'r': R, 'pr': PR}
URL_RE = re.compile(r'https?://\S+')

results = []  # (규칙, 'PASS'|'FAIL'|'WARN', 내용)


def add(rule, ok, msg, warn=False):
    results.append((rule, 'PASS' if ok else ('WARN' if warn else 'FAIL'), msg))


def q(tag):
    p, t = tag.split(':')
    return f'{{{NS[p]}}}{t}'


def text_of(el):
    """필드 명령(instrText)은 빼고 화면에 보이는 글자만 모은다."""
    return ''.join(t.text or '' for t in el.iter(q('w:t')))


STYLE_NAMES = {}  # styleId → 스타일 이름(소문자). 한국어 Word는 저장할 때 styleId를 바꿀 수 있어 이름으로 비교한다.


def style_of(p):
    """문단 스타일의 이름(소문자, 예: 'heading 1', 'title', 'caption')."""
    s = p.find('w:pPr/w:pStyle', NS)
    if s is None:
        return 'normal'
    sid = s.get(q('w:val'))
    return STYLE_NAMES.get(sid, sid).lower()


class Docx:
    def __init__(self, path):
        self.z = zipfile.ZipFile(path)
        self.doc = etree.fromstring(self.z.read('word/document.xml'))
        self.body = self.doc.find('w:body', NS)
        self.rels = self._rels('word/_rels/document.xml.rels')
        self.styles = etree.fromstring(self.z.read('word/styles.xml'))
        for st in self.styles.findall('w:style', NS):
            name = st.find('w:name', NS)
            if name is not None:
                STYLE_NAMES[st.get(q('w:styleId'))] = name.get(q('w:val'))

    def _rels(self, name):
        if name not in self.z.namelist():
            return {}
        root = etree.fromstring(self.z.read(name))
        return {r.get('Id'): (r.get('Target'), r.get('TargetMode'), r.get('Type')) for r in root.findall('pr:Relationship', NS)}

    def part(self, target):
        return etree.fromstring(self.z.read('word/' + target))


def sections(d):
    """본문을 구역별 블록(p/tbl)으로 나누고 각 구역의 sectPr을 돌려준다."""
    out, cur = [], []
    for child in d.body:
        if child.tag == q('w:sectPr'):
            out.append((cur, child)); cur = []
            continue
        cur.append(child)
        sp = child.find('w:pPr/w:sectPr', NS) if child.tag == q('w:p') else None
        if sp is not None:
            out.append((cur, sp)); cur = []
    return out


def check_r1(d, check_urls):
    rule = 'R1 출처 링크'
    # 1) 링크가 아닌 맨 주소
    bare = []
    for t in d.body.iter(q('w:t')):
        if not URL_RE.search(t.text or ''):
            continue
        anc = t.getparent()
        while anc is not None and anc.tag != q('w:hyperlink'):
            anc = anc.getparent()
        if anc is None:
            bare.append((t.text or '')[:60])
    add(rule, not bare, '링크가 아닌 맨 주소 없음' if not bare else f'링크가 아닌 주소 {len(bare)}곳: {bare[:3]}')
    # 2) 외부 링크가 모두 http(s)로 연결되는지
    links, broken = [], []
    for hl in d.body.iter(q('w:hyperlink')):
        rid = hl.get(q('r:id'))
        if rid is None:
            continue  # 목차 같은 문서 안 이동 링크
        target = d.rels.get(rid)
        if not target or target[1] != 'External' or not re.match(r'https?://', target[0]):
            broken.append(rid)
        else:
            links.append((hl, target[0]))
    add(rule, links and not broken, f'클릭 가능한 외부 링크 {len(links)}개' if not broken else f'연결이 잘못된 링크 {len(broken)}개')
    # 3) 본문 링크가 참고문헌에 모두 있는지
    heads = [p for p in d.body.iter(q('w:p')) if style_of(p) == 'heading 1']
    ref_head = heads[-1] if heads else None
    if not links:
        add(rule, False, '본문에 출처 링크가 하나도 없음(참고문헌을 만들 수 없음)')
    elif ref_head is None:
        add(rule, False, '참고문헌 장을 찾지 못함')
    else:
        after = False
        body_urls, ref_urls = set(), set()
        ref_title = text_of(ref_head)
        for p in d.body.iter(q('w:p')):
            if p is ref_head:
                after = True
                continue
            for hl in p.iter(q('w:hyperlink')):
                rid = hl.get(q('r:id'))
                if rid and rid in d.rels:
                    (ref_urls if after else body_urls).add(d.rels[rid][0])
        missing = body_urls - ref_urls
        add(rule, ref_urls and not missing,
            f"'{ref_title}'에 본문 출처 {len(body_urls)}개가 모두 있음 (참고문헌 {len(ref_urls)}개)" if not missing else f'참고문헌에 빠진 출처 {len(missing)}개: {sorted(missing)[:3]}')
    # 4) (선택) 주소가 실제로 열리는지
    if check_urls:
        bad = []
        for url in sorted({u for _, u in links}):
            code = fetch_status(url)
            if not (isinstance(code, int) and code < 400):
                bad.append(f'{url} → {code}')
        add(rule, not bad, f'링크 {len({u for _, u in links})}개 모두 열림' if not bad else f'열리지 않는 링크 {len(bad)}개: {bad[:3]}')


def fetch_status(url):
    headers = {'User-Agent': 'Mozilla/5.0 (report-link-check)'}
    # 한글 주소도 열 수 있게 한다: 도메인은 IDNA(punycode)로, 경로·쿼리의 비ASCII 글자는 %로(이미 바뀐 %XX는 그대로)
    try:
        netloc = urllib.parse.urlsplit(url).netloc
    except ValueError:
        return 'InvalidURL'
    hostport = netloc.rsplit('@', 1)[-1]
    host = hostport if hostport.startswith('[') else hostport.rsplit(':', 1)[0] if ':' in hostport else hostport
    if not host.isascii():
        try:
            new_host = host.encode('idna').decode('ascii')
        except UnicodeError:
            return 'InvalidHost'
        url = url.replace(netloc, netloc[:len(netloc) - len(hostport)] + hostport.replace(host, new_host, 1), 1)
    url = urllib.parse.quote(url, safe=":/?#[]@!$&'()*+,;=%-._~")
    for method in ('HEAD', 'GET'):
        try:
            req = urllib.request.Request(url, method=method, headers=headers)
            with urllib.request.urlopen(req, timeout=20) as res:
                return res.status
        except urllib.error.HTTPError as e:
            # HEAD에 404 등을 주면서 GET으로는 잘 열리는 사이트가 있다(예: 국가법령정보센터).
            # 그래서 HEAD가 실패하면 판단하지 않고 GET으로 다시 확인한다.
            if method == 'HEAD':
                continue
            return e.code
        except Exception as e:  # noqa: BLE001
            if method == 'HEAD':
                continue
            return type(e).__name__
    return 'unknown'


def hf_text(d, sect, kind):
    """구역의 기본 머리글/바닥글 내용(글자, 필드 명령)."""
    ref = sect.find(f'w:{kind}Reference[@w:type="default"]', NS)
    if ref is None:
        return None
    target = d.rels.get(ref.get(q('r:id')))
    if not target:
        return None
    part = d.part(target[0])
    instr = ''.join(t.text or '' for t in part.iter(q('w:instrText')))
    simple = ' '.join(f.get(q('w:instr')) or '' for f in part.iter(q('w:fldSimple')))
    return text_of(part).strip(), (instr + ' ' + simple).upper()


def check_r2_r3(d):
    secs = sections(d)
    if len(secs) < 2:
        add('R2 쪽 번호·머리글', False, '표지가 본문과 다른 구역으로 나뉘어 있지 않음')
        return secs
    cover_blocks, cover_sect = secs[0]
    body_sect = secs[-1][1]
    # 표지에는 머리글·쪽 번호가 없어야 한다
    cover_header = hf_text(d, cover_sect, 'header')
    cover_footer = hf_text(d, cover_sect, 'footer')
    empty = lambda x: x is None or (not x[0] and 'PAGE' not in x[1])
    add('R2 쪽 번호·머리글', empty(cover_header) and empty(cover_footer), '표지에 머리글·쪽 번호 없음' if empty(cover_header) and empty(cover_footer) else '표지에 머리글이나 쪽 번호가 있음')
    footer = hf_text(d, body_sect, 'footer')
    add('R2 쪽 번호·머리글', bool(footer and 'PAGE' in footer[1]), '본문 바닥글에 쪽 번호 필드 있음' if footer and 'PAGE' in footer[1] else '본문 바닥글에 쪽 번호가 없음')
    header = hf_text(d, body_sect, 'header')
    add('R2 쪽 번호·머리글', bool(header and header[0]), f"본문 머리글: '{header[0]}'" if header and header[0] else '본문 머리글이 비어 있음')
    pg = body_sect.find('w:pgNumType', NS)
    add('R2 쪽 번호·머리글', pg is not None and pg.get(q('w:start')) == '1', '표지 다음 쪽부터 1쪽' if pg is not None and pg.get(q('w:start')) == '1' else '본문 쪽 번호가 1부터 시작하지 않음')

    # R3 표지와 자동 목차
    titles = [text_of(p) for p in cover_blocks if p.tag == q('w:p') and style_of(p) == 'title' and text_of(p).strip()]
    add('R3 표지·목차', bool(titles), f"표지 제목: '{titles[0]}'" if titles else '표지에 제목(Title 스타일)이 없음')
    instr = ' '.join(t.text or '' for t in d.body.iter(q('w:instrText')))
    has_toc = ' TOC ' in f' {instr} '
    add('R3 표지·목차', has_toc, '목차 필드 있음' if has_toc else '목차 필드가 없음')
    # 갱신된 목차는 각 항목이 본문 제목으로 가는 링크(_Toc… 책갈피)로 채워진다
    toc_links = [hl for hl in d.body.iter(q('w:hyperlink')) if (hl.get(q('w:anchor')) or '').startswith('_Toc')]
    n_heads = sum(1 for p in d.body.iter(q('w:p')) if style_of(p) in ('heading 1', 'heading 2', 'heading 3'))
    add('R3 표지·목차', len(toc_links) > 0 and len(toc_links) >= n_heads,
        f'목차 항목 {len(toc_links)}개 = 제목 {n_heads}개(갱신됨)' if toc_links and len(toc_links) >= n_heads
        else (f'목차 항목 {len(toc_links)}개 < 제목 {n_heads}개 → scripts/finalize.py 다시 실행' if toc_links else '목차가 아직 갱신되지 않음 → scripts/finalize.py 실행'))
    return secs


def check_r4(d):
    rule = 'R4 표·그림 번호'
    children = list(d.body)
    n_tab = n_fig = 0
    problems = []
    for idx, el in enumerate(children):
        if el.tag == q('w:tbl'):
            n_tab += 1
            prev = children[idx - 1] if idx > 0 else None
            cap = text_of(prev).strip() if prev is not None and prev.tag == q('w:p') else ''
            if not re.match(rf'^표\s*{n_tab}\.', cap):
                problems.append(f'표 {n_tab}: 위 제목이 "표 {n_tab}."로 시작하지 않음 ("{cap[:20]}")')
            first = el.find('w:tr', NS)
            if first is None or first.find('w:trPr/w:tblHeader', NS) is None:
                problems.append(f'표 {n_tab}: 머리글 줄 반복 설정 없음')
            cells = first.findall('w:tc', NS) if first is not None else []
            if not cells or any(c.find('w:tcPr/w:shd', NS) is None for c in cells):
                problems.append(f'표 {n_tab}: 머리글 줄 음영 없음')
        elif el.tag == q('w:p') and el.find('.//w:drawing', NS) is not None:
            n_fig += 1
            nxt = children[idx + 1] if idx + 1 < len(children) else None
            cap = text_of(nxt).strip() if nxt is not None and nxt.tag == q('w:p') else ''
            if not re.match(rf'^그림\s*{n_fig}\.', cap):
                problems.append(f'그림 {n_fig}: 아래 제목이 "그림 {n_fig}."로 시작하지 않음 ("{cap[:20]}")')
    add(rule, not problems, f'표 {n_tab}개·그림 {n_fig}개 모두 번호와 제목 있음' if not problems else '; '.join(problems[:4]))


def check_r5(d, secs):
    rule = 'R5 서식'
    probs = []
    for _, sect in secs:
        sz = sect.find('w:pgSz', NS)
        mar = sect.find('w:pgMar', NS)
        if sz is None or abs(int(sz.get(q('w:w'))) - 11906) > 20 or abs(int(sz.get(q('w:h'))) - 16838) > 20:
            probs.append('용지가 A4가 아님')
        if mar is None or any(abs(int(mar.get(q(f'w:{k}'))) - 1417) > 20 for k in ('top', 'bottom', 'left', 'right')):
            probs.append('여백이 2.5cm가 아님')
    # 기본 문단 스타일(Normal). 한국어 Word는 저장할 때 styleId를 'a1' 등으로 바꾸므로 default 표시로 찾는다.
    normal = d.styles.find('w:style[@w:type="paragraph"][@w:default="1"]', NS)
    fonts = normal.find('w:rPr/w:rFonts', NS) if normal is not None else None
    if fonts is None or fonts.get(q('w:eastAsia')) != '맑은 고딕':
        probs.append('본문 글꼴이 맑은 고딕이 아님')
    sz = normal.find('w:rPr/w:sz', NS) if normal is not None else None
    if sz is None or sz.get(q('w:val')) != '21':
        probs.append('본문 글자 크기가 10.5pt가 아님')
    add(rule, not probs, 'A4, 여백 2.5cm, 맑은 고딕 10.5pt' if not probs else ', '.join(sorted(set(probs))))


def check_r6(d, secs):
    rule = 'R6 읽기 쉬운 글'
    long_sent, long_para = [], []
    body_blocks = secs[-1][0] if secs else list(d.body)
    for el in body_blocks:
        if el.tag != q('w:p'):
            continue
        st = style_of(el)
        if st.startswith('heading') or st in ('caption', 'title', 'subtitle') or st.startswith('toc'):
            continue
        txt = text_of(el).strip()
        if not txt or txt.startswith('['):  # 참고문헌 항목
            continue
        if len(txt) > 400:
            long_para.append(txt[:30])
        for s in re.split(r'(?<=[.!?])\s+', txt):
            if len(s) > 100:
                long_sent.append(s[:40])
    add(rule, not long_sent, '100자를 넘는 문장 없음' if not long_sent else f'100자를 넘는 문장 {len(long_sent)}개: ' + ' / '.join(f'"{s}…"' for s in long_sent[:3]), warn=True)
    add(rule, not long_para, '400자를 넘는 문단 없음' if not long_para else f'400자를 넘는 문단 {len(long_para)}개: ' + ' / '.join(f'"{s}…"' for s in long_para[:3]), warn=True)


def check_pdf(pdf_path, header_text):
    """Word가 실제로 그린 PDF로 쪽 단위 규칙을 확인한다(표지 1쪽, 쪽 번호 차례, 머리글)."""
    try:
        import pymupdf
    except ImportError:
        import fitz as pymupdf
    doc = pymupdf.open(pdf_path)
    pages = [p.get_text('text') for p in doc]
    second = pages[1].strip().splitlines() if len(pages) > 1 else []
    # 2쪽 첫 줄은 머리글일 수 있으니 처음 몇 줄 안에 '목차'가 있는지 본다
    ok_cover = len(pages) > 1 and '목차' in [s.strip() for s in second[:3]]
    add('R3 표지·목차 (PDF)', ok_cover, '표지가 1쪽에 들어가고 2쪽이 목차' if ok_cover else '표지가 1쪽을 넘었거나 2쪽이 목차가 아님')
    # 쪽 번호는 '- 3 -'처럼 한 줄에 그것만 있는 줄 (날짜 '2026-12-12' 같은 글과 헷갈리지 않게)
    page_no = re.compile(r'^\s*-\s*(\d+)\s*-\s*$', re.M)
    # 표지의 머리글 여부는 문서 구조 검사(R2)가 본다. 머리글이 제목과 같을 수 있어 PDF 글자로는 보지 않는다.
    cover_no = page_no.findall(pages[0])
    add('R2 쪽 번호·머리글 (PDF)', not cover_no, '표지에 쪽 번호가 찍히지 않음' if not cover_no else f'표지에 쪽 번호가 찍힘: {cover_no}')
    wrong_no, no_head = [], []
    for i, text in enumerate(pages[1:], start=1):
        if str(i) not in page_no.findall(text):
            wrong_no.append(i + 1)
        if header_text and header_text not in text:
            no_head.append(i + 1)
    add('R2 쪽 번호·머리글 (PDF)', not wrong_no, f'본문 {len(pages) - 1}쪽에 쪽 번호가 1부터 차례대로 찍힘' if not wrong_no else f'쪽 번호가 맞지 않는 PDF 쪽: {wrong_no[:5]}')
    add('R2 쪽 번호·머리글 (PDF)', not no_head, f"본문 모든 쪽에 머리글 '{header_text}'" if not no_head else f'머리글이 없는 PDF 쪽: {no_head[:5]}')


def main():
    ap = argparse.ArgumentParser(description='DOCX 보고서 규칙 검사')
    ap.add_argument('docx')
    ap.add_argument('--check-urls', action='store_true', help='링크가 실제로 열리는지도 확인(인터넷 필요)')
    ap.add_argument('--pdf', help='finalize.py로 만든 PDF. 주면 실제로 그려진 쪽 단위 규칙도 확인')
    a = ap.parse_args()
    d = Docx(a.docx)
    check_r1(d, a.check_urls)
    secs = check_r2_r3(d)
    check_r4(d)
    check_r5(d, secs)
    check_r6(d, secs)
    if a.pdf:
        header = ''
        if len(secs) >= 2:
            h = hf_text(d, secs[-1][1], 'header')
            header = h[0] if h else ''
        check_pdf(a.pdf, header)
    width = max(len(r[0]) for r in results)
    for rule, status, msg in results:
        print(f'{status:<4}  {rule:<{width}}  {msg}')
    fails = sum(1 for r in results if r[1] == 'FAIL')
    warns = sum(1 for r in results if r[1] == 'WARN')
    print(f'\n통과 {sum(1 for r in results if r[1] == "PASS")} · 실패 {fails} · 경고 {warns}')
    sys.exit(1 if fails else 0)


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    main()
