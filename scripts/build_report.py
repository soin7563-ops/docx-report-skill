#!/usr/bin/env python3
"""원고(.md)를 규칙(references/rules.md)에 맞는 Word(DOCX) 보고서로 만든다.

사용법:
    python scripts/build_report.py 원고.md 결과.docx

만든 뒤에는 Word로 목차·쪽 번호를 갱신하고(scripts/finalize.py),
규칙을 지켰는지 검사한다(scripts/check_report.py).
"""
import argparse
import os
import re
import sys
from collections import OrderedDict
from datetime import datetime, timezone
from urllib.parse import quote, urlsplit

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image

# ---------- 디자인 값 (references/rules.md R4·R5) ----------
FONT = '맑은 고딕'
BODY_PT = 10.5
LINE = 1.4
ACCENT = RGBColor(0x0F, 0x6E, 0x6A)
MUTED = RGBColor(0x5A, 0x64, 0x74)
TABLE_HEAD_FILL = 'DCEFEE'
NOTE_FILL = 'FFF4E0'
NOTE_BORDER = 'D08A00'
MAX_IMG_CM = 12.0
TEXT_WIDTH_CM = 16.0      # A4 21cm - 여백 2.5cm×2
TABLE_PT = 9.5
CELL_PAD_CM = 0.5         # 칸 안 여백(좌우 0.19cm씩) + 여유
SHORT_COL_CM = 3.2        # 이보다 좁은 칸(숫자·기호 칸)은 줄바꿈 없이 내용 전체 너비를 준다
MIN_LONG_CM = 1.8         # 짧은 칸을 다 주고 남는 폭이 '긴 칸 수 × 이 값'보다 적으면 표 전체를 비율대로 줄인다
KEEP_HEAD_ROWS = 4        # 표 제목 + 머리글 + 처음 3줄(모두 4줄)은 같은 쪽에 둔다(쪽 끝에 머리글만 남지 않게)

# 주소: 괄호 한 겹까지 허용한다(예: .../Python_(programming_language)).
_URL = r'https?://(?:[^()\s<>]|\([^()\s]*\))+'
# **굵게** | [보이는 글](주소 "참고문헌 제목") | <주소> | 맨 주소. 참고문헌 제목은 생략할 수 있다.
INLINE_RE = re.compile(r'\*\*(.+?)\*\*'
                       r'|\[([^\]]+)\]\((' + _URL + r')(?:\s+"([^"]+)")?\)'
                       r'|<(' + _URL + r')>'
                       r'|(https?://(?:[^()\s<>\]]|\([^()\s]*\))+)')
LINK_RE = re.compile(r'\[([^\]]+)\]\((' + _URL + r')(?:\s+"[^"]+")?\)')
TRAIL_PUNCT = '.,;:!?\'"'   # 맨 주소 끝에 붙은 문장부호는 주소가 아니다
# 한글 같은 비ASCII 글자가 든 주소는 링크 대상만 %로 바꾼다(보이는 글은 그대로). 이미 바뀐 %XX는 건드리지 않는다.
URL_SAFE = ":/?#[]@!$&'()*+,;=%-._~"
# 번호 목록. 단 '2026. 12. 12.'처럼 '숫자. ' 뒤에 또 '숫자. '가 오는 날짜는 목록이 아니다('1. 2.5mL'는 목록).
OL_RE = re.compile(r'^\d{1,3}\.\s+(?!\d+\.(?:\s|$))')


def idna_url(url):
    """한글 도메인만 IDNA(punycode)로 바꾼다. 도메인이 ASCII면 주소를 그대로 돌려준다(끝의 빈 ?·# 도 유지)."""
    try:
        netloc = urlsplit(url).netloc
    except ValueError:
        raise SystemExit(f'주소 형식이 잘못됐어요: {url}')
    hostport = netloc.rsplit('@', 1)[-1]
    host = hostport if hostport.startswith('[') else hostport.rsplit(':', 1)[0] if ':' in hostport else hostport
    if host.isascii():
        return url
    try:
        new_host = host.encode('idna').decode('ascii')
    except UnicodeError:
        raise SystemExit(f'주소의 도메인을 읽지 못했어요: {url}')
    return url.replace(netloc, netloc[:len(netloc) - len(hostport)] + hostport.replace(host, new_host, 1), 1)


def encode_url(url):
    """링크 대상 주소를 만든다. 한글 도메인은 IDNA(punycode)로, 경로·쿼리의 한글은 %로 바꾼다."""
    return quote(idna_url(url), safe=URL_SAFE)


# ---------- 원고 읽기 ----------
def parse(text):
    lines = text.replace('\r\n', '\n').split('\n')
    meta, i = {}, 0
    if lines and lines[0].strip() == '---':
        i = 1
        while i < len(lines) and lines[i].strip() != '---':
            if ':' in lines[i]:
                k, v = lines[i].split(':', 1)
                meta[k.strip()] = v.strip()
            i += 1
        i += 1
    blocks, para = [], []

    def flush():
        if para:
            blocks.append(('p', ' '.join(para)))
            para.clear()

    while i < len(lines):
        s = lines[i].strip()
        if not s:
            flush(); i += 1; continue
        m = re.match(r'^(#{1,3})\s+(.+)$', s)
        if m:
            flush(); blocks.append(('h', len(m.group(1)), m.group(2).strip())); i += 1; continue
        if s == '[[쪽나눔]]':
            flush(); blocks.append(('pagebreak',)); i += 1; continue
        m = re.match(r'^!\[([^\]]*)\]\(([^)]+)\)$', s)
        if m:
            flush(); blocks.append(('img', m.group(1).strip(), m.group(2).strip())); i += 1; continue
        if s.startswith('표:'):
            flush()
            caption, rows = s[2:].strip(), []
            i += 1
            while i < len(lines) and not lines[i].strip():  # 표 제목과 표 사이 빈 줄은 건너뛴다
                i += 1
            if i >= len(lines) or not lines[i].strip().startswith('|'):
                raise SystemExit(f"'표: {caption}' 다음에 표(| 로 시작하는 줄)가 없어요. "
                                 "표 제목이 아닌 문장이면 '표:'로 시작하지 않게 고쳐 주세요.")
            while i < len(lines) and lines[i].strip().startswith('|'):
                cells = [c.strip() for c in lines[i].strip().strip('|').split('|')]
                if not all(re.fullmatch(r':?-{3,}:?', c) for c in cells):
                    rows.append(cells)
                i += 1
            blocks.append(('table', caption, rows)); continue
        if s.startswith('>'):
            flush()
            note = []
            while i < len(lines) and lines[i].strip().startswith('>'):
                note.append(lines[i].strip()[1:].strip()); i += 1
            blocks.append(('note', ' '.join(note))); continue
        if re.match(r'^[-*]\s+', s):
            flush()
            items = []
            while i < len(lines) and re.match(r'^[-*]\s+', lines[i].strip()):
                items.append(re.sub(r'^[-*]\s+', '', lines[i].strip())); i += 1
            blocks.append(('ul', items)); continue
        # 번호 목록. 문단 중간에서 줄이 바뀐 경우는 '1.'로 시작할 때만 목록으로 본다(CommonMark와 같은 규칙).
        if OL_RE.match(s) and (not para or s.startswith('1.')):
            flush()
            items = []
            while i < len(lines) and OL_RE.match(lines[i].strip()):
                items.append(OL_RE.sub('', lines[i].strip())); i += 1
            blocks.append(('ol', items)); continue
        para.append(s)
        i += 1
    flush()
    return meta, blocks


# ---------- XML 도우미 ----------
def set_fonts(rpr_owner, size=None, bold=None, color=None):
    """스타일(style.element) 또는 런(run._r)에 글꼴을 직접 지정한다(테마 글꼴 무시)."""
    rpr = rpr_owner.get_or_add_rPr()
    fonts = rpr.find(qn('w:rFonts'))
    if fonts is None:
        fonts = OxmlElement('w:rFonts')
        rpr.insert(0, fonts)
    for attr in ('w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme'):
        if fonts.get(qn(attr)) is not None:
            del fonts.attrib[qn(attr)]
    for attr in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
        fonts.set(qn(attr), FONT)


def add_field(par, instr, result=''):
    """Word 필드(목차·쪽 번호·캡션 번호)를 넣는다. result는 갱신 전 임시 표시."""
    def run_with(child):
        r = OxmlElement('w:r')
        r.append(child)
        par._p.append(r)
        return r
    begin = OxmlElement('w:fldChar'); begin.set(qn('w:fldCharType'), 'begin'); begin.set(qn('w:dirty'), 'true')
    run_with(begin)
    it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = f' {instr} '
    run_with(it)
    sep = OxmlElement('w:fldChar'); sep.set(qn('w:fldCharType'), 'separate')
    run_with(sep)
    t = OxmlElement('w:t'); t.set(qn('xml:space'), 'preserve'); t.text = result
    run_with(t)
    end = OxmlElement('w:fldChar'); end.set(qn('w:fldCharType'), 'end')
    run_with(end)


def add_link(par, url, text, size=None, bold=False):
    r_id = par.part.relate_to(encode_url(url), RT.HYPERLINK, is_external=True)
    hl = OxmlElement('w:hyperlink')
    hl.set(qn('r:id'), r_id)
    hl.set(qn('w:history'), '1')
    r = OxmlElement('w:r')
    rpr = OxmlElement('w:rPr')
    st = OxmlElement('w:rStyle'); st.set(qn('w:val'), 'Hyperlink')
    rpr.append(st)
    if bold:
        rpr.append(OxmlElement('w:b'))
    if size:  # 표 안 링크도 표 글자 크기와 같게
        sz = OxmlElement('w:sz'); sz.set(qn('w:val'), str(int(round(size * 2))))
        rpr.append(sz)
    r.append(rpr)
    t = OxmlElement('w:t'); t.set(qn('xml:space'), 'preserve'); t.text = text
    r.append(t)
    hl.append(r)
    par._p.append(hl)


def shade(cell_or_par_pr, fill):
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), fill)
    cell_or_par_pr.append(shd)


def visible(text):
    """원고 글에서 화면에 보이는 글자만 남긴다(링크는 보이는 글, 굵게 표시는 뺀다)."""
    text = LINK_RE.sub(r'\1', text)
    text = re.sub(r'<(' + _URL + r')>', r'\1', text)
    return text.replace('**', '')


def text_cm(s, pt=TABLE_PT):
    """글자 폭 어림값(cm). 한글·한자 등 전각 글자는 1em, 나머지는 0.55em."""
    em = pt * 0.03528
    return sum(em * (1.0 if ord(ch) > 0x2E7F else 0.56) for ch in s)


def column_widths(rows, total=TEXT_WIDTH_CM):
    """칸 너비를 내용 길이에 맞춰 나눈다. 가장 긴 낱말이 잘리지 않는 너비를 먼저 주고,
    남는 너비는 글이 긴 칸에 더 준다."""
    ncols = max(len(r) for r in rows)
    want, least = [0.0] * ncols, [0.0] * ncols
    for ri, row in enumerate(rows):
        for ci in range(ncols):
            s = visible(row[ci]) if ci < len(row) else ''
            scale = 1.05 if ri == 0 else 1.0  # 머리글은 굵게
            want[ci] = max(want[ci], text_cm(s) * scale + CELL_PAD_CM)
            longest = max((text_cm(tok) * scale for tok in s.split()), default=0)
            least[ci] = max(least[ci], min(longest, 4.5) + CELL_PAD_CM)
    if sum(want) <= total:
        return [w * total / sum(want) for w in want]
    # 짧은 칸(분자식·숫자 등)은 쪼개지 않도록 내용 전체 너비를 그대로 주고,
    # 남은 너비를 긴 칸끼리 나눈다. 짧은 칸만으로 폭을 거의 다 쓰는 표만 예외로 전체를 줄인다(아래).
    short = [w <= SHORT_COL_CM for w in want]
    room = total - sum(w for w, s in zip(want, short) if s)
    longs = [i for i, s in enumerate(short) if not s]
    out = [w if s else 0.0 for w, s in zip(want, short)]
    if not longs:
        return [w * total / sum(want) for w in want]
    need = sum(least[i] for i in longs)
    if room <= need:
        if room >= MIN_LONG_CM * len(longs):
            # 긴 칸에 최소 너비를 다 줄 수는 없지만 어느 정도 남으면: 짧은 칸은 그대로, 긴 칸만 비율대로 줄인다
            for i in longs:
                out[i] = least[i] * room / need
            return out
        # 짧은 칸만으로 폭을 거의 다 쓰면: 짧은 칸은 내용 너비·긴 칸은 최소 너비를 기준으로
        # 전체를 같은 비율로 줄여 본문 폭에 맞춘다(표가 쪽 밖으로 나가지 않게).
        base = [want[i] if s else least[i] for i, s in enumerate(short)]
        return [b * total / sum(base) for b in base]
    gap = sum(want[i] - least[i] for i in longs) or 1.0
    for i in longs:
        out[i] = least[i] + (room - need) * (want[i] - least[i]) / gap
    return out


class Refs:
    """본문에 나온 링크를 처음 나온 차례대로 모은다(참고문헌용)."""
    def __init__(self):
        self.items = OrderedDict()

        self.titled = set()

    def add(self, url, label, title=None):
        # 따옴표 제목이 있으면 그것을 쓴다(나중에 나와도). 순서는 처음 나온 차례 그대로.
        if title and url not in self.titled:
            self.items[url] = title
            self.titled.add(url)
        elif url not in self.items:
            self.items[url] = label


def add_inline(par, text, refs, size=None, bold=False):
    def plain(s):
        if s:
            r = par.add_run(s); r.bold = bold or None
            if size: r.font.size = Pt(size)

    pos = 0
    for m in INLINE_RE.finditer(text):
        plain(text[pos:m.start()])
        end = m.end()
        if m.group(1) is not None:      # **굵게**: 안의 링크도 처리한다
            add_inline(par, m.group(1), refs, size=size, bold=True)
        elif m.group(2) is not None:    # [보이는 글](주소 "제목")
            add_link(par, m.group(3), m.group(2), size, bold)
            refs.add(m.group(3), m.group(2), m.group(4))
        elif m.group(5) is not None:    # <주소>
            add_link(par, m.group(5), m.group(5), size, bold); refs.add(m.group(5), m.group(5))
        else:                           # 맨 주소: 끝의 문장부호는 본문으로 돌려준다
            url = m.group(6).rstrip(TRAIL_PUNCT)
            add_link(par, url, url, size, bold); refs.add(url, url)
            end = m.start(6) + len(url)
        pos = end
    plain(text[pos:])


# ---------- 스타일 ----------
def setup_styles(doc):
    st = doc.styles
    normal = st['Normal']
    normal.font.size = Pt(BODY_PT)
    set_fonts(normal.element)
    pf = normal.paragraph_format
    pf.line_spacing = LINE
    pf.space_after = Pt(6)

    for name, size, before, after in (('Heading 1', 16, 18, 8), ('Heading 2', 13, 14, 6), ('Heading 3', 11, 10, 4)):
        s = st[name]
        s.font.size = Pt(size); s.font.bold = True; s.font.color.rgb = ACCENT if name == 'Heading 1' else RGBColor(0x17, 0x20, 0x2B)
        set_fonts(s.element)
        s.paragraph_format.space_before = Pt(before)
        s.paragraph_format.space_after = Pt(after)
        s.paragraph_format.keep_with_next = True

    for name, size in (('Title', 26), ('Subtitle', 14)):
        s = st[name]
        s.font.size = Pt(size)
        set_fonts(s.element)
    st['Title'].font.bold = True
    st['Title'].font.color.rgb = RGBColor(0x17, 0x20, 0x2B)
    st['Subtitle'].font.color.rgb = MUTED
    st['Subtitle'].font.italic = False  # 한글은 기울임이 어색하다

    cap = st['Caption']
    cap.font.size = Pt(9.5); cap.font.bold = True; cap.font.italic = False; cap.font.color.rgb = RGBColor(0x17, 0x20, 0x2B)
    set_fonts(cap.element)
    cap.paragraph_format.space_before = Pt(6); cap.paragraph_format.space_after = Pt(4)

    if 'Hyperlink' not in [s.name for s in st]:
        hl = st.add_style('Hyperlink', WD_STYLE_TYPE.CHARACTER)
        hl.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)
        hl.font.underline = True


def setup_page(section):
    section.page_width, section.page_height = Cm(21.0), Cm(29.7)
    section.top_margin = section.bottom_margin = Cm(2.5)
    section.left_margin = section.right_margin = Cm(2.5)
    section.header_distance = section.footer_distance = Cm(1.2)


# ---------- 블록 그리기 ----------
def build(meta, blocks, base_dir, out_path):
    doc = Document()
    setup_styles(doc)
    setup_page(doc.sections[0])
    refs = Refs()
    title = meta.get('title', '보고서')
    cp_ = doc.core_properties
    cp_.title = title
    cp_.author = meta.get('author', '')
    cp_.last_modified_by = meta.get('author', '')
    cp_.comments = ''                      # python-docx 기본 설명('generated by python-docx')을 지운다
    cp_.created = cp_.modified = datetime.now(timezone.utc).replace(microsecond=0)

    # 표지 (R3): 첫 구역. 머리글·쪽 번호 없음 (R2)
    # 빈 줄을 쌓지 않고 문단 간격으로 위치를 잡는다(빈 줄이 많으면 표지가 2쪽으로 넘친다).
    t = doc.add_paragraph(title, style='Title')
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t.paragraph_format.space_before = Cm(7)
    if meta.get('subtitle'):
        s = doc.add_paragraph(meta['subtitle'], style='Subtitle')
        s.alignment = WD_ALIGN_PARAGRAPH.CENTER
    first_info = True
    for key in ('author', 'date'):
        if meta.get(key):
            p = doc.add_paragraph(meta[key])
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Cm(3) if first_info else Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.runs[0].font.size = Pt(12)
            first_info = False

    # 본문 구역: 머리글(보고서 제목)과 아래 가운데 쪽 번호, 1쪽부터 (R2)
    body = doc.add_section(WD_SECTION.NEW_PAGE)
    body.header.is_linked_to_previous = False
    body.footer.is_linked_to_previous = False
    hp = body.header.paragraphs[0]
    hp.text = meta.get('header') or title
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hp.runs[0].font.size = Pt(9); hp.runs[0].font.color.rgb = MUTED
    fp = body.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.add_run('- ')
    add_field(fp, 'PAGE', '1')
    fp.add_run(' -')
    pg = OxmlElement('w:pgNumType'); pg.set(qn('w:start'), '1')
    body._sectPr.append(pg)

    # 목차 (R3)
    toc_title = doc.add_paragraph()
    r = toc_title.add_run('목차'); r.bold = True; r.font.size = Pt(16); r.font.color.rgb = ACCENT
    toc = doc.add_paragraph()
    add_field(toc, 'TOC \\o "1-3" \\h \\z \\u', '목차는 Word에서 필드를 갱신하면 채워집니다(scripts/finalize.py).')
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    n_table = n_fig = 0
    for bi, b in enumerate(blocks):
        kind = b[0]
        if kind == 'h':
            doc.add_heading(b[2], level=b[1])
        elif kind == 'p':
            p = doc.add_paragraph()
            add_inline(p, b[1], refs)
            # 목록을 소개하는 문장이 쪽 끝에 혼자 남지 않도록 다음 목록과 같은 쪽에 둔다
            if bi + 1 < len(blocks) and blocks[bi + 1][0] in ('ul', 'ol'):
                p.paragraph_format.keep_with_next = True
        elif kind == 'ul':
            for item in b[1]:
                add_inline(doc.add_paragraph(style='List Bullet'), item, refs)
        elif kind == 'ol':
            for k, item in enumerate(b[1], 1):
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Cm(0.8)
                p.paragraph_format.first_line_indent = Cm(-0.6)
                p.add_run(f'{k}. ')
                add_inline(p, item, refs)
        elif kind == 'note':
            p = doc.add_paragraph()
            ppr = p._p.get_or_add_pPr()
            bdr = OxmlElement('w:pBdr')
            left = OxmlElement('w:left')
            for k, v in (('w:val', 'single'), ('w:sz', '24'), ('w:space', '8'), ('w:color', NOTE_BORDER)):
                left.set(qn(k), v)
            bdr.append(left)
            ppr.append(bdr)
            shade(ppr, NOTE_FILL)
            p.paragraph_format.left_indent = Cm(0.3)
            r = p.add_run('알아 두기  '); r.bold = True
            add_inline(p, b[1], refs)
        elif kind == 'table':
            caption, rows = b[1], b[2]
            if not rows:
                continue
            n_table += 1
            cp = doc.add_paragraph(style='Caption')
            cp.paragraph_format.keep_with_next = True
            cp.add_run('표 ')
            add_field(cp, 'SEQ 표 \\* ARABIC', str(n_table))
            cp.add_run(f'. {caption}')
            ncols = max(len(r) for r in rows)
            table = doc.add_table(rows=len(rows), cols=ncols)
            table.style = 'Table Grid'
            # 칸 너비: 내용 길이에 맞춘다(모두 같은 너비면 짧은 칸의 낱말이 쪼개진다)
            table.autofit = False
            widths = column_widths(rows)
            for ci, w in enumerate(widths):
                table.columns[ci].width = Cm(w)
            for ri, row in enumerate(rows):
                # 한 줄(행)이 두 쪽에 걸쳐 잘리지 않게 한다
                cant = OxmlElement('w:cantSplit'); cant.set(qn('w:val'), 'true')
                table.rows[ri]._tr.get_or_add_trPr().append(cant)
                for ci in range(ncols):
                    cell = table.cell(ri, ci)
                    cell.width = Cm(widths[ci])
                    par = cell.paragraphs[0]
                    par.paragraph_format.space_after = Pt(0)
                    par.paragraph_format.line_spacing = 1.2
                    # 머리글과 처음 몇 줄은 '다음 줄과 같은 쪽에' → 쪽 끝에 머리글만 남지 않는다.
                    # 표 전체를 묶으면 긴 표 앞에 큰 빈칸이 생기므로 앞부분만 묶는다.
                    par.paragraph_format.keep_with_next = ri < min(KEEP_HEAD_ROWS - 1, len(rows) - 1)
                    add_inline(par, row[ci] if ci < len(row) else '', refs, size=TABLE_PT, bold=(ri == 0))
                    if ri == 0:
                        shade(cell._tc.get_or_add_tcPr(), TABLE_HEAD_FILL)
            trpr = table.rows[0]._tr.get_or_add_trPr()
            th = OxmlElement('w:tblHeader'); th.set(qn('w:val'), 'true')
            trpr.append(th)
            doc.add_paragraph().paragraph_format.space_after = Pt(2)
        elif kind == 'img':
            caption, rel = b[1], b[2]
            path = rel if os.path.isabs(rel) else os.path.join(base_dir, rel)
            if not os.path.exists(path):
                raise SystemExit(f'그림 파일이 없어요: {path}')
            n_fig += 1
            with Image.open(path) as im:
                w_px, h_px = im.size
                dpi = (im.info.get('dpi') or (96, 96))[0] or 96
            width_cm = min(MAX_IMG_CM, w_px / dpi * 2.54)
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.keep_with_next = True
            p.add_run().add_picture(path, width=Cm(width_cm))
            cp = doc.add_paragraph(style='Caption')
            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cp.add_run('그림 ')
            add_field(cp, 'SEQ 그림 \\* ARABIC', str(n_fig))
            cp.add_run(f'. {caption}')
        elif kind == 'pagebreak':
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # 참고문헌 (R1): 본문에 나온 링크를 차례대로
    if refs.items:
        doc.add_heading(meta.get('references_title', '참고문헌'), level=1)
        if meta.get('accessed'):
            doc.add_paragraph(f"아래 출처는 모두 {meta['accessed']}에 조회했다. 웹 자료는 이후에 바뀔 수 있다.")
        for k, (url, label) in enumerate(refs.items.items(), 1):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.9)
            p.paragraph_format.first_line_indent = Cm(-0.9)
            p.add_run(f'[{k}] ')
            if label != url:
                p.add_run(f'{label}. ')
            add_link(p, url, url)

    # Word로 열면 목차·번호를 갱신하도록 표시 (finalize.py가 갱신 뒤 이 표시를 지운다)
    uf = OxmlElement('w:updateFields'); uf.set(qn('w:val'), 'true')
    doc.settings.element.append(uf)

    doc.save(out_path)
    return {'tables': n_table, 'figures': n_fig, 'references': len(refs.items)}


def main():
    ap = argparse.ArgumentParser(description='원고(.md)를 규칙에 맞는 DOCX 보고서로 만든다.')
    ap.add_argument('source', help='원고 파일(.md)')
    ap.add_argument('output', help='만들 DOCX 파일')
    a = ap.parse_args()
    with open(a.source, encoding='utf-8') as f:
        meta, blocks = parse(f.read())
    if not meta.get('title'):
        raise SystemExit('원고 머리말에 title이 없어요(references/input-format.md 참고).')
    info = build(meta, blocks, os.path.dirname(os.path.abspath(a.source)), a.output)
    print(f"만들었어요: {a.output}  (표 {info['tables']}개, 그림 {info['figures']}개, 참고문헌 {info['references']}개)")


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    main()
