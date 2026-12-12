#!/usr/bin/env python3
"""보고서 그림 2개를 만든다.

그림 1: 아세트아미노펜·이부프로펜 2D 구조(PubChem PUG REST 그림을 받아 나란히 붙임).
그림 2: 아세트아미노펜 하루 양 비교(막대그래프). 숫자는 의약품안전나라 허가사항의
        성분 함량·용법용량에서 계산했다(원고 표 5와 같은 값).

사용법: python make_figures.py   (images/ 폴더에 PNG를 만든다. 그림 2는 인터넷 필요)
"""
import io
import os
import time
import urllib.request

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib import font_manager
from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'images')
os.makedirs(OUT, exist_ok=True)

FONT_PATH = r'C:\Windows\Fonts\malgun.ttf'
FONT_BOLD = r'C:\Windows\Fonts\malgunbd.ttf'
font_manager.fontManager.addfont(FONT_PATH)
plt.rcParams['font.family'] = font_manager.FontProperties(fname=FONT_PATH).get_name()

# dataviz 기준 팔레트(validate_palette.js 통과: 파랑·주황, 주황은 대비가 낮아 값을 직접 적는다)
BLUE, ORANGE = '#257de0', '#f47230'
INK, INK2, GRID = '#191919', '#666666', '#e5e5e5'
LIMIT_COLOR = '#dc3c3d'  # 상태색 critical: 한도선에만 쓰고 글자로도 표시

# 성분 함량(허가사항): 타이레놀정500 1정 500mg, 판콜에이내복액 1병(30mL) 300mg
# 용법(허가사항): 타이레놀정500 1일 최대 8정, 판콜에이내복액 1회 30mL 1일 3회
TYLENOL_MAX = 500 * 8      # 4,000mg
PANCOL_DAY = 300 * 3       # 900mg
LIMIT = 4000               # 아세트아미노펜 1일 최대 용량(허가사항 경고)


def figure_overlap():
    rows = [
        ('타이레놀정500만\n(하루 최대 8정)', TYLENOL_MAX, 0),
        ('판콜에이내복액만\n(하루 3병)', 0, PANCOL_DAY),
        ('두 약을 함께', TYLENOL_MAX, PANCOL_DAY),
    ]
    # 보고서에 12cm(4.7인치)로 들어가므로 그 크기로 그려야 글자가 실제 크기(8~9pt)로 보인다
    fig, ax = plt.subplots(figsize=(4.7, 2.5), dpi=200)
    ys = list(range(len(rows)))[::-1]
    h = 0.5
    for y, (label, ty, pc) in zip(ys, rows):
        if ty:
            ax.barh(y, ty, height=h, color=BLUE, edgecolor='white', linewidth=1.5)
        if pc:
            ax.barh(y, pc, left=ty, height=h, color=ORANGE, edgecolor='white', linewidth=1.5)
        total = ty + pc
        over = total > LIMIT
        ax.text(total + 80, y, f'{total:,}mg' + ('\n(한도 초과)' if over else ''),
                va='center', ha='left', fontsize=8, color=LIMIT_COLOR if over else INK,
                fontweight='bold' if over else 'normal')
    ax.axvline(LIMIT, color=LIMIT_COLOR, linewidth=1.5, linestyle=(0, (4, 3)))
    ax.text(LIMIT + 80, len(rows) - 0.42, '하루 최대 4,000mg', ha='left', va='bottom', fontsize=7.5, color=LIMIT_COLOR)
    ax.set_yticks(ys)
    ax.set_yticklabels([r[0] for r in rows], fontsize=8, color=INK)
    ax.set_xlim(0, 6200)
    ax.set_ylim(-0.6, len(rows) - 0.2)
    ax.set_xticks([0, 1000, 2000, 3000, 4000, 5000, 6000])
    ax.set_xticklabels(['0', '1,000', '2,000', '3,000', '4,000', '5,000', '6,000'], fontsize=7, color=INK2)
    ax.set_xlabel('하루 아세트아미노펜 양 (mg)', fontsize=7.5, color=INK2)
    ax.grid(axis='x', color=GRID, linewidth=0.8)
    ax.set_axisbelow(True)
    for side in ('top', 'right', 'left'):
        ax.spines[side].set_visible(False)
    ax.spines['bottom'].set_color(GRID)
    ax.tick_params(axis='y', length=0)
    ax.tick_params(axis='x', length=0)
    # 범례(두 계열): 색만으로 구별하지 않도록 글자 범례를 함께 둔다
    from matplotlib.patches import Patch
    ax.legend(handles=[Patch(color=BLUE, label='타이레놀정500'), Patch(color=ORANGE, label='판콜에이내복액')],
              loc='upper right', fontsize=7.5, frameon=False, ncol=2, bbox_to_anchor=(1.0, -0.25))
    fig.tight_layout()
    path = os.path.join(OUT, 'acetaminophen_overlap.png')
    fig.savefig(path, dpi=200, facecolor='white')
    plt.close(fig)
    return path


def figure_structures():
    items = [(1983, '아세트아미노펜 (CID 1983)'), (3672, '이부프로펜 (CID 3672)')]
    imgs = []
    for cid, _ in items:
        url = f'https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/cid/{cid}/PNG?image_size=500x380'
        req = urllib.request.Request(url, headers={'User-Agent': 'docx-report-skill example'})
        imgs.append(Image.open(io.BytesIO(urllib.request.urlopen(req, timeout=60).read())).convert('RGB'))
        time.sleep(0.4)  # PubChem 요청 규칙(초당 5회 이하)
    w = sum(im.width for im in imgs) + 60
    h = max(im.height for im in imgs) + 70
    canvas = Image.new('RGB', (w, h), 'white')
    draw = ImageDraw.Draw(canvas)
    font = ImageFont.truetype(FONT_BOLD, 26)
    x = 20
    for im, (_, label) in zip(imgs, items):
        canvas.paste(im, (x, 10))
        tw = draw.textlength(label, font=font)
        draw.text((x + (im.width - tw) / 2, im.height + 20), label, fill=INK, font=font)
        x += im.width + 20
    path = os.path.join(OUT, 'structures.png')
    canvas.save(path, dpi=(150, 150))
    return path


if __name__ == '__main__':
    print(figure_overlap())
    print(figure_structures())
