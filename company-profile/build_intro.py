# -*- coding: utf-8 -*-
"""㈜세아그린텍 회사소개서 — 통일 디자인 재구성 생성 스크립트.

공사지명원(build_deck.py)과 동일한 디자인 시스템을 사용한다.
  - 판형   : A4 세로형(7,239,000 x 10,288,588 EMU)
  - 색상   : NAVY(#142D4B) / GREEN(#2E8B57)
  - 서체   : 맑은 고딕
  - 구조   : 공통 머리글(섹션 번호·회사명), 꼬리글(연락처·쪽번호)

사용법: python3 build_intro.py <photos_dir> <지명원_scans_dir> <out.pptx>
"""
import sys
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from lxml import etree
from PIL import Image

PHOTOS = sys.argv[1] if len(sys.argv) > 1 else 'photos'
SCANS = sys.argv[2] if len(sys.argv) > 2 else 'scans'
OUT = sys.argv[3] if len(sys.argv) > 3 else 'intro.pptx'

NAVY = RGBColor(0x14, 0x2D, 0x4B)
NAVY_LT = RGBColor(0x2A, 0x4A, 0x73)
GREEN = RGBColor(0x2E, 0x8B, 0x57)
GREEN_DK = RGBColor(0x1E, 0x6B, 0x41)
INK = RGBColor(0x21, 0x27, 0x2E)
MUTED = RGBColor(0x5B, 0x66, 0x72)
LINE = RGBColor(0xC8, 0xD1, 0xDA)
BG = RGBColor(0xF2, 0xF5, 0xF7)
BG_GREEN = RGBColor(0xEA, 0xF3, 0xEE)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
ROW_ALT = RGBColor(0xF6, 0xF8, 0xFA)
FONT = '맑은 고딕'

PAGE_W, PAGE_H = Emu(7239000), Emu(10288588)
MARGIN = Emu(457200)
CONTENT_W = Emu(PAGE_W - 2 * MARGIN)
HDR_RULE_Y = Emu(870000)
FTR_Y = Emu(9760000)
TOTAL = 21

prs = Presentation()
prs.slide_width = PAGE_W
prs.slide_height = PAGE_H
BLANK = prs.slide_layouts[6]
PAGE_NO = 0


def slide_new():
    global PAGE_NO
    PAGE_NO += 1
    return prs.slides.add_slide(BLANK), PAGE_NO


def _set_run(run, text, size, bold=False, color=INK, italic=False, spacing=None):
    run.text = text
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.color.rgb = color
    f.name = FONT
    rPr = run._r.get_or_add_rPr()
    latin = rPr.find(qn('a:latin'))
    for tag in ('a:ea', 'a:cs'):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
            latin.addnext(el)
        el.set('typeface', FONT)
    if spacing is not None:
        rPr.set('spc', str(spacing))


def textbox(slide, x, y, w, h, lines, align=PP_ALIGN.LEFT,
            anchor=MSO_ANCHOR.TOP, line_spacing=1.0, space_after=0, wrap=True):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, runs in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        if space_after:
            p.space_after = Pt(space_after)
        for spec in runs:
            _set_run(p.add_run(), *spec[:2], **{k: v for k, v in zip(
                ('bold', 'color', 'italic', 'spacing'), spec[2:])})
    return tb


def rect(slide, x, y, w, h, fill=None, line_color=None, line_w=0.75,
         shape=MSO_SHAPE.RECTANGLE):
    sh = slide.shapes.add_shape(shape, x, y, w, h)
    sh.shadow.inherit = False
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    if line_color is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line_color
        sh.line.width = Pt(line_w)
    sh.text_frame.margin_left = sh.text_frame.margin_right = 0
    sh.text_frame.margin_top = sh.text_frame.margin_bottom = 0
    return sh


def shape_text(sh, lines, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
               line_spacing=1.0):
    tf = sh.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for i, runs in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        for spec in runs:
            _set_run(p.add_run(), *spec[:2], **{k: v for k, v in zip(
                ('bold', 'color', 'italic', 'spacing'), spec[2:])})


def cell_borders(cell, edges='LRTB', color='C8D1DA', w=9525):
    tcPr = cell._tc.get_or_add_tcPr()
    for e in 'BTRL':
        if e not in edges:
            continue
        tag = qn('a:ln' + e)
        for el in tcPr.findall(tag):
            tcPr.remove(el)
        ln = etree.Element(tag)
        ln.set('w', str(w))
        fillel = etree.SubElement(ln, qn('a:solidFill'))
        clr = etree.SubElement(fillel, qn('a:srgbClr'))
        clr.set('val', color)
        tcPr.insert(0, ln)


def cell_set(cell, runs, fill=None, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE, margins=(0.04, 0.03), line_spacing=1.0):
    cell.fill.solid()
    cell.fill.fore_color.rgb = fill if fill is not None else WHITE
    cell.vertical_anchor = anchor
    cell.margin_left = cell.margin_right = Emu(int(914400 * margins[0]))
    cell.margin_top = cell.margin_bottom = Emu(int(914400 * margins[1]))
    tf = cell.text_frame
    tf.word_wrap = True
    if isinstance(runs[0], tuple):
        runs = [runs]
    for i, para in enumerate(runs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        for spec in para:
            _set_run(p.add_run(), *spec[:2], **{k: v for k, v in zip(
                ('bold', 'color', 'italic', 'spacing'), spec[2:])})


def add_table(slide, x, y, w, rows, cols, col_ratios=None, row_h=340000):
    gf = slide.shapes.add_table(rows, cols, x, y, w, Emu(row_h * rows))
    tbl = gf.table
    el = gf._element.graphic.graphicData.tbl
    el[0].set('firstRow', '0')
    el[0].set('bandRow', '0')
    if col_ratios:
        total = sum(col_ratios)
        for i, r in enumerate(col_ratios):
            tbl.columns[i].width = Emu(int(w * r / total))
    for r in range(rows):
        tbl.rows[r].height = Emu(row_h)
    return tbl


def header(slide, eyebrow, page_no=None):
    rect(slide, MARGIN, Emu(500000), Emu(90000), Emu(240000), fill=GREEN)
    textbox(slide, Emu(MARGIN + 170000), Emu(495000), Emu(4200000), Emu(260000),
            [[(eyebrow, 11, True, NAVY)]])
    textbox(slide, Emu(PAGE_W - MARGIN - 3000000), Emu(470000), Emu(3000000),
            Emu(300000),
            [[('㈜세아그린텍 ', 11, True, NAVY), ('SEAH GREENTECH', 9, True, GREEN)]],
            align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    rect(slide, MARGIN, HDR_RULE_Y, CONTENT_W, Emu(28000), fill=NAVY)
    rect(slide, MARGIN, HDR_RULE_Y, Emu(1150000), Emu(28000), fill=GREEN)
    if page_no:
        footer(slide, page_no)


def footer(slide, page_no):
    rect(slide, MARGIN, FTR_Y, CONTENT_W, Emu(12000), fill=LINE)
    textbox(slide, MARGIN, Emu(FTR_Y + 70000), Emu(4600000), Emu(240000),
            [[('㈜세아그린텍 회사소개서', 8, True, MUTED),
              ('   TEL 031)443-2230 · FAX 031)443-2246', 8, False, MUTED)]])
    textbox(slide, Emu(PAGE_W - MARGIN - 1200000), Emu(FTR_Y + 70000),
            Emu(1200000), Emu(240000),
            [[(f'{page_no:02d}', 9, True, NAVY), (f' / {TOTAL}', 8, False, MUTED)]],
            align=PP_ALIGN.RIGHT)


def section_title(slide, ko, en):
    textbox(slide, MARGIN, Emu(1150000), CONTENT_W, Emu(560000),
            [[(ko, 24, True, NAVY)]])
    textbox(slide, MARGIN, Emu(1660000), CONTENT_W, Emu(280000),
            [[(en, 10, True, GREEN, False, 100)]])


def sub_heading(slide, y, text, en=None):
    rect(slide, MARGIN, Emu(y + 30000), Emu(90000), Emu(260000), fill=NAVY)
    runs = [(' ' + text, 14, True, NAVY)]
    if en:
        runs.append(('   ' + en, 9.5, True, GREEN))
    textbox(slide, Emu(MARGIN + 160000), Emu(y), Emu(CONTENT_W - 160000),
            Emu(330000), [runs], anchor=MSO_ANCHOR.MIDDLE)


def fit_image(slide, path, x, y, max_w, max_h, halign='center', border=True):
    with Image.open(path) as im:
        iw, ih = im.size
    scale = min(max_w / iw, max_h / ih)
    w, h = int(iw * scale), int(ih * scale)
    if halign == 'center':
        px = x + (max_w - w) // 2
    elif halign == 'left':
        px = x
    else:
        px = x + max_w - w
    pic = slide.shapes.add_picture(path, Emu(px), Emu(y), Emu(w), Emu(h))
    if border:
        pic.line.color.rgb = LINE
        pic.line.width = Pt(1.0)
    return pic


def bullets(slide, x, y, w, items, size=9.5, gap=1.35, color=INK, h=3000000):
    lines = []
    for it in items:
        if isinstance(it, tuple):     # (강조, 본문)
            lines.append([('▪  ', size - 1, False, GREEN),
                          (it[0], size, True, color), (it[1], size, False, color)])
        else:
            lines.append([('▪  ', size - 1, False, GREEN), (it, size, False, color)])
    return textbox(slide, Emu(x), Emu(y), Emu(w), Emu(h), lines,
                   line_spacing=gap)


def divider(no, title, en, docs):
    s, n = slide_new()
    footer(s, n)
    rect(s, 0, 0, Emu(320000), PAGE_H, fill=NAVY)
    rect(s, 0, 0, Emu(320000), Emu(2500000), fill=GREEN)
    textbox(s, MARGIN, Emu(2900000), CONTENT_W, Emu(1300000),
            [[(no, 60, True, RGBColor(0xD5, 0xDE, 0xE6))]])
    textbox(s, MARGIN, Emu(4250000), CONTENT_W, Emu(700000),
            [[(title, 30, True, NAVY)]])
    textbox(s, MARGIN, Emu(4950000), CONTENT_W, Emu(320000),
            [[(en, 11, True, GREEN, False, 100)]])
    rect(s, MARGIN, Emu(5480000), Emu(1150000), Emu(45000), fill=GREEN)
    y = 5900000
    for d in docs:
        textbox(s, MARGIN, Emu(y), CONTENT_W, Emu(340000),
                [[('—  ', 11, True, GREEN), (d, 11.5, False, INK)]])
        y += 400000


# ================================================================== 01 표지
def cover():
    s, n = slide_new()
    rect(s, MARGIN, Emu(600000), CONTENT_W, Emu(40000), fill=GREEN)
    textbox(s, MARGIN, Emu(760000), CONTENT_W, Emu(300000),
            [[('SEAH GREENTECH CO., LTD.', 12, True, GREEN, False, 200)]])
    textbox(s, MARGIN, Emu(1060000), CONTENT_W, Emu(300000),
            [[('주식회사 세아그린텍', 13, True, NAVY)]])
    textbox(s, MARGIN, Emu(2350000), CONTENT_W, Emu(1300000),
            [[('회 사 소 개 서', 54, True, NAVY)]])
    textbox(s, MARGIN, Emu(3560000), CONTENT_W, Emu(300000),
            [[('COMPANY PROFILE', 11, True, MUTED, False, 150)]])
    rect(s, MARGIN, Emu(3980000), Emu(1150000), Emu(50000), fill=GREEN)
    textbox(s, MARGIN, Emu(4180000), CONTENT_W, Emu(300000),
            [[('세상을 아름답고 푸르게 만드는 사람들이 모인 회사', 12, False, INK)]])
    chips = ['ENVIRONMENT', 'FRP PRODUCTION', 'CONSTRUCTION']
    cx = MARGIN
    for c in chips:
        w = Emu(420000 + 130000 * len(c))
        sh = rect(s, cx, Emu(4750000), w, Emu(360000), fill=None,
                  line_color=GREEN, line_w=1.0)
        shape_text(sh, [[(c, 9, True, GREEN_DK, False, 60)]])
        cx = Emu(cx + w + 160000)
    card_y = 6050000
    rect(s, MARGIN, Emu(card_y), CONTENT_W, Emu(2350000), fill=BG,
         line_color=LINE, line_w=0.75)
    rect(s, MARGIN, Emu(card_y), Emu(90000), Emu(2350000), fill=NAVY)
    info = [
        ('본사 및 공장', '경기도 화성시 마도면 마도로 312',
         'TEL 031)356-3644  ·  FAX 031)356-4461'),
        ('기술연구소', '경기도 안양시 동안구 시민대로 361, 에이스평촌타워 715·716호',
         'TEL 031)443-2230  ·  FAX 031)443-2246'),
    ]
    iy = card_y + 250000
    for t, a, c in info:
        textbox(s, Emu(MARGIN + 320000), Emu(iy), Emu(1500000), Emu(280000),
                [[(t, 10.5, True, GREEN_DK)]])
        textbox(s, Emu(MARGIN + 1900000), Emu(iy), Emu(4300000), Emu(560000),
                [[(a, 10.5, True, INK)], [(c, 9.5, False, MUTED)]],
                line_spacing=1.25)
        iy += 800000
    textbox(s, Emu(MARGIN + 320000), Emu(iy), Emu(1500000), Emu(280000),
            [[('홈페이지', 10.5, True, GREEN_DK)]])
    textbox(s, Emu(MARGIN + 1900000), Emu(iy), Emu(4300000), Emu(280000),
            [[('www.iseah.co.kr', 10.5, True, NAVY)]])
    rect(s, 0, Emu(9330000), PAGE_W, Emu(958588), fill=NAVY)
    rect(s, 0, Emu(9330000), PAGE_W, Emu(60000), fill=GREEN)
    textbox(s, MARGIN, Emu(9560000), Emu(4600000), Emu(400000),
            [[('㈜세아그린텍 ', 15, True, WHITE),
              ('SEAH GREENTECH', 10, True, RGBColor(0x9F, 0xC9, 0xAF))]],
            anchor=MSO_ANCHOR.MIDDLE)
    textbox(s, Emu(PAGE_W - MARGIN - 2000000), Emu(9560000), Emu(2000000),
            Emu(400000), [[('2026. 05', 13, True, WHITE)]],
            align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)


# ============================================================ 03 세아그린텍은?
def vision():
    s, n = slide_new()
    header(s, '01 · 회사 소개', n)
    section_title(s, '세아그린텍은?', 'ABOUT SEAH GREENTECH')
    textbox(s, MARGIN, Emu(2350000), CONTENT_W, Emu(1100000),
            [[('끊임없는 도전과 창의적인 정신,', 19, True, NAVY)],
             [('고객에 보답하고 정도 경영을 실천하는 ', 19, True, NAVY),
              ('세아그린텍', 19, True, GREEN_DK), ('입니다.', 19, True, NAVY)]],
            line_spacing=1.5)
    blocks = [
        ('자연과 인간을 먼저 생각하는 기업',
         '아름답고 소중한 푸른 자연의 맑은 공기와 물을 아름답게 보존하여\n'
         '후손들에게 물려주는 일에 언제나 앞장서겠습니다.'),
        ('정도 경영을 실천하는 기업',
         '끊임없는 도전과 창의적인 정신을 바탕으로 고객에 보답하겠습니다.'),
    ]
    y = 4000000
    for t, body in blocks:
        rect(s, MARGIN, Emu(y), CONTENT_W, Emu(1350000), fill=BG,
             line_color=LINE, line_w=0.75)
        rect(s, MARGIN, Emu(y), Emu(90000), Emu(1350000), fill=GREEN)
        textbox(s, Emu(MARGIN + 320000), Emu(y + 230000),
                Emu(CONTENT_W - 640000), Emu(320000),
                [[(t, 13.5, True, GREEN_DK)]])
        textbox(s, Emu(MARGIN + 320000), Emu(y + 620000),
                Emu(CONTENT_W - 640000), Emu(650000),
                [[(ln, 11, False, INK)] for ln in body.split('\n')],
                line_spacing=1.35)
        y += 1600000
    rect(s, MARGIN, Emu(y + 200000), CONTENT_W, Emu(1500000), fill=NAVY)
    textbox(s, Emu(MARGIN + 350000), Emu(y + 480000), Emu(CONTENT_W - 700000),
            Emu(1000000),
            [[('세아그린텍은 충분한 제작경험과 우수한 기술력을 바탕으로 품질을 보증할 수 있는',
               11, False, WHITE)],
             [('제품만을 제작 · 시공함으로써 고객만족을 최우선으로 하는 ', 11, False, WHITE),
              ('여러분의 진정한 동반자', 11, True, RGBColor(0x8F, 0xD4, 0xAC)),
              ('가 될 것입니다.', 11, False, WHITE)]],
            line_spacing=1.6)


# ============================================================ 04 회사 현황
def status():
    s, n = slide_new()
    header(s, '01 · 회사 소개', n)
    section_title(s, '회사 현황', 'COMPANY STATUS')
    # 로고 + 미션 문구
    rect(s, MARGIN, Emu(2150000), CONTENT_W, Emu(1450000), fill=BG_GREEN)
    fit_image(s, f'{PHOTOS}/logo.png', MARGIN + 300000, 2500000, 1900000,
              750000, halign='left', border=False)
    textbox(s, Emu(MARGIN + 2500000), Emu(2420000), Emu(CONTENT_W - 2800000),
            Emu(950000),
            [[('자연을 먼저 생각하는 기업, 인간을 먼저 생각하는 기업.', 10.5, True, GREEN_DK)],
             [('아름답고 소중한 푸른 자연과 맑은 물을 아름답게 보존하여', 10, False, INK)],
             [('후손들에게 물려주는 일에 항상 앞장서겠습니다.', 10, False, INK)]],
            line_spacing=1.5)
    rows = [
        ('회 사 명', '㈜세아그린텍 (SEAH GREEN TECH CORPORATION LTD.)'),
        ('대 표 자', '윤수현 · 임철암'),
        ('설립일자', '2001년 12월 12일'),
        ('연 락 처', 'TEL 031)443-2230  ·  FAX 031)443-2246'),
        ('홈페이지', 'www.iseah.co.kr'),
        ('사 업 장', '본사·공장  경기도 화성시 마도면 마도로 312\n기술연구소  경기도 안양시 동안구 시민대로 361, 에이스평촌타워 715·716호'),
    ]
    y = 4050000
    t = add_table(s, MARGIN, Emu(y), CONTENT_W, len(rows), 2,
                  col_ratios=[1.15, 5.2], row_h=560000)
    for r, (a, b) in enumerate(rows):
        cell_set(t.cell(r, 0), [(a, 11, True, NAVY)], fill=BG)
        paras = [[(ln, 10.5, False, INK)] for ln in b.split('\n')]
        cell_set(t.cell(r, 1), paras, align=PP_ALIGN.LEFT, line_spacing=1.25)
        cell_borders(t.cell(r, 0))
        cell_borders(t.cell(r, 1))
    # 핵심 지표 타일
    tiles = [('설립', '2001', '년'), ('특허·실용신안', '20', '여 건'),
             ('ISO 인증', '3', '개 분야')]
    gap = 250000
    tw = (CONTENT_W - 2 * gap) // 3
    ty = 7900000
    for i, (t2, v, u) in enumerate(tiles):
        x = MARGIN + i * (tw + gap)
        box = rect(s, Emu(x), Emu(ty), Emu(tw), Emu(1100000), fill=BG,
                   line_color=LINE, line_w=0.75)
        rect(s, Emu(x), Emu(ty), Emu(tw), Emu(70000), fill=GREEN)
        shape_text(box, [[(t2, 10, True, MUTED)],
                         [(v, 22, True, NAVY), (' ' + u, 10, False, MUTED)]],
                   line_spacing=1.2)


# ============================================================ 05 회사 연혁
HIST = [
    ('2001. 12', '세아그린텍 설립 (인천 서구)'),
    ('2002. 05', '전문건설업 면허 취득 — 기계설비공사업'),
    ('2002. 10', '대기오염 방지시설업 면허 취득'),
    ('2004. 02', '반도체 EXHAUST SYSTEM 전문설계 및 연구실 이전 (경기 안양시 만안구)'),
    ('2005. 01', '납입자본금 증자'),
    ('2005. 03', '공장 이전 (경기 김포)'),
    ('2006. 04', '공장 확장 이전 (경기 화성 쌍송리)'),
    ('2006. 10', '㈜세아그린텍 기업부설연구소 설립'),
    ('2007. 06', 'ISO 9001:2008 인증 획득'),
    ('2007. 09', '기술혁신형 중소기업(INNO-BIZ) 선정'),
    ('2007. 10', '벤처기업 등록'),
    ('2012. 06', '㈜세아그린텍 기업부설연구소 이전 (경기 안양시 동안구)'),
    ('2013. 06', 'ISO 9001:2015 / KS Q ISO 9001:2015 품질경영시스템 인증'),
    ('2016. 12', '박만우 대표이사 퇴임 · 임철암 대표이사 취임'),
    ('2017. 01', '공장 확장 이전 (경기 화성 마도면)'),
    ('2019. 11', 'ISO 45001:2018 / KS Q 45001:2018 안전보건경영시스템 인증'),
    ('2019. 11', 'ISO 14001:2015 / KS Q 14001:2015 환경경영시스템 인증'),
    ('2022. 05', 'FM 4922 · FM 4910 인증 취득'),
]


def history():
    s, n = slide_new()
    header(s, '01 · 회사 소개', n)
    section_title(s, '회사 연혁', 'COMPANY HISTORY · 2001 – 2022')
    y = 2200000
    row_h = 400000
    lx = MARGIN + 1330000
    rect(s, Emu(lx), Emu(y + 60000), Emu(20000),
         Emu(row_h * len(HIST) - 120000), fill=LINE)
    for d, txt in HIST:
        textbox(s, MARGIN, Emu(y), Emu(1200000), Emu(row_h),
                [[(d, 10, True, NAVY)]], align=PP_ALIGN.RIGHT,
                anchor=MSO_ANCHOR.MIDDLE)
        rect(s, Emu(lx - 50000), Emu(y + row_h // 2 - 60000), Emu(120000),
             Emu(120000), fill=GREEN, shape=MSO_SHAPE.OVAL)
        textbox(s, Emu(lx + 260000), Emu(y), Emu(PAGE_W - MARGIN - lx - 260000),
                Emu(row_h), [[(txt, 10, False, INK)]],
                anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)
        y += row_h


# ============================================================ 06 사업장 전경
def sites():
    s, n = slide_new()
    header(s, '01 · 회사 소개', n)
    section_title(s, '사업장 전경', 'BUSINESS SITES')
    cards = [
        ('본사 및 공장', '경기도 화성시 마도면 마도로 312',
         'TEL 031)356-3644 · FAX 031)356-4461', f'{PHOTOS}/site_factory.png'),
        ('기술연구소', '경기도 안양시 동안구 시민대로 361, 에이스평촌타워 715·716호',
         'TEL 031)443-2230 · FAX 031)443-2246', f'{PHOTOS}/site_lab.png'),
    ]
    y = 2200000
    for title, addr, tel, img in cards:
        card_h = 3600000
        rect(s, MARGIN, Emu(y), CONTENT_W, Emu(card_h), fill=WHITE,
             line_color=LINE, line_w=1.0)
        rect(s, MARGIN, Emu(y), CONTENT_W, Emu(90000), fill=NAVY)
        textbox(s, Emu(MARGIN + 280000), Emu(y + 260000), Emu(2300000),
                Emu(350000), [[(title, 14, True, NAVY)]])
        rect(s, Emu(MARGIN + 280000), Emu(y + 680000), Emu(700000), Emu(35000),
             fill=GREEN)
        textbox(s, Emu(MARGIN + 280000), Emu(y + 850000), Emu(2450000),
                Emu(1600000),
                [[('주소', 9.5, True, GREEN_DK)], [(addr, 10, False, INK)],
                 [('', 6, False, INK)],
                 [('연락처', 9.5, True, GREEN_DK)], [(tel, 9.5, False, INK)]],
                line_spacing=1.3)
        fit_image(s, img, MARGIN + 2900000, y + 260000, CONTENT_W - 3180000,
                  card_h - 520000)
        y += card_h + 300000


# ============================================================ 07 조직도
def orgchart():
    s, n = slide_new()
    header(s, '01 · 회사 소개', n)
    section_title(s, '회사 조직도', 'ORGANIZATION CHART')
    cx = PAGE_W // 2
    ceo = rect(s, Emu(cx - 900000), Emu(2250000), Emu(1800000), Emu(520000),
               fill=NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    shape_text(ceo, [[('대표이사', 15, True, WHITE)]])
    # 이사회 · 감사 · 품질관리부 (참모)
    side = [('이사회', MARGIN, 2350000), ('감사', MARGIN, 3050000),
            ('품질관리부', PAGE_W - MARGIN - 1400000, 2700000)]
    for name, x, yy in side:
        b = rect(s, Emu(x), Emu(yy), Emu(1400000), Emu(420000), fill=WHITE,
                 line_color=GREEN, line_w=1.2, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        shape_text(b, [[(name, 10.5, True, GREEN_DK)]])
    rect(s, Emu(MARGIN + 1400000), Emu(2540000), Emu(cx - 900000 - MARGIN - 1400000),
         Emu(20000), fill=LINE)
    rect(s, Emu(MARGIN + 1400000), Emu(3240000), Emu(180000), Emu(20000), fill=LINE)
    rect(s, Emu(MARGIN + 1580000), Emu(2540000), Emu(20000), Emu(720000), fill=LINE)
    rect(s, Emu(cx + 900000), Emu(2890000), Emu(PAGE_W - MARGIN - 1400000 - cx - 900000),
         Emu(20000), fill=LINE)
    rect(s, Emu(cx + 1500000), Emu(2540000), Emu(20000), Emu(370000), fill=LINE)
    # 본부 5개
    rect(s, Emu(cx - 10000), Emu(2770000), Emu(20000), Emu(680000), fill=LINE)
    div_names = [('환경사업본부', ['기술영업팀', '설계·기술팀', '공사관리팀']),
                 ('전장사업본부', ['전기·계장팀', '자동제어팀']),
                 ('생산본부', ['생산1팀 (FRP)', '생산2팀 (METAL)', '생산3팀 (환경)']),
                 ('관리부', ['인사·관리팀', '경리·회계팀']),
                 ('기술연구소', ['신기술연구팀', '연구·개발팀'])]
    gap = 150000
    bw = (CONTENT_W - 4 * gap) // 5
    bx0 = MARGIN
    line_y = 3450000
    rect(s, Emu(bx0 + bw // 2), Emu(line_y), Emu(CONTENT_W - bw), Emu(20000),
         fill=LINE)
    for i, (dname, teams) in enumerate(div_names):
        x = bx0 + i * (bw + gap)
        rect(s, Emu(x + bw // 2), Emu(line_y), Emu(20000), Emu(250000), fill=LINE)
        b = rect(s, Emu(x), Emu(line_y + 250000), Emu(bw), Emu(700000),
                 fill=GREEN, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        shape_text(b, [[(dname, 10.5, True, WHITE)]])
        ty = line_y + 250000 + 700000 + 250000
        rect(s, Emu(x + bw // 2), Emu(line_y + 950000), Emu(20000), Emu(250000),
             fill=LINE)
        for j, tm in enumerate(teams):
            c = rect(s, Emu(x), Emu(ty), Emu(bw), Emu(620000), fill=WHITE,
                     line_color=LINE, line_w=1.0)
            shape_text(c, [[(tm, 9.5, True, INK)]])
            ty += 760000
    box = rect(s, MARGIN, Emu(8250000), CONTENT_W, Emu(900000), fill=BG,
               line_color=LINE, line_w=0.75)
    shape_text(box, [
        [('5본부 · 12팀', 11, True, NAVY),
         ('  ·  이사회 · 감사 및 대표이사 직속 품질관리부를 두어 투명하고 책임있는 '
          '경영을 실천합니다.', 10, False, INK)]])


# ============================================================ 08 등록증·인증서
def registrations():
    s, n = slide_new()
    header(s, '01 · 회사 소개', n)
    section_title(s, '주요 등록증 및 인증서', 'REGISTRATIONS & CERTIFICATIONS')
    reg = [
        ('등록 번호', '등록일', '내용'),
        ('인천서구 2002-12-02호', '2002. 05. 22', '전문건설업 등록증 — 기계설비공사업'),
        ('제20062844호', '2006. 10. 23', '기업부설연구소 인정서'),
        ('제39호', '2012. 03. 02', '대기 환경전문공사업 등록증'),
    ]
    cert = [
        ('인증 번호', '인증일', '내용'),
        ('KQA-Q203060', '2013. 06. 03', 'ISO 9001:2015 / KS Q ISO 9001:2015 품질경영시스템'),
        ('KQA-OH19123', '2019. 11. 19', 'ISO 45001:2018 / KS Q 45001:2018 안전보건경영시스템'),
        ('KQA-E19834', '2019. 11. 19', 'ISO 14001:2015 / KS Q 14001:2015 환경경영시스템'),
    ]
    thumbs1 = ['p20.jpg', 'p21.jpg', 'p19.jpg']
    thumbs2 = ['p37.jpg', 'p36.jpg', 'p35.jpg']

    def block(y, title, rows, thumbs):
        sub_heading(s, y, title)
        ty = y + 450000
        t = add_table(s, MARGIN, Emu(ty), CONTENT_W, len(rows), 3,
                      col_ratios=[1.7, 1.1, 3.4], row_h=380000)
        for r, row in enumerate(rows):
            for c, v in enumerate(row):
                if r == 0:
                    cell_set(t.cell(r, c), [(v, 9.5, True, WHITE)], fill=NAVY)
                    cell_borders(t.cell(r, c), color='142D4B')
                else:
                    cell_set(t.cell(r, c), [(v, 9.5, False, INK)],
                             align=PP_ALIGN.LEFT if c == 2 else PP_ALIGN.CENTER)
                    cell_borders(t.cell(r, c))
        iy = ty + 380000 * len(rows) + 200000
        gap = 250000
        tw = (CONTENT_W - 2 * gap) // 3
        for i, fn in enumerate(thumbs):
            fit_image(s, f'{SCANS}/{fn}', MARGIN + i * (tw + gap), iy, tw,
                      1500000)
        return iy + 1650000

    y2 = block(2100000, '등록증', reg, thumbs1)
    block(y2 + 100000, 'ISO 인증서', cert, thumbs2)


# ============================================================ 09 특허·실용신안
PAT = [
    ('제10-1879769호', '2018. 07. 12', '모듈형 폐가스 처리 장치'),
    ('제10-1883213호', '2018. 07. 24', '내식성 및 난연성이 뛰어난 배기덕트 및 이의 제작 방법'),
    ('제10-1881762호', '2018. 07. 19', '조립식 망상 충진판을 가진 자가 세정 폐가스 처리 장치'),
    ('제10-1902411호', '2018. 09. 19', '자가 세정 폐가스 처리 장치'),
    ('제10-1848791호', '2018. 04. 29', '조립식 망상 충진판을 가진 모듈형 폐가스 처리 장치'),
    ('제10-0133873호', '2020. 10. 16', '폐가스 처리를 위한 모듈형 필터 장치'),
    ('제10-0042835호', '2021. 06. 29', 'CO₂ 가스를 이용한 알칼리성 폐가스 처리설비'),
]
UTIL = [
    ('제20-0415566호', '2006. 04. 27', '가스유량조절 장치'),
    ('제20-0427219호', '2006. 09. 15', '임펠러 밸런싱 유지에 적합한 캡을 가진 팬'),
    ('제20-0440502호', '2008. 06. 10', '멀티 스크러버'),
]


def patents():
    s, n = slide_new()
    header(s, '01 · 회사 소개', n)
    section_title(s, '주요 특허 및 실용신안', 'PATENTS & UTILITY MODELS')

    def block(y, title, rows, note=None):
        sub_heading(s, y, title, note)
        ty = y + 450000
        t = add_table(s, MARGIN, Emu(ty), CONTENT_W, len(rows) + 1, 4,
                      col_ratios=[0.55, 1.5, 1.15, 3.6], row_h=400000)
        hdr = ('NO.', '등록 번호', '등록일', '내용')
        for c, v in enumerate(hdr):
            cell_set(t.cell(0, c), [(v, 9.5, True, WHITE)], fill=NAVY)
            cell_borders(t.cell(0, c), color='142D4B')
        for r, row in enumerate(rows, start=1):
            fill = ROW_ALT if r % 2 == 0 else WHITE
            cell_set(t.cell(r, 0), [(str(r), 9.5, False, MUTED)], fill=fill)
            cell_borders(t.cell(r, 0))
            for c, v in enumerate(row, start=1):
                cell_set(t.cell(r, c), [(v, 9.5, False, INK)], fill=fill,
                         align=PP_ALIGN.LEFT if c == 3 else PP_ALIGN.CENTER)
                cell_borders(t.cell(r, c))
        return ty + 400000 * (len(rows) + 1)

    y2 = block(2100000, '주요 특허증', PAT, '외 14건 보유')
    block(y2 + 500000, '주요 실용신안등록증', UTIL)


# ============================================================ 10-11 주요 실적
PROJ1 = [
    ('M11 MAIN SCRUBBER SYSTEM 제작 설치 공사', 'SK hynix', '2007'),
    ('가스저장소 중화설비 개선 공사', 'SK hynix', '2009'),
    ('M8 흡수식 SCRUBBER MODIFY 공사', 'SK hynix', '2010'),
    ('M12 MAIN SCRUBBER 설치 공사', 'SK hynix', '2011~2012'),
    ("청주 자재창고(가스저장소) SCR' SYSTEM 설치 공사", 'SK hynix', '2013'),
    ('M7B B-Line 개조 PJT MAIN SCRUBBER 설치 공사', 'SK hynix', '2013'),
    ('M11 Cu Side FAB PJT. 비상배기 중화탑', 'SK hynix', '2013'),
    ('SK hynix 통합 분석센터 (DRY SCRUBBER)', 'SK hynix', '2013'),
    ('SMP W-1 PROJECT', '삼성정밀', '2013'),
    ('Effluent Treatment Package', 'POSCO', '2013'),
    ('M14 MAIN SCRUBBER 설치 공사 (Ph.1~2)', 'SK hynix', '2014~2016'),
    ('A-PROJECT', 'SAMSUNG', '2014'),
    ('S3 PROJECT 배기 시설 공사 (Ph.1~2)', 'SAMSUNG', '2014~2015'),
    ('STATS Chippac Korea 공사', 'STATS Chippac Korea', '2014'),
    ('SEMES 대기방지시설', 'SEMES', '2015'),
    ('P-PJT FAB동 옥상배기 공사 (Ph.1,3,4)', 'SAMSUNG', '2016~2017'),
    ('스크러버 제작설치 및 FRP LINING 공사', '대성철강', '2016'),
    ('델코 SCRUBBER MODIFY 공사', '델코', '2016'),
    ('천안 L5 FRP FAN', 'SAMSUNG', '2017'),
]
PROJ2 = [
    ('M15 PJT (Ph.1)', 'SK hynix', '2017'),
    ('M16 PJT (Ph.1~2)', 'SK hynix', '2018~2021'),
    ('E-PJT 옥상 배기 공사', 'SAMSUNG', '2018'),
    ('P2-PROJECT 옥상배기공사 (Ph.1,3,4)', 'SAMSUNG', '2019~2020'),
    ('SDC I-PJT', 'SAMSUNG ENGINEERING', '2019'),
    ('P3-PROJECT 옥상배기공사 (Ph.1,2,3,4)', 'SAMSUNG', '2021~2023'),
    ('M15 PJT (Ph.2)', 'SK hynix', '2022'),
    ('P4-PROJECT 옥상배기공사 (Ph.1,2,3,4)', 'SAMSUNG', '2023~2026'),
    ('NRD-K', 'SAMSUNG', '2024'),
    ('M15X PJT (Ph.3,4)', 'SK hynix', '2024~2025'),
    ('P&T PJT', 'SK hynix', '2025'),
    ('Y PJT (Ph.1)', 'SK hynix', '2026'),
]


def projects(rows, part, rng):
    s, n = slide_new()
    header(s, '01 · 회사 소개', n)
    section_title(s, f'주요 실적 ({part})', 'MAJOR PROJECTS · ' + rng)
    y = 2250000
    row_h = 360000 if len(rows) > 15 else 430000
    t = add_table(s, MARGIN, Emu(y), CONTENT_W, len(rows) + 1, 3,
                  col_ratios=[3.9, 1.4, 1.05], row_h=row_h)
    hdr = ('공사명', '발주처', '년도')
    for c, v in enumerate(hdr):
        cell_set(t.cell(0, c), [(v, 10, True, WHITE)], fill=NAVY)
        cell_borders(t.cell(0, c), color='142D4B')
    for r, row in enumerate(rows, start=1):
        fill = ROW_ALT if r % 2 == 0 else WHITE
        for c, v in enumerate(row):
            cell_set(t.cell(r, c), [(v, 9.5, False, INK)], fill=fill,
                     align=PP_ALIGN.LEFT if c == 0 else PP_ALIGN.CENTER)
            cell_borders(t.cell(r, c))


# ============================================================ 13 대기오염방지
def scrubbers():
    s, n = slide_new()
    header(s, '02 · 제품 소개', n)
    section_title(s, '대기오염방지시스템 설계 및 시공', 'AIR POLLUTION CONTROL SYSTEM')
    tx_w = 3600000
    ph_x = MARGIN + tx_w + 250000
    ph_w = PAGE_W - MARGIN - ph_x
    # --- 1) Wet Scrubber
    y = 2050000
    sub_heading(s, y, '1)  WET SCRUBBER SYSTEM')
    body_y = y + 500000
    textbox(s, MARGIN, Emu(body_y), Emu(tx_w), Emu(300000),
            [[('원리', 10.5, True, GREEN_DK)]])
    textbox(s, MARGIN, Emu(body_y + 300000), Emu(tx_w), Emu(1250000),
            [[('다량의 액적 및 액막을 형성시켜 처리가스와의 접촉을 용이하게 하여 '
               '배기가스 내 유해성 가스 및 분진을 제거합니다. 유해가스는 흡수 후 '
               '물리화학적 반응으로, 입자상 물질은 직접차단 · 관성충돌 · 확산 등으로 '
               '제거됩니다.', 9.5, False, INK)]], line_spacing=1.3)
    textbox(s, MARGIN, Emu(body_y + 1600000), Emu(tx_w), Emu(300000),
            [[('특징', 10.5, True, GREEN_DK)]])
    bullets(s, MARGIN, body_y + 1900000, tx_w,
            ['가스 · 미세분진(Dust) · Mist 동시 처리 가능',
             '포집된 분진의 재비산 우려가 없음',
             '고온 · 고압가스 취급 가능',
             '수리 및 충진물 보수가 용이함',
             '운전 압력손실이 낮음'], h=1550000)
    textbox(s, MARGIN, Emu(body_y + 3450000), Emu(tx_w), Emu(600000),
            [[('용도  ', 10.5, True, GREEN_DK),
              ('반도체 · 화학제조 · 산세정 · 폐수처리 공정', 9.5, False, INK)]])
    fit_image(s, f'{PHOTOS}/wet1.png', ph_x, y + 500000, ph_w, 1800000)
    fit_image(s, f'{PHOTOS}/wet2.png', ph_x, y + 2400000, ph_w, 1800000)
    # --- 2) Dry Scrubber
    y = 6350000
    sub_heading(s, y, '2)  DRY SCRUBBER')
    body_y = y + 500000
    bullets(s, MARGIN, body_y, tx_w,
            ['특수코팅 화학흡착제로 가스처리효율 극대화',
             '유해가스를 선택적으로 제거',
             '특수 코팅에 의한 흡착력 증가로 Life time 우수',
             '화학흡착 방식으로 흡착된 유해가스가 탈착되지 않음'], h=1300000)
    textbox(s, MARGIN, Emu(body_y + 1350000), Emu(tx_w), Emu(320000),
            [[('용도  ', 10.5, True, GREEN_DK),
              ('반도체 · 전자 · 화학공장의 유해가스 포집', 9.5, False, INK)]])
    textbox(s, MARGIN, Emu(body_y + 1750000), Emu(tx_w), Emu(300000),
            [[('제거 가능한 오염물질', 10.5, True, GREEN_DK)]])
    textbox(s, MARGIN, Emu(body_y + 2050000), Emu(tx_w), Emu(800000),
            [[('SiH₄, DCS, PH₃, AsH₃, NH₃, TEOS, HCl, Cl₂, BCl₃, HF, F₂, SO₂, '
               'H₂S, CH₃SH, HCN, PFCs, SF₆, NF₃, NOx, N₂O', 9.5, False, INK)]],
            line_spacing=1.3)
    fit_image(s, f'{PHOTOS}/dry1.png', ph_x, y + 500000, ph_w, 1300000)
    fit_image(s, f'{PHOTOS}/dry2.png', ph_x, y + 1900000, ph_w, 1300000)


# ============================================================ 14 FRP PART 1
def frp1():
    s, n = slide_new()
    header(s, '02 · 제품 소개', n)
    section_title(s, 'FRP PART — FM FRP · FRP FAN', 'FRP PRODUCTS (1)')
    # --- FM FRP
    y = 2050000
    sub_heading(s, y, '1)  FM FRP')
    bullets(s, MARGIN, y + 480000, CONTENT_W,
            ['화재 발생 시 연기 발생을 최소화하고 2차 피해를 예방',
             ('단일모재 : ', '이중모재 FM FRP의 단점을 보완한 단일 모재로 FM 인증 획득 — '
              '내식층 · 보강층 모두 내식난연수지(Brominated Bisphenolic Vinyl ester) 사용'),
             ('우수한 내식성 : ', '기존 FRP 제품과 동등 이상의 내식성 및 유지보수성'),
             ('제작 · 시공성 : ', '제작방법 단순화, 시공상 제약 없음'),
             ('SCRUBBER 제작 가능 : ', 'DUCT뿐만 아니라 FM 4910 인증 Material로 SCRUBBER 제작 가능')],
            h=1900000)
    iy = y + 2500000
    fit_image(s, f'{PHOTOS}/fm_cert.png', MARGIN, iy, 2600000, 2050000)
    fit_image(s, f'{PHOTOS}/fmfrp1.png', MARGIN + 2800000, iy, 1650000, 2050000)
    fit_image(s, f'{PHOTOS}/fmfrp2.png', MARGIN + 4600000, iy, 1650000, 2050000)
    # --- FRP FAN
    y = 6900000
    sub_heading(s, y, '2)  FRP FAN')
    bullets(s, MARGIN, y + 480000, CONTENT_W,
            ['FRP · CFRP · STS304+Teflon coating Impeller 제작 가능 — 가스 접촉부위가 '
             '초내식 FRP 수지 또는 Teflon이므로 Chemical gas 부식 없이 반영구적 사용',
             'Impeller 및 FRP Casing 내 공기 흐름이 원활하여 풍량 · 풍압범위가 넓고 '
             '운전효율 80~85%의 경제적 운전 가능',
             '운전손실이 적고 소음 · 진동이 극히 적으며 점검이 용이',
             'Pulley · Impeller가 Busing type으로 탈착 및 FAN 전체 분해가 용이, '
             'Belt · Motor · Bearing 등 별도 Safety cover로 관리 용이'],
            h=1500000)
    iy = y + 1550000
    gap = 250000
    tw = (CONTENT_W - 2 * gap) // 3
    for i, fn in enumerate(['fan1.png', 'fan2.png', 'fan3.png']):
        fit_image(s, f'{PHOTOS}/{fn}', MARGIN + i * (tw + gap), iy, tw, 1250000)


# ============================================================ 15 FRP PART 2
def frp2():
    s, n = slide_new()
    header(s, '02 · 제품 소개', n)
    section_title(s, 'FRP DUCT & FITTING · TANK & PUMP', 'FRP PRODUCTS (2)')
    y = 2050000
    sub_heading(s, y, '3)  FRP DUCT & FITTING')
    bullets(s, MARGIN, y + 480000, CONTENT_W,
            [('FRP Duct : ', '사각 및 원형으로 제작 — 내식난연수지를 사용하여 내식 · 내열성 우수'),
             '무게가 가볍고 설치가 용이하여 타소재 제품 대비 훨씬 경제적',
             '반도체 · 화학공업 · 하수처리장 등 산업체 오염가스 이송라인에 사용',
             ('FRP Fitting류 : ', 'Damper(원형 · 사각) · Elbow(원형 · 사각) · Reducer 外')],
            h=1500000)
    iy = y + 2050000
    gap = 250000
    tw = (CONTENT_W - 2 * gap) // 3
    for i, fn in enumerate(['duct1.png', 'duct2.png', 'fitting.png']):
        fit_image(s, f'{PHOTOS}/{fn}', MARGIN + i * (tw + gap), iy, tw, 1650000)
    y = 6100000
    sub_heading(s, y, '4)  TANK & PUMP')
    bullets(s, MARGIN, y + 480000, Emu(3600000),
            [('FRP Storage Tank : ', '각종 화학약품 저장 · 용액 운반용 탱크, '
              '반도체 및 산업용 초순수 저장탱크로 사용'),
             ('FRP PUMP', '')], h=1400000)
    fit_image(s, f'{PHOTOS}/tank.png', MARGIN + 3850000, y + 480000,
              CONTENT_W - 3850000, 2700000)


# ============================================================ 17 연구소 현황
def lab():
    s, n = slide_new()
    header(s, '03 · 연구소 소개', n)
    section_title(s, '연구소 현황', 'R&D CENTER')
    textbox(s, MARGIN, Emu(2250000), CONTENT_W, Emu(700000),
            [[('세아그린텍 기업부설연구소는 환경오염방지시설과 관련된 핵심기술 및 '
               'FRP 소재 등을 개발하여', 11, False, INK)],
             [('전문성과 기술력 확보를 위해 설립되었습니다.', 11, False, INK)]],
            line_spacing=1.5)
    rows = [
        ('연구소명', '세아그린텍 기업부설연구소'),
        ('연구분야', '난연소재 개발 · Scrubber system 개발 · 신규 아이템 발굴'),
        ('연구인력', '7명 (대기환경기술사 外)'),
        ('설 립 일', '2006년 10월 23일'),
        ('연 락 처', 'TEL 031)443-2230'),
        ('소 재 지', '경기도 안양시 동안구 관양동 883, 에이스평촌타워 715호'),
    ]
    y = 3250000
    t = add_table(s, MARGIN, Emu(y), CONTENT_W, len(rows), 2,
                  col_ratios=[1.15, 5.2], row_h=520000)
    for r, (a, b) in enumerate(rows):
        cell_set(t.cell(r, 0), [(a, 11, True, NAVY)], fill=BG)
        cell_set(t.cell(r, 1), [(b, 10.5, False, INK)], align=PP_ALIGN.LEFT)
        cell_borders(t.cell(r, 0))
        cell_borders(t.cell(r, 1))
    # 연구분야 카드
    y = 6600000
    cards = [('난연소재 개발', 'FM 인증 FRP 등\n난연 · 내식 소재 연구'),
             ('Scrubber System', 'Modulpak 충진재 등\n고효율 스크러버 개발'),
             ('신규 아이템 발굴', 'De-NH₃ System 등\n친환경 처리기술 연구')]
    gap = 250000
    tw = (CONTENT_W - 2 * gap) // 3
    for i, (t2, body) in enumerate(cards):
        x = MARGIN + i * (tw + gap)
        rect(s, Emu(x), Emu(y), Emu(tw), Emu(1500000), fill=BG,
             line_color=LINE, line_w=0.75)
        rect(s, Emu(x), Emu(y), Emu(tw), Emu(70000), fill=GREEN)
        textbox(s, Emu(x + 200000), Emu(y + 250000), Emu(tw - 400000),
                Emu(320000), [[(t2, 11, True, NAVY)]])
        textbox(s, Emu(x + 200000), Emu(y + 650000), Emu(tw - 400000),
                Emu(750000),
                [[(ln, 9.5, False, MUTED)] for ln in body.split('\n')],
                line_spacing=1.3)


# ============================================================ 18 기술개발 1
def tech1():
    s, n = slide_new()
    header(s, '03 · 연구소 소개', n)
    section_title(s, '기술 개발 — Scrubber Packing', 'MODULPAK / MODULPAKPLUS')
    y = 2100000
    sub_heading(s, y, 'Scrubber Packing 개발 (Modulpak · Modulpakplus)')
    textbox(s, MARGIN, Emu(y + 500000), CONTENT_W, Emu(300000),
            [[('원리', 10.5, True, GREEN_DK)]])
    textbox(s, MARGIN, Emu(y + 800000), CONTENT_W, Emu(600000),
            [[('내부 구조체를 통과하면서 물리적 · 화학적 흡수(와류, 충돌, 확산, '
               '중화반응 등)를 통해 가스를 처리합니다.', 10, False, INK)]],
            line_spacing=1.3)
    textbox(s, MARGIN, Emu(y + 1400000), CONTENT_W, Emu(300000),
            [[('특징', 10.5, True, GREEN_DK)]])
    bullets(s, MARGIN, y + 1700000, CONTENT_W,
            ['Wet scrubber body 내 충전하는 구조물로서 기존 Packing의 여러 기능을 개선한 제품',
             'Inlet 배기가스 특성과 Hz에 따라 MODULPAK 내부 구성 변경 가능',
             '장시간 사용 시에도 Filter 고정 불량 없음',
             '파손이 없고 세정 · 세척 · 교체 용이',
             '상대적으로 비표면적과 공극율이 큼'], h=1700000)
    iy = y + 3500000
    fit_image(s, f'{PHOTOS}/pak1.png', MARGIN, iy, 3000000, 2000000)
    fit_image(s, f'{PHOTOS}/pak2.png', MARGIN + 3300000, iy, 3000000, 2000000)
    y2 = iy + 2200000
    textbox(s, MARGIN, Emu(y2), CONTENT_W, Emu(300000),
            [[('CFD 유동해석을 통한 시뮬레이션', 10.5, True, GREEN_DK)]])
    fit_image(s, f'{PHOTOS}/cfd1.png', MARGIN, y2 + 330000, 2600000, 1300000)
    fit_image(s, f'{PHOTOS}/cfd2.png', MARGIN + 2900000, y2 + 330000, 3400000,
              1300000)


# ============================================================ 19 기술개발 2
def tech2():
    s, n = slide_new()
    header(s, '03 · 연구소 소개', n)
    section_title(s, '기술 개발 — 자가 세정 폐가스 처리 장치',
                  'SELF-CLEANING WASTE GAS TREATMENT')
    y = 2100000
    sub_heading(s, y, '조립식 망상 충진판을 가진 자가 세정 폐가스 처리 장치 특허')
    textbox(s, MARGIN, Emu(y + 500000), CONTENT_W, Emu(650000),
            [[('결합방법 — Pin 고정방식', 11, True, GREEN_DK)],
             [('장시간 사용 시에도 Packing 틈이 벌어지지 않아 처리 성능이 안정적으로 '
               '유지됩니다.', 10, False, INK)]], line_spacing=1.5)
    fit_image(s, f'{PHOTOS}/pin_block.png', MARGIN, y + 1350000, CONTENT_W,
              5600000)


# ============================================================ 20 기술개발 3
def tech3():
    s, n = slide_new()
    header(s, '03 · 연구소 소개', n)
    section_title(s, '기술 개발 — De-NH₃ SYSTEM', 'CO₂ BASED NH₃ TREATMENT')
    y = 2100000
    sub_heading(s, y, 'CO₂ 가스를 이용한 De-NH₃ SYSTEM')
    textbox(s, MARGIN, Emu(y + 480000), CONTENT_W, Emu(320000),
            [[('원리  ', 10.5, True, GREEN_DK),
              ('순환수에 CO₂를 용해 → 용해된 CO₂로 NH₃ 성분을 중화 처리', 10, False, INK)]])
    # 비교 표
    ty = y + 950000
    t = add_table(s, MARGIN, Emu(ty), CONTENT_W, 3, 2, col_ratios=[1, 1],
                  row_h=500000)
    cell_set(t.cell(0, 0), [('기존 — H₂SO₄를 이용한 NH₃ 처리', 10, True, WHITE)],
             fill=MUTED)
    cell_set(t.cell(0, 1), [('개발 — CO₂를 이용한 NH₃ 처리', 10, True, WHITE)],
             fill=GREEN_DK)
    cell_borders(t.cell(0, 0), color='5B6672')
    cell_borders(t.cell(0, 1), color='1E6B41')
    cell_set(t.cell(1, 0),
             [[('순환수에 포함된 H₂SO₄로 NH₃ 성분 중화', 9.5, False, INK)]],
             align=PP_ALIGN.LEFT, line_spacing=1.3)
    cell_set(t.cell(1, 1),
             [[('순환수에 CO₂를 용해 → 용해된 CO₂(H₂CO₃, HCO₃⁻)로 NH₃ 성분 중화',
                9.5, False, INK)],
              [('CO₂ 버블화 & 높은 압력 조건으로 NH₃와의 반응성 향상', 9.5, False, INK)]],
             align=PP_ALIGN.LEFT, line_spacing=1.3)
    cell_set(t.cell(2, 0),
             [[('반응식  ', 9.5, True, NAVY),
               ('2NH₃ + H₂SO₄ → (NH₄)₂SO₄', 9.5, False, INK)]],
             align=PP_ALIGN.LEFT)
    cell_set(t.cell(2, 1),
             [[('반응식  ', 9.5, True, NAVY),
               ('2NH₃ + CO₂ + H₂O → (NH₄)₂CO₃', 9.5, False, INK)]],
             align=PP_ALIGN.LEFT)
    for r in (1, 2):
        for c in (0, 1):
            cell_borders(t.cell(r, c))
    t.rows[1].height = Emu(1250000)
    t.rows[2].height = Emu(500000)
    # 특징
    fy = ty + 2450000
    box = rect(s, MARGIN, Emu(fy), CONTENT_W, Emu(1000000), fill=BG_GREEN)
    shape_text(box, [
        [('특징', 10.5, True, GREEN_DK)],
        [('H₂SO₄ 약품을 사용하지 않아 위험물 취급 사고 위험성이 낮고, 안전시설 '
          '설치 · 유지관리 비용이 절감됩니다.', 10, False, INK)]],
        line_spacing=1.5)
    # Pilot test
    py = fy + 1250000
    textbox(s, MARGIN, Emu(py), CONTENT_W, Emu(600000),
            [[('Pilot Test를 통한 효율 검증', 10.5, True, GREEN_DK)],
             [('CO₂ 가스를 이용한 알칼리성 폐가스 처리설비 특허 등록', 9.5, False, MUTED)]],
            line_spacing=1.4)
    iy = py + 700000
    fit_image(s, f'{PHOTOS}/pilot1.png', MARGIN, iy, 3450000, 2200000)
    fit_image(s, f'{PHOTOS}/pilot2.png', MARGIN + 3700000, iy, 2600000, 2200000)


# ============================================================ 21 뒷표지
def backcover():
    s, n = slide_new()
    rect(s, 0, 0, PAGE_W, PAGE_H, fill=NAVY)
    rect(s, 0, Emu(3100000), PAGE_W, Emu(60000), fill=GREEN)
    textbox(s, MARGIN, Emu(3600000), CONTENT_W, Emu(700000),
            [[('THANK YOU', 40, True, WHITE, False, 150)]])
    textbox(s, MARGIN, Emu(4550000), CONTENT_W, Emu(400000),
            [[('세상을 아름답고 푸르게 만드는 사람들이 모인 회사', 12, False,
               RGBColor(0xC9, 0xD6, 0xE2))]])
    textbox(s, MARGIN, Emu(4980000), CONTENT_W, Emu(400000),
            [[('㈜세아그린텍 ', 16, True, WHITE),
              ('SEAH GREENTECH CO., LTD.', 11, True, RGBColor(0x9F, 0xC9, 0xAF))]])
    info = [
        ('본사 및 공장', '경기도 화성시 마도면 마도로 312   |   TEL 031)356-3644 · FAX 031)356-4461'),
        ('기술연구소', '경기도 안양시 동안구 시민대로 361, 에이스평촌타워 715·716호   |   TEL 031)443-2230 · FAX 031)443-2246'),
        ('홈페이지', 'www.iseah.co.kr'),
    ]
    y = 6100000
    for t2, b in info:
        textbox(s, MARGIN, Emu(y), Emu(1500000), Emu(300000),
                [[(t2, 10, True, RGBColor(0x8F, 0xD4, 0xAC))]])
        textbox(s, Emu(MARGIN + 1600000), Emu(y), Emu(CONTENT_W - 1600000),
                Emu(560000), [[(b, 10, False, WHITE)]], line_spacing=1.3)
        y += 620000
    rect(s, MARGIN, Emu(9330000), Emu(1150000), Emu(45000), fill=GREEN)
    textbox(s, MARGIN, Emu(9500000), CONTENT_W, Emu(300000),
            [[('COMPANY PROFILE · 2026. 05', 9, True,
               RGBColor(0xC9, 0xD6, 0xE2), False, 100)]])


# ================================================================== 조립
cover()                                                            # 01
divider('01', '회사 소개', 'COMPANY INTRODUCTION',
        ['세아그린텍은? · 회사 현황 · 회사 연혁', '사업장 전경 · 회사 조직도',
         '주요 등록증 및 인증서', '주요 특허 및 실용신안', '주요 실적'])   # 02
vision()                                                           # 03
status()                                                           # 04
history()                                                          # 05
sites()                                                            # 06
orgchart()                                                         # 07
registrations()                                                    # 08
patents()                                                          # 09
projects(PROJ1, '1 / 2', '2007 – 2017')                            # 10
projects(PROJ2, '2 / 2', '2017 – 2026')                            # 11
divider('02', '제품 소개', 'PRODUCTS',
        ['대기오염방지시스템 설계 및 시공 — WET · DRY SCRUBBER',
         'FM FRP · FRP FAN', 'FRP DUCT & FITTING · TANK & PUMP'])   # 12
scrubbers()                                                        # 13
frp1()                                                             # 14
frp2()                                                             # 15
divider('03', '연구소 소개', 'R&D CENTER',
        ['연구소 현황', '기술 개발 — Scrubber Packing (Modulpak)',
         '기술 개발 — 자가 세정 폐가스 처리 장치',
         '기술 개발 — CO₂ 가스를 이용한 De-NH₃ SYSTEM'])              # 16
lab()                                                              # 17
tech1()                                                            # 18
tech2()                                                            # 19
tech3()                                                            # 20
backcover()                                                        # 21

assert PAGE_NO == TOTAL, PAGE_NO
prs.save(OUT)
print('saved', OUT, 'pages:', PAGE_NO)
