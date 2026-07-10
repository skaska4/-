# -*- coding: utf-8 -*-
"""㈜세아그린텍 공사지명원 — 통일 디자인 재구성 생성 스크립트.

디자인 시스템
  - 판형   : 원본과 동일한 A4 세로형(7,239,000 x 10,288,588 EMU)
  - 색상   : NAVY(#142D4B) 본문 구조색 / GREEN(#2E8B57) 포인트색
  - 서체   : 맑은 고딕 (한글·영문 공통)
  - 구조   : 모든 페이지 공통 머리글(섹션 번호·회사명)과 꼬리글(연락처·쪽번호)
  - 스캔문서: 통일된 캡션 바 + 회색 테두리 프레임 안에 배치

사용법: python3 build_deck.py <scans_dir> <out.pptx>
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
import os

SCANS = sys.argv[1] if len(sys.argv) > 1 else 'scans'
OUT = sys.argv[2] if len(sys.argv) > 2 else 'output.pptx'

# ------------------------------------------------------------------ palette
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
MARGIN = Emu(457200)                      # 좌우 여백 0.5"
CONTENT_W = Emu(PAGE_W - 2 * MARGIN)
HDR_RULE_Y = Emu(870000)
FTR_Y = Emu(9760000)

prs = Presentation()
prs.slide_width = PAGE_W
prs.slide_height = PAGE_H
BLANK = prs.slide_layouts[6]

PAGE_NO = 0


def slide_new():
    global PAGE_NO
    PAGE_NO += 1
    return prs.slides.add_slide(BLANK), PAGE_NO


# ------------------------------------------------------------------ helpers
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
    """lines: list of runs-lists; each runs-list = [(text, size, bold, color), ...]"""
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
    for e in 'BTRL':                 # insert(0) 반복 → 최종 L,R,T,B 순서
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
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    else:
        cell.fill.solid()
        cell.fill.fore_color.rgb = WHITE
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


# ------------------------------------------------------- chrome (머리/꼬리글)
def header(slide, eyebrow, page_no=None):
    """eyebrow 예: '01 · 회사 개요'"""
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
            [[('㈜세아그린텍 공사지명원', 8, True, MUTED),
              ('   TEL 031)443-2230 · FAX 031)443-2246', 8, False, MUTED)]])
    textbox(slide, Emu(PAGE_W - MARGIN - 1200000), Emu(FTR_Y + 70000),
            Emu(1200000), Emu(240000),
            [[(f'{page_no:02d}', 9, True, NAVY), (' / 44', 8, False, MUTED)]],
            align=PP_ALIGN.RIGHT)


def section_title(slide, ko, en):
    textbox(slide, MARGIN, Emu(1150000), CONTENT_W, Emu(560000),
            [[(ko, 24, True, NAVY)]])
    textbox(slide, MARGIN, Emu(1660000), CONTENT_W, Emu(280000),
            [[(en, 10, True, GREEN, False, 100)]])


# ================================================================== 01 표지
def cover():
    s, n = slide_new()
    # 상단 얇은 그린 룰 + 회사 표기
    rect(s, MARGIN, Emu(600000), CONTENT_W, Emu(40000), fill=GREEN)
    textbox(s, MARGIN, Emu(760000), CONTENT_W, Emu(300000),
            [[('SEAH GREENTECH CO., LTD.', 12, True, GREEN, False, 200)]])
    textbox(s, MARGIN, Emu(1060000), CONTENT_W, Emu(300000),
            [[('주식회사 세아그린텍', 13, True, NAVY)]])
    # 타이틀
    textbox(s, MARGIN, Emu(2350000), CONTENT_W, Emu(1300000),
            [[('공 사 지 명 원', 54, True, NAVY)]])
    textbox(s, MARGIN, Emu(3560000), CONTENT_W, Emu(300000),
            [[('CONSTRUCTION PRE-QUALIFICATION STATEMENT', 11, True, MUTED,
               False, 150)]])
    rect(s, MARGIN, Emu(3980000), Emu(1150000), Emu(50000), fill=GREEN)
    textbox(s, MARGIN, Emu(4180000), CONTENT_W, Emu(300000),
            [[('세상을 아름답고 푸르게 만드는 사람들이 모인 회사', 12, False, INK)]])
    # 키워드 칩
    chips = ['ENVIRONMENT', 'FRP PRODUCTION', 'CONSTRUCTION']
    cx = MARGIN
    for c in chips:
        w = Emu(420000 + 130000 * len(c))
        sh = rect(s, cx, Emu(4750000), w, Emu(360000), fill=None,
                  line_color=GREEN, line_w=1.0)
        shape_text(sh, [[(c, 9, True, GREEN_DK, False, 60)]])
        cx = Emu(cx + w + 160000)
    # 연락처 카드
    card_y = 6050000
    rect(s, MARGIN, Emu(card_y), CONTENT_W, Emu(2350000), fill=BG,
         line_color=LINE, line_w=0.75)
    rect(s, MARGIN, Emu(card_y), Emu(90000), Emu(2350000), fill=NAVY)
    info = [
        ('본사 및 공장', '경기도 화성시 마도면 마도로 312',
         'TEL 031)356-3644  ·  FAX 031)356-4461'),
        ('기술연구소', '경기도 안양시 동안구 시민대로 361, 에이스평촌타워 715호',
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
    # 하단 네이비 밴드
    rect(s, 0, Emu(9330000), PAGE_W, Emu(958588), fill=NAVY)
    rect(s, 0, Emu(9330000), PAGE_W, Emu(60000), fill=GREEN)
    textbox(s, MARGIN, Emu(9560000), Emu(4600000), Emu(400000),
            [[('㈜세아그린텍 ', 15, True, WHITE), ('SEAH GREENTECH', 10, True,
               RGBColor(0x9FD, 0xC0 if False else 0xC0, 0xA8) if False else
               RGBColor(0x9F, 0xC9, 0xAF))]],
            anchor=MSO_ANCHOR.MIDDLE)
    textbox(s, Emu(PAGE_W - MARGIN - 2000000), Emu(9560000), Emu(2000000),
            Emu(400000), [[('2026. 05', 13, True, WHITE)]],
            align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)


# ================================================================== 02 목차
TOC = [
    ('01', '회사 개요'), ('02', '회사 연혁'), ('03', '회사 조직도'),
    ('04', '사업 분야'), ('05', '기술인력 보유현황'), ('06', '제품 생산 능력'),
    ('07', '공장등록증명서'), ('08', '사업자등록증 및 신용평가서'),
    ('09', '인증서 및 제면허증'), ('10', '본사 및 공장 약도'), ('11', '시공 실적'),
]


def toc():
    s, n = slide_new()
    header(s, '공사지명원', n)
    section_title(s, '목차', 'CONTENTS')
    y = 2350000
    for no, title in TOC:
        chip = rect(s, MARGIN, Emu(y), Emu(560000), Emu(430000), fill=NAVY)
        shape_text(chip, [[(no, 13, True, WHITE)]])
        textbox(s, Emu(MARGIN + 800000), Emu(y), Emu(4800000), Emu(430000),
                [[(title, 14, True, INK)]], anchor=MSO_ANCHOR.MIDDLE)
        rect(s, Emu(MARGIN + 800000), Emu(y + 430000 + 90000), Emu(CONTENT_W - 800000),
             Emu(9525), fill=LINE)
        y += 620000


# ============================================================ 03 제출문(지명원)
def letter():
    s, n = slide_new()
    header(s, '공사지명원', n)
    section_title(s, '협력업체 지명원', 'LETTER OF SUBMISSION')
    rect(s, MARGIN, Emu(2450000), Emu(700000), Emu(50000), fill=GREEN)
    textbox(s, MARGIN, Emu(2900000), CONTENT_W, Emu(2600000),
            [[('금번 귀사의 공사 협력업체로 지명을 받고자', 15, False, INK)],
             [('관계서류를 첨부하여 지명원을 제출하오니', 15, False, INK)],
             [('검토하시어 심사하여 주시기 바랍니다.', 15, False, INK)]],
            line_spacing=2.0)
    textbox(s, MARGIN, Emu(6350000), CONTENT_W, Emu(350000),
            [[('2026년  5월', 13, True, MUTED)]], align=PP_ALIGN.CENTER)
    textbox(s, MARGIN, Emu(7200000), CONTENT_W, Emu(900000),
            [[('주식회사 세아그린텍', 20, True, NAVY)],
             [('대표이사  윤수현 · 임철암', 14, True, INK)]],
            align=PP_ALIGN.CENTER, line_spacing=1.6)


# ================================================================ 04 회사개요
def overview():
    s, n = slide_new()
    header(s, '01 · 회사 개요', n)
    section_title(s, '회사 개요', 'COMPANY OVERVIEW')
    rows = [
        ('회 사 명', '주식회사 세아그린텍', '사업자등록번호', '137-81-41277'),
        ('대표이사', '윤수현 · 임철암', '설립일자', '2001년 12월 12일'),
        ('업    태', '제조 · 건설 · 도소매', '자 본 금', '₩300,000,000'),
    ]
    x, y = MARGIN, 2000000
    t = add_table(s, x, Emu(y), CONTENT_W, len(rows), 4,
                  col_ratios=[1.15, 2.2, 1.15, 1.85], row_h=400000)
    for r, (a, b, c, d) in enumerate(rows):
        cell_set(t.cell(r, 0), [(a, 10, True, NAVY)], fill=BG)
        cell_set(t.cell(r, 1), [(b, 10, False, INK)], align=PP_ALIGN.LEFT)
        cell_set(t.cell(r, 2), [(c, 10, True, NAVY)], fill=BG)
        cell_set(t.cell(r, 3), [(d, 10, False, INK)], align=PP_ALIGN.LEFT)
        for cidx in range(4):
            cell_borders(t.cell(r, cidx))
    y += 400000 * len(rows) + 200000

    rows2 = [
        ('업    종', '강화플라스틱(FRP) · 환경오염방지시설 · 전문건설업(기계설비) · 전문소방시설공사업'),
        ('본사·공장', '경기도 화성시 마도면 마도로 312  |  TEL 031)356-3644 · FAX 031)356-4461'),
        ('기술연구소', '경기도 안양시 동안구 시민대로 361, 에이스평촌타워 715호  |  TEL 031)443-2230 · FAX 031)443-2246'),
        ('연락창구', '사업본부  정주원 부장'),
    ]
    t2 = add_table(s, x, Emu(y), CONTENT_W, len(rows2), 2,
                   col_ratios=[1.15, 5.2], row_h=400000)
    for r, (a, b) in enumerate(rows2):
        cell_set(t2.cell(r, 0), [(a, 10, True, NAVY)], fill=BG)
        cell_set(t2.cell(r, 1), [(b, 9.5, False, INK)], align=PP_ALIGN.LEFT)
        cell_borders(t2.cell(r, 0))
        cell_borders(t2.cell(r, 1))
    y += 400000 * len(rows2) + 240000

    textbox(s, x, Emu(y), CONTENT_W, Emu(300000),
            [[('보유 면허', 13, True, NAVY)]])
    y += 400000
    lic = [
        ('면허 종류', '면허 번호', '발행처'),
        ('전문건설업 (기계설비공사업)', '인천서구 2002-12-02호', '인천광역시 서구청장'),
        ('대기 환경전문공사업', '제39호', '경인지방환경청장'),
    ]
    t3 = add_table(s, x, Emu(y), CONTENT_W, len(lic), 3,
                   col_ratios=[2.4, 1.9, 1.9], row_h=360000)
    for r, row in enumerate(lic):
        for c, v in enumerate(row):
            if r == 0:
                cell_set(t3.cell(r, c), [(v, 10, True, WHITE)], fill=NAVY)
            else:
                cell_set(t3.cell(r, c), [(v, 10, False, INK)])
            cell_borders(t3.cell(r, c))
    y += 360000 * len(lic) + 240000

    textbox(s, x, Emu(y), CONTENT_W, Emu(300000),
            [[('주요 거래처', 13, True, NAVY)]])
    y += 400000
    clients = [
        ('반도체', 'SK hynix · 삼성전자 · LG DISPLAY㈜ · 매그나칩반도체(유) · 동부하이텍 · ㈜두산전자사업 · ㈜대우일렉트로닉스'),
        ('건    설', '현대건설㈜ · GS건설㈜ · 삼성물산 · 현대엔지니어링 · SK건설 · ㈜서브원 · 대우건설 · ㈜대우엔지니어링'),
        ('제    철', '동부제강 · 포스코제철 · 인천제철 · 현대제철'),
        ('기    타', '㈜휴먼텍코리아 · LG화학 · KPM TECH · ㈜포커스전자 · ㈜심텍 · TOP KOREA · POINTEC · 한양ENG㈜ · 삼원이엔비 · ㈜정봉 · 금양엔지니어링 · HNC엔지니어링 · 아크로스코리아 · CJ제일제당'),
    ]
    t4 = add_table(s, x, Emu(y), CONTENT_W, len(clients), 2,
                   col_ratios=[1.15, 5.2], row_h=470000)
    for r, (a, b) in enumerate(clients):
        cell_set(t4.cell(r, 0), [(a, 10, True, GREEN_DK)], fill=BG_GREEN)
        cell_set(t4.cell(r, 1), [(b, 9, False, INK)], align=PP_ALIGN.LEFT,
                 line_spacing=1.15)
        cell_borders(t4.cell(r, 0))
        cell_borders(t4.cell(r, 1))


# ================================================================ 05 회사연혁
H1 = [
    ('2001. 12. 12', '인천광역시 서구 대곡동 660-1 소재지에 주식회사 세아그린텍 설립'),
    ('2001. 12. 15', '반도체 EXHAUST SYSTEM 전문설계 및 연구실 설치'),
    ('2001. 12. 20', 'FILAMENT WINDING MACHINE 설치'),
    ('2002. 05. 22', '전문건설업(기계설비공사업) 면허 취득'),
    ('2002. 10. 09', '대기오염 방지시설업 면허 취득'),
    ('2003. 05. 30', '경기 김포 양촌면 학운리 16-3 소재지로 공장 이전'),
    ('2004. 02. 20', '경기도 안양시 만안구 안양7동 199-32 동영벤쳐스텔 603호 반도체 EXHAUST SYSTEM 연구소 및 전문 설계실 설치'),
    ('2005. 01', '납입자본금 증자 (₩250,000,000 → ₩300,000,000)'),
    ('2005. 04. 06', '댐퍼의 가스유량조절장치 실용신안 등록 (제0381847호)'),
    ('2005. 05. 20', '중소기업은행 선정 우량기업 지정'),
    ('2006. 04. 07', '경기도 화성시 마도면 쌍송리 674-2번지 마도산업단지 7블록 3롯트 공장 확장 이전'),
    ('2006. 04. 27', '가스유량조절장치 실용신안 등록 (제20-0415566호)'),
    ('2006. 09. 15', "'임펠러 밸런싱 유지에 적합한 캡을 가진 팬' 실용신안 등록 (제20-0427219호)"),
    ('2006. 10. 23', '㈜세아그린텍 기업부설연구소 설립'),
    ('2007. 02. 09', 'FRP 및 스틸을 사용한 임펠러 안전커버 및 그의 제조방법 특허 (제10-0683474호)'),
    ('2007. 06. 26', 'ISO 9001:2008 인증 획득 (인증번호 DQ-100728)'),
    ('2007. 06. 30', '중소기업은행 선정 유망중소기업 지정 (2007. 06 ~ 2012. 06)'),
    ('2007. 09. 20', '기술혁신형 중소기업(INNO-BIZ) 선정 (경기지방중소기업청)'),
    ('2007. 10. 02', '벤처기업 등록 (기술보증기금 제200901087716호)'),
    ('2008. 06. 10', '멀티 스크러버 실용신안 등록 (제20-0440502호)'),
]
H2 = [
    ('2011. 06. 10', '마그네트론 냉각장치 특허 (제10-1042329호)'),
    ('2011. 08. 16', '강화플라스틱 연결용 무취 접착제 특허 (제10-1058424호)'),
    ('2012. 06. 08', '경기도 안양시 동안구 관양동 883 에이스평촌타워 715호로 연구소 이전'),
    ('2012. 12. 05', '폐가스 처리장치 특허 (제10-0112094호)'),
    ('2013. 04. 22', '선박용 배기가스 탈황을 위한 멀티 스크러버 장치 방법 특허 (제10-1431077 / 1431081호)'),
    ('2013. 08. 26', '블랙카본 및 황산화물 제거를 위한 고효율 스크러버 장치 특허 (제10-1446042호)'),
    ('2013. 09. 03', '부식 방지 덕트 특허 (제10-1307327호)'),
    ('2013. 12. 12', '미세액적 분사장치를 이용한 폐가스 처리 장치 특허 (제10-1527175호)'),
    ('2015. 11. 17', '폐가스 처리장치 특허 (제10-1571093호)'),
    ('2016. 02. 04', '자가 세정 폐가스 처리 장치 특허 (제10-0013920호)'),
    ('2016. 12. 12', '박만우 대표이사 퇴임'),
    ('2016. 12. 30', '임철암 대표이사 취임'),
    ('2022. 05. 24', 'FM 4922 / FM 4910 인증 획득'),
]


def history(entries, part, rng, page_note):
    s, n = slide_new()
    header(s, '02 · 회사 연혁', n)
    section_title(s, f'회사 연혁 ({part})', 'COMPANY HISTORY · ' + rng)
    y = 2150000
    row_h = 350000 if len(entries) > 15 else 420000
    # 타임라인 세로선
    lx = MARGIN + 1530000
    rect(s, Emu(lx), Emu(y + 60000), Emu(20000),
         Emu(row_h * len(entries) - 120000), fill=LINE)
    for d, txt in entries:
        textbox(s, MARGIN, Emu(y), Emu(1400000), Emu(row_h),
                [[(d, 9.5, True, NAVY)]], align=PP_ALIGN.RIGHT,
                anchor=MSO_ANCHOR.MIDDLE)
        rect(s, Emu(lx - 50000), Emu(y + row_h // 2 - 60000), Emu(120000),
             Emu(120000), fill=GREEN, shape=MSO_SHAPE.OVAL)
        textbox(s, Emu(lx + 260000), Emu(y), Emu(PAGE_W - MARGIN - lx - 260000),
                Emu(row_h), [[(txt, 9.5, False, INK)]],
                anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)
        y += row_h
    textbox(s, MARGIN, Emu(y + 150000), CONTENT_W, Emu(260000),
            [[(page_note, 9, False, MUTED)]], align=PP_ALIGN.RIGHT)


# ================================================================ 06 조직도
def orgchart():
    s, n = slide_new()
    header(s, '03 · 회사 조직도', n)
    section_title(s, '회사 조직도', 'ORGANIZATION CHART')
    cx = PAGE_W // 2
    # CEO
    ceo = rect(s, Emu(cx - 900000), Emu(2300000), Emu(1800000), Emu(520000),
               fill=NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    shape_text(ceo, [[('CEO', 16, True, WHITE)]])
    # 연결선
    rect(s, Emu(cx - 10000), Emu(2820000), Emu(20000), Emu(430000), fill=LINE)
    bx1, bx2 = cx - 2450000, cx + 650000     # 본부 박스 x (폭 1800000)
    rect(s, Emu(bx1 + 900000), Emu(3250000), Emu(bx2 - bx1), Emu(20000), fill=LINE)
    for bx, name in ((bx1, '사업본부'), (bx2, '생산본부')):
        rect(s, Emu(bx + 890000), Emu(3250000), Emu(20000), Emu(300000), fill=LINE)
        b = rect(s, Emu(bx), Emu(3550000), Emu(1800000), Emu(480000),
                 fill=GREEN, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        shape_text(b, [[(name, 13, True, WHITE)]])
    depts1 = ['기술영업부', '공사관리부', '기술설계부', '기술연구소', '사업지원부']
    depts2 = ['생산부', '품질관리부', '관리부', '구매부']
    for bx, depts in ((bx1, depts1), (bx2, depts2)):
        spine_x = bx + 250000
        y = 4330000
        rect(s, Emu(spine_x), Emu(4030000), Emu(20000),
             Emu((len(depts) - 1) * 640000 + 300000 + 320000), fill=LINE)
        for d in depts:
            rect(s, Emu(spine_x), Emu(y + 300000), Emu(350000), Emu(20000),
                 fill=LINE)
            c = rect(s, Emu(spine_x + 350000), Emu(y), Emu(1800000),
                     Emu(600000) - Emu(0), fill=WHITE, line_color=LINE,
                     line_w=1.0)
            c.height = Emu(520000)
            shape_text(c, [[(d, 11.5, True, INK)]])
            y += 640000
    # 하단 요약 배지
    note_y = 8000000
    box = rect(s, MARGIN, Emu(note_y), CONTENT_W, Emu(900000), fill=BG,
               line_color=LINE, line_w=0.75)
    shape_text(box, [
        [('현장 조직', 11, True, NAVY), ('  ·  공사 수행 시 현장소장 중심의 '
          '공사관리·품질관리·안전관리 조직을 편성하여 운영합니다.', 10, False, INK)]])


# ================================================================ 07 사업분야
BIZ = [
    ('ENVIRONMENT ENG', '환경설비 · C/R EXHAUST SYSTEM',
     ["SCR' SYSTEM", 'WET SCRUBBER SYSTEM', 'DRY SCRUBBER SYSTEM',
      'ACTIVATED CARBON TOWER', 'FILTER SYSTEM'], NAVY),
    ('INDUSTRIAL FRP', '산업용 FRP 제작',
     ['FRP CHEMICAL TANK', 'FRP PIPE & FITTINGS', 'FRP LINING',
      '기타 주문 제작'], GREEN_DK),
    ('CONSTRUCTION', '건설 부문',
     ['건축설비공사', '기계설비공사'], NAVY),
    ('ELECTRIC & INSTRUMENT', '전기 · 계장 부문',
     ['ELECTRIC CONTROL PANEL', 'INSTRUMENT PARTS', 'AUTO CONTROL SYSTEM',
      'MONITORING SYSTEM'], GREEN_DK),
]


def business():
    s, n = slide_new()
    header(s, '04 · 사업 분야', n)
    section_title(s, '사업 분야', 'BUSINESS AREAS')
    gap = 250000
    cw = (CONTENT_W - gap) // 2
    ch = 2850000
    for i, (en, ko, items, color) in enumerate(BIZ):
        x = MARGIN + (i % 2) * (cw + gap)
        y = 2200000 + (i // 2) * (ch + gap)
        rect(s, Emu(x), Emu(y), Emu(cw), Emu(ch), fill=WHITE,
             line_color=LINE, line_w=1.0)
        rect(s, Emu(x), Emu(y), Emu(cw), Emu(90000), fill=color)
        textbox(s, Emu(x + 250000), Emu(y + 280000), Emu(cw - 500000),
                Emu(320000), [[(en, 13, True, color)]])
        textbox(s, Emu(x + 250000), Emu(y + 620000), Emu(cw - 500000),
                Emu(280000), [[(ko, 10.5, True, MUTED)]])
        rect(s, Emu(x + 250000), Emu(y + 980000), Emu(cw - 500000), Emu(12000),
             fill=LINE)
        lines = [[('▪  ', 9.5, False, color), (it, 10.5, False, INK)]
                 for it in items]
        textbox(s, Emu(x + 250000), Emu(y + 1130000), Emu(cw - 500000),
                Emu(ch - 1350000), lines, line_spacing=1.5)
    # 하단 통합 문구
    yb = 2200000 + 2 * ch + gap + 150000
    box = rect(s, MARGIN, Emu(yb), CONTENT_W, Emu(1250000), fill=BG_GREEN,
               line_color=None)
    shape_text(box, [
        [('ENGINEERING  →  PRODUCTION  →  CONSTRUCTION', 12, True, GREEN_DK)],
        [('설계 · 제작 · 시공을 일괄 수행하는 환경설비 전문기업', 10.5, False, INK)]],
        line_spacing=1.5)


# ============================================================ 08 기술인력
STAFF = [
    ('대  표', '윤수현', '건설기계산업기사', '83306190525G'),
    ('대  표', '임철암', '가스기사', '01201050410M'),
    ('상  무', '정주원', '가스기사', '0220305134A'),
    ('부  장', '최정순', '대기환경기사', '072010418370'),
    ('부  장', '최정순', '수질환경기사', '03203040158E'),
    ('차  장', '이건태', '건축설비산업기사', '95201020595R'),
    ('과  장', '남지영', '대기환경기사', '20204100556I'),
    ('과  장', '남지영', '수질환경기사', '09201101700M'),
    ('과  장', '유경우', '대기환경기사', '24201102945Q'),
    ('과  장', '유경우', '산업안전기사', '25201101365X'),
    ('사  원', '김영진', '화공기사', '2402020275X'),
    ('사  원', '김영진', '산업안전기사', '24203011788E'),
]


def staff():
    s, n = slide_new()
    header(s, '05 · 기술인력 보유현황', n)
    section_title(s, '기술인력 보유현황', 'TECHNICAL PERSONNEL')
    # 요약 타일
    tiles = [('특급 기술자', '1', '명'), ('기  사', '10', '명'),
             ('산업기사 · 기능사', '2', '명')]
    gap = 250000
    tw = (CONTENT_W - 2 * gap) // 3
    for i, (t, v, u) in enumerate(tiles):
        x = MARGIN + i * (tw + gap)
        box = rect(s, Emu(x), Emu(2100000), Emu(tw), Emu(1100000), fill=BG,
                   line_color=LINE, line_w=0.75)
        rect(s, Emu(x), Emu(2100000), Emu(tw), Emu(70000), fill=GREEN)
        shape_text(box, [[(t, 10, True, MUTED)],
                         [(v, 22, True, NAVY), (' ' + u, 10, False, MUTED)]],
                   line_spacing=1.2)
    # 상세 표
    y = 3550000
    t = add_table(s, MARGIN, Emu(y), CONTENT_W, len(STAFF) + 1, 4,
                  col_ratios=[1.0, 1.0, 2.2, 2.0], row_h=400000)
    hdr = ('직위', '성명', '기술자격증', '등록번호')
    for c, v in enumerate(hdr):
        cell_set(t.cell(0, c), [(v, 10.5, True, WHITE)], fill=NAVY)
        cell_borders(t.cell(0, c), color='142D4B')
    for r, row in enumerate(STAFF, start=1):
        fill = ROW_ALT if r % 2 == 0 else WHITE
        for c, v in enumerate(row):
            cell_set(t.cell(r, c), [(v, 10, c == 1, INK)], fill=fill)
            cell_borders(t.cell(r, c))


# ============================================================ 09 생산능력
CAP = [
    ('SCRUBBER', '50 ~ 2,000 ㎥/min', 'SET', '10', '120', '100억원', '4 ~ 5개월'),
    ('FRP FAN', '50 ~ 2,000 ㎥/min', 'SET', '20', '240', '50억원', '4 ~ 5개월'),
    ('흡착탑', '20 ~ 2,000 ㎥/min', 'SET', '10', '120', '80억원', '4 ~ 5개월'),
    ('PIPE & DUCT', '20 ~ 4,000 A', 'M', '4,000', '48,000', '100억원', '4 ~ 5개월'),
    ('FITTINGS', '20 ~ 4,000 A', 'EA', '1,000', '12,000', '30억원', '6 ~ 7개월'),
    ('TANK', '1 ~ 600 TON', 'SET', '-', '-', '50억원', '6 ~ 8개월'),
]


def capacity():
    s, n = slide_new()
    header(s, '06 · 제품 생산 능력', n)
    section_title(s, '제품별 생산 능력', 'PRODUCTION CAPACITY')
    y = 2250000
    t = add_table(s, MARGIN, Emu(y), CONTENT_W, len(CAP) + 2, 7,
                  col_ratios=[1.5, 1.6, 0.7, 0.85, 0.95, 1.05, 1.05],
                  row_h=430000)
    # 2단 헤더
    t.cell(0, 3).merge(t.cell(0, 4))
    for c, v in ((0, '품명'), (1, '규격'), (2, '단위'), (3, '생산량'),
                 (5, 'CAPACITY(년간수주)'), (6, '납기(여름/겨울)')):
        cell_set(t.cell(0, c), [(v, 9.5, True, WHITE)], fill=NAVY)
    for c in (0, 1, 2, 5, 6):
        t.cell(0, c).merge(t.cell(1, c))
    cell_set(t.cell(1, 3), [('월간', 9.5, True, WHITE)], fill=NAVY_LT)
    cell_set(t.cell(1, 4), [('년간', 9.5, True, WHITE)], fill=NAVY_LT)
    for c in range(7):
        cell_borders(t.cell(0, c), color='142D4B')
        cell_borders(t.cell(1, c), color='142D4B')
    for r, row in enumerate(CAP, start=2):
        fill = ROW_ALT if r % 2 == 1 else WHITE
        for c, v in enumerate(row):
            cell_set(t.cell(r, c), [(v, 9.5, c == 0, INK)], fill=fill)
            cell_borders(t.cell(r, c))
    textbox(s, MARGIN, Emu(y + 430000 * (len(CAP) + 2) + 250000), CONTENT_W,
            Emu(300000),
            [[('※ 생산량은 표준 사양 기준 월간/년간 생산 가능 수량입니다.', 9,
               False, MUTED)]])


# ============================================================ 간지 (Divider)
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


# ============================================================ 스캔 문서 페이지
def scan_page(img_path, eyebrow, caption, sub=None):
    s, n = slide_new()
    header(s, eyebrow, n)
    # 캡션 바
    bar = rect(s, MARGIN, Emu(1100000), CONTENT_W, Emu(480000), fill=BG)
    rect(s, MARGIN, Emu(1100000), Emu(90000), Emu(480000), fill=GREEN)
    runs = [(' ' + caption, 12, True, NAVY)]
    if sub:
        runs.append(('   ·   ' + sub, 10, False, MUTED))
    shape_text(bar, [runs], align=PP_ALIGN.LEFT)
    bar.text_frame.margin_left = Emu(250000)
    # 이미지 배치
    top = 1780000
    bottom = FTR_Y - 200000
    max_w, max_h = CONTENT_W, bottom - top
    with Image.open(img_path) as im:
        iw, ih = im.size
    scale = min(max_w / iw, max_h / ih)
    w, h = int(iw * scale), int(ih * scale)
    x = MARGIN + (CONTENT_W - w) // 2
    y = top + (max_h - h) // 2
    pic = s.shapes.add_picture(img_path, Emu(x), Emu(y), Emu(w), Emu(h))
    pic.line.color.rgb = LINE
    pic.line.width = Pt(1.0)


# ============================================================ 약도 페이지
def map_page(eyebrow, caption, addr, tel, img):
    s, n = slide_new()
    header(s, eyebrow, n)
    section_title(s, caption, 'LOCATION MAP')
    box = rect(s, MARGIN, Emu(2150000), CONTENT_W, Emu(1000000), fill=BG,
               line_color=LINE, line_w=0.75)
    rect(s, MARGIN, Emu(2150000), Emu(90000), Emu(1000000), fill=NAVY)
    textbox(s, Emu(MARGIN + 320000), Emu(2330000), Emu(1200000), Emu(300000),
            [[('주  소', 10.5, True, GREEN_DK)]])
    textbox(s, Emu(MARGIN + 1500000), Emu(2330000), Emu(4700000), Emu(300000),
            [[(addr, 11, True, INK)]])
    textbox(s, Emu(MARGIN + 320000), Emu(2740000), Emu(1200000), Emu(300000),
            [[('연락처', 10.5, True, GREEN_DK)]])
    textbox(s, Emu(MARGIN + 1500000), Emu(2740000), Emu(4700000), Emu(300000),
            [[(tel, 11, False, INK)]])
    # 지도
    top = 3500000
    bottom = FTR_Y - 250000
    with Image.open(img) as im:
        iw, ih = im.size
    scale = min(CONTENT_W / iw, (bottom - top) / ih)
    w, h = int(iw * scale), int(ih * scale)
    pic = s.shapes.add_picture(img, Emu(MARGIN + (CONTENT_W - w) // 2),
                               Emu(top), Emu(w), Emu(h))
    pic.line.color.rgb = LINE
    pic.line.width = Pt(1.0)


# ============================================================ 시공 실적
REC = [
    ('P3 PH2 PJT FAN 납품공사', '1800CMM', '삼성전자', '22.05', '평택'),
    ('P3 PH2 PJT SCRUBBER 납품공사', '1800CMM', '삼성전자', '22.05', '평택'),
    ('P3 PH4 PJT SCRUBBER 납품공사', '1800CMM', '삼성전자', '22.07', '평택'),
    ('M15 PH2 MAIN SCRUBBER SYSTEM', '1500CMM 外', 'SK hynix', '22.08', '청주'),
    ('M11 ACID SUB-DUCT 증설공사', '450A 外', 'SK hynix', '22.09', '청주'),
    ('M15 PH2 FRP DUCT 납품공사', '-', 'SK hynix', '22.10', '청주'),
    ('C3 PJT FAN 납품공사', '1600CMM', '삼성전자', '22.10', '천안'),
    ('P3 PH4 PJT FAN 납품공사', '1800CMM', '삼성전자', '23.04', '평택'),
    ('P4 PH1 PJT SCRUBBER 납품공사', '1800CMM', '삼성전자', '23.10', '평택'),
    ('키파운드리 긴급배기 중화 처리설비 설치공사', '500CMM', '키파운드리', '23.10', '청주'),
    ('P4 PH2 PJT FAN 납품공사', '1800CMM', '삼성전자', '23.12', '평택'),
    ('NRD-K PJT SCR 납품공사', '1800CMM', '삼성전자', '24.01', '기흥'),
]
REC_FM = [
    ('M14 STS COATING DUCT 교체공사 (FM DUCT)', '400A', 'SK hynix', '23.10', '이천'),
    ('M16 EUV 구간 마감공사 (FM DUCT)', '350A 外', 'SK hynix', '23.12', '이천'),
]


def records():
    s, n = slide_new()
    header(s, '11 · 시공 실적', n)
    section_title(s, '시공 실적', 'PROJECT REFERENCES · 2022 ~ 2024')
    y = 2250000
    total_rows = 1 + len(REC) + 1 + len(REC_FM)
    t = add_table(s, MARGIN, Emu(y), CONTENT_W, total_rows, 5,
                  col_ratios=[3.1, 1.05, 0.95, 0.8, 0.7], row_h=400000)
    hdr = ('품명 및 공사명', '규격', '납품처', '납품년월', '현장')
    for c, v in enumerate(hdr):
        cell_set(t.cell(0, c), [(v, 10, True, WHITE)], fill=NAVY)
        cell_borders(t.cell(0, c), color='142D4B')
    r = 1
    for row in REC:
        fill = ROW_ALT if r % 2 == 0 else WHITE
        for c, v in enumerate(row):
            cell_set(t.cell(r, c), [(v, 9.5, False, INK)],
                     fill=fill, align=PP_ALIGN.LEFT if c == 0 else PP_ALIGN.CENTER)
            cell_borders(t.cell(r, c))
        r += 1
    # FM 소제목 행
    t.cell(r, 0).merge(t.cell(r, 4))
    cell_set(t.cell(r, 0), [('SATD21 (FM FRP DUCT) 납품 공사 실적', 10, True,
                             GREEN_DK)], fill=BG_GREEN)
    cell_borders(t.cell(r, 0))
    r += 1
    for row in REC_FM:
        for c, v in enumerate(row):
            cell_set(t.cell(r, c), [(v, 9.5, False, INK)], fill=WHITE,
                     align=PP_ALIGN.LEFT if c == 0 else PP_ALIGN.CENTER)
            cell_borders(t.cell(r, c))
        r += 1


# ================================================================== 조립
cover()                                                            # p1
toc()                                                              # p2
letter()                                                           # p3
overview()                                                         # p4
history(H1, '1 / 2', '2001 – 2008', '(다음 페이지에 계속)')          # p5
history(H2, '2 / 2', '2011 – 2022', '')                            # p6
orgchart()                                                         # p7
business()                                                         # p8
staff()                                                            # p9
capacity()                                                         # p10

divider('07', '공장등록증명서', 'FACTORY REGISTRATION CERTIFICATE',
        ['공장등록증명(신청)서 — 한국산업단지공단'])                    # p11
scan_page(f'{SCANS}/p12.jpg', '07 · 공장등록증명서', '공장등록증명서',
          '한국산업단지공단')                                        # p12

divider('08', '사업자등록증 및 신용평가서',
        'BUSINESS REGISTRATION & CREDIT RATING',
        ['사업자등록증 (법인사업자)', '기업신용평가 요약',
         '지방세 납세증명서', '국세 납세증명서'])                      # p13
scan_page(f'{SCANS}/p14.jpg', '08 · 사업자등록증 및 신용평가서',
          '사업자등록증', '법인사업자 · 137-81-41277')                # p14
scan_page(f'{SCANS}/p15.jpg', '08 · 사업자등록증 및 신용평가서',
          '기업신용평가 요약', '기업신용등급 BBB0')                   # p15
scan_page(f'{SCANS}/p16.jpg', '08 · 사업자등록증 및 신용평가서',
          '지방세 납세증명서')                                       # p16
scan_page(f'{SCANS}/p17.jpg', '08 · 사업자등록증 및 신용평가서',
          '국세 납세증명서')                                         # p17

divider('09', '인증서 및 제면허증', 'CERTIFICATES & LICENSES',
        ['환경전문공사업 등록증 · 전문건설업 등록증',
         '기업부설연구소 인정서',
         '실용신안등록증 4건 · 특허증 8건',
         'FM Approvals 인증서 (FM 4922)',
         'ISO 9001 · ISO 14001 · ISO 45001 인증서',
         '벤처기업확인서 · 기술혁신형 중소기업(Inno-Biz) 확인서'])       # p18
CERTS = [
    ('p19.jpg', '환경전문공사업 등록증', '대기 분야 · 제39호'),
    ('p20.jpg', '전문건설업 등록증', '기계설비공사업'),
    ('p21.jpg', '기업부설연구소 인정서', '한국산업기술진흥협회'),
    ('p22.jpg', '실용신안등록증 제0381847호', '댐퍼의 가스유량조절장치'),
    ('p23.jpg', '실용신안등록증 제20-0415566호', '가스유량조절 장치'),
    ('p24.jpg', '실용신안등록증 제20-0427219호', '임펠러 밸런싱 유지용 캡을 가진 팬'),
    ('p25.jpg', '실용신안등록증 제20-0440502호', '멀티 스크러버'),
    ('p26.jpg', '특허증 제10-0683474호', 'FRP·스틸 임펠러 안전커버 및 제조방법'),
    ('p27.jpg', '특허증 제10-1042329호', '마그네트론 냉각장치'),
    ('p28.jpg', '특허증 제10-1058424호', '강화플라스틱 연결용 무취 접착제'),
    ('p29.jpg', '특허증 제10-1145294호', '마이크로파 유도 플라즈마를 이용한 반도체 폐가스 처리 시스템'),
    ('p30.jpg', '특허증 제10-1210931호', '폐가스 처리 장치'),
    ('p31.jpg', '특허증 제10-1307327호', '부식 방지 덕트'),
    ('p32.jpg', '특허증 제10-1571093호', '폐가스 처리 장치'),
    ('p33.jpg', '특허증 제10-1527175호', '미세액적 분사장치를 이용한 폐가스 처리 장치'),
    ('p34.jpg', 'FM Approvals 인증서', 'SATD21 Duct System · FM 4922'),
    ('p35.jpg', '환경경영시스템 인증서', 'ISO 14001:2015'),
    ('p36.jpg', '안전보건경영시스템 인증서', 'ISO 45001:2018'),
    ('p37.jpg', '품질경영시스템 인증서', 'ISO 9001:2015'),
    ('p38.jpg', '벤처기업확인서', '혁신성장유형'),
    ('p39.jpg', '기술혁신형 중소기업(Inno-Biz) 확인서', '중소벤처기업부'),
]
for fn, cap, sub in CERTS:                                         # p19-39
    scan_page(f'{SCANS}/{fn}', '09 · 인증서 및 제면허증', cap, sub)

divider('10', '본사 및 공장 약도', 'LOCATION MAP',
        ['본사 및 공장 — 경기도 화성시',
         '기술연구소 — 경기도 안양시'])                               # p40
map_page('10 · 본사 및 공장 약도', '본사 및 공장',
         '경기도 화성시 마도면 마도로 312',
         'TEL 031)356-3644  ·  FAX 031)356-4461',
         f'{SCANS}/p41_map.jpg')                                   # p41
map_page('10 · 본사 및 공장 약도', '기술연구소',
         '경기도 안양시 동안구 관양동 883번지 에이스평촌타워 715호',
         'TEL 031)443-2230  ·  FAX 031)443-2246',
         f'{SCANS}/p42_map.jpg')                                   # p42

divider('11', '시공 실적', 'PROJECT REFERENCES',
        ['2022 ~ 2024년 주요 납품 · 시공 실적',
         'SATD21 (FM FRP DUCT) 납품 공사 실적'])                     # p43
records()                                                          # p44

prs.save(OUT)
print('saved', OUT, 'pages:', PAGE_NO)
