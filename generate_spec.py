# -*- coding: utf-8 -*-
"""
세정탑(SCRUBBER) 장비사양서 자동 생성 스크립트
- 실제 작성된 장비사양서(Y1 Ph2, 2026.06.30)의 계산 체계를 정리하여
  Excel 수식이 걸려있는 정식 사양서로 재구성.
- 노란색 셀(입력값)을 수정하면 하늘색/초록색 셀이 자동 재계산됩니다.

시트 구성
  1. 동력리스트   : 장비별 FAN/PUMP 동력 일람표 (행 단위 수식)
  2. 장비계산서   : 단위 장비 설계 계산서 (ACID 1600CMM 예시)
  3. 수식설명     : 적용 수식 정리 + 표준 모터 용량표 (모터 선정 수식이 참조)

실행: python3 generate_spec.py  →  장비사양서.xlsx 생성
"""

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# ──────────────────────────────── 스타일 정의 ────────────────────────────────
FILL_TITLE = PatternFill("solid", fgColor="1F4E79")      # 제목 (진한 남색)
FILL_SECTION = PatternFill("solid", fgColor="2E75B6")    # 섹션 헤더 (파랑)
FILL_HEADER = PatternFill("solid", fgColor="D6E4F0")     # 표 헤더 (연파랑)
FILL_INPUT = PatternFill("solid", fgColor="FFF2CC")      # 입력 셀 (연노랑)
FILL_FORMULA = PatternFill("solid", fgColor="DDEBF7")    # 수식 셀 (연하늘)
FILL_RESULT = PatternFill("solid", fgColor="C6EFCE")     # 선정 결과 (연초록)

FONT_TITLE = Font(name="맑은 고딕", size=16, bold=True, color="FFFFFF")
FONT_SECTION = Font(name="맑은 고딕", size=11, bold=True, color="FFFFFF")
FONT_HEADER = Font(name="맑은 고딕", size=9, bold=True)
FONT_BASE = Font(name="맑은 고딕", size=9)
FONT_BOLD = Font(name="맑은 고딕", size=9, bold=True)

THIN = Side(style="thin", color="808080")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

STD_MOTORS = [0.4, 0.75, 1.5, 2.2, 3.7, 5.5, 7.5, 11, 15, 18.5, 22,
              30, 37, 45, 55, 75, 90, 110, 132, 160, 200, 230, 280, 315]
MOTOR_RANGE = f"수식설명!$G$5:$G${4 + len(STD_MOTORS)}"


def style_cell(cell, *, fill=None, font=FONT_BASE, align=CENTER, border=BORDER, fmt=None):
    if fill:
        cell.fill = fill
    cell.font = font
    cell.alignment = align
    if border:
        cell.border = border
    if fmt:
        cell.number_format = fmt


def section_header(ws, row, text, last_col=8):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
    style_cell(ws.cell(row=row, column=1, value=text), fill=FILL_SECTION, font=FONT_SECTION, align=LEFT)
    for col in range(2, last_col + 1):
        style_cell(ws.cell(row=row, column=col), fill=FILL_SECTION)
    ws.row_dimensions[row].height = 20


def motor_select_formula(design_cell):
    """설계동력 이상인 최소 표준 모터 용량 선정 수식"""
    m = f"MATCH({design_cell},{MOTOR_RANGE},1)"
    return (f"=INDEX({MOTOR_RANGE},{m}"
            f"+IF(INDEX({MOTOR_RANGE},{m})>={design_cell},0,1))")


# ════════════════════════════ 1. 동력리스트 ════════════════════════════
def build_power_list(wb):
    ws = wb.active
    ws.title = "동력리스트"
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "C5"

    widths = {"A": 26, "B": 8, "C": 8, "D": 9, "E": 9, "F": 8, "G": 8, "H": 8,
              "I": 9, "J": 8, "K": 8, "L": 8, "M": 9, "N": 9, "O": 9,
              "P": 9, "Q": 8, "R": 9, "S": 7, "T": 9, "U": 9, "V": 30}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    ws.merge_cells("A1:V2")
    c = ws["A1"]
    c.value = "동력 리스트 (FAN / PUMP POWER LIST)"
    style_cell(c, fill=FILL_TITLE, font=FONT_TITLE, border=None)
    for row in ws["A1:V2"]:
        for cell in row:
            cell.fill = FILL_TITLE

    headers = ["TAG NO.", "구분", "풍량\n(CMM)", "풍량\n(CMH)", "풍량\n(CFM)",
               "정압\n(Pa)", "정압\n(mmAq)", "정압\n(inAq)", "FAN모델\n(Φmm)", "흡입직경\n(m)",
               "동압\n(mmAq)", "팬 효율\n(%)", "축동력\n(kW)", "설계동력\n(kW)\n×1.15", "선정모터\n(kW)",
               "PUMP모델", "액기비\n(L/m³)", "펌프유량\n(m³/min)", "양정\n(m)", "펌프\n수동력\n(kW)",
               "펌프모터\n(kW)", "비고"]
    hr = 4
    for col, h in enumerate(headers, 1):
        style_cell(ws.cell(row=hr, column=col, value=h), fill=FILL_HEADER, font=FONT_HEADER)
    ws.row_dimensions[hr].height = 40

    # (TAG, 구분, CMM, 정압Pa, 정압mmAq, 팬모델, 흡입경m, 효율%, 펌프모델,
    #  액기비, 펌프유량고정값, 양정, 펌프모터kW, 고정모터kW, 비고)
    rows = [
        ("F02-SCR-MI-53002~53004", "MIDDLE", 150, 3180, 314, 600, 0.6, 70, "1820", 6, None, 16, 7.5, None, ""),
        ("F02-SCR-MI-53005~53008", "MIDDLE", 150, 3180, 314, 600, 0.6, 70, "1820", 6, None, 16, 7.5, None, ""),
        ("F03-SCR-AC-123007~123008", "ACID", 1600, 3180, 314, 1500, 1.5, 74, "2025", 2.5, None, 17, 30, None, "PUMP 4대"),
        ("F03-SCR-AC-123010~123012", "ACID", 1600, 3180, 314, 1500, 1.5, 74, "2025", 2.5, None, 17, 30, None, "PUMP 4대"),
        ("F03-SCR-AL-R133001~R133003", "ALK", 900, 3580, 355, 1200, 1.2, 80, "1535/1525", None, 2.75, 16, 18.5, None,
         "2단 펌프: 2.25m³/min×16m×18.5kW"),
        ("F03-SCR-CA-R133002~R133005", "CA", 2500, 3480, 345, 1800, 1.8, 74, "2025", 1.5, None, 16, 22, None, "PUMP 3대"),
        ("F03-SCR-H/G-R133001~R133004", "H/G", 1400, 2500, 255, None, None, None, None, None, None, None, None, 110,
         "모터 고정 선정 (계산 제외)"),
        ("F04-SCR-AC-123012~123014", "ACID", 1100, 3280, 324, 1350, 1.35, 80, "1525", 2.5, None, 16, 18.5, None, "PUMP 4대"),
        ("F04-SCR-AC-R133001~R133005", "ACID", 1600, 3280, 324, 1500, 1.5, 74, "2025", 2.5, None, 17, 30, None, "PUMP 4대"),
        ("F04-SCR-AL-R133001~R133003", "ALK", 1600, 3680, 365, 1650, 1.65, 80, "2035/2025", None, 4.5, 17, 37, None,
         "2단 펌프: 4.0m³/min×17m×30kW"),
        ("F04-SCR-CA-R133001~R133006", "CA", 2500, 3480, 345, 1800, 1.8, 74, "2025", 1.5, None, 16, 22, None, "PUMP 3대"),
        ("F05-SCR-AC-R133001~R133003", "ACID", 1600, 3180, 314, 1500, 1.5, 74, "2025", 2.5, None, 17, 30, None, "PUMP 4대"),
        ("F05-SCR-AC-123001~123003", "ACID", 1600, 3380, 334, 1500, 1.5, 74, "2025", 2.5, None, 17, 30, None, "PUMP 4대"),
        ("F05-SCR-CA-123001~123005", "CA", 2500, 3180, 314, 1800, 1.8, 74, "2025", 1.5, None, 16, 22, None, "PUMP 3대"),
        ("F05-SCR-CA-R133001~R133006", "CA", 2500, 3280, 324, 1800, 1.8, 74, "2025", 1.5, None, 16, 22, None, "PUMP 3대"),
        ("F05-SCR-H/G-R133001~R133003", "H/G", 1400, 3000, 306, None, None, None, None, None, None, None, None, 110,
         "모터 고정 선정 (계산 제외)"),
        ("F05-SCR-EM-123005/123006", "EMER", 1500, 2500, 251, 1500, 1.5, 74, None, None, None, None, None, None,
         "비상배기 (PUMP 없음)"),
        ("F05-SCR-EM-123003/123004", "EMER", 1800, 1900, 190, 1650, 1.65, 72, None, None, None, None, None, None,
         "비상배기 (PUMP 없음)"),
    ]

    r0 = hr + 1
    r = r0
    for (tag, gubun, cmm, pa, mmaq, fan_model, dia, eff, pump_model,
         lg_ratio, flow_fixed, head, pump_kw, fixed_motor, note) in rows:
        style_cell(ws.cell(row=r, column=1, value=tag), align=LEFT)
        style_cell(ws.cell(row=r, column=2, value=gubun))
        style_cell(ws.cell(row=r, column=3, value=cmm), fill=FILL_INPUT, fmt="#,##0")
        style_cell(ws.cell(row=r, column=4, value=f"=C{r}*60"), fill=FILL_FORMULA, fmt="#,##0")
        style_cell(ws.cell(row=r, column=5, value=f"=C{r}/0.0283"), fill=FILL_FORMULA, fmt="#,##0")
        style_cell(ws.cell(row=r, column=6, value=pa if pa is not None else "-"), fill=FILL_INPUT, fmt="#,##0")
        style_cell(ws.cell(row=r, column=7, value=mmaq if mmaq is not None else "-"), fill=FILL_INPUT, fmt="#,##0")
        style_cell(ws.cell(row=r, column=8, value=f"=G{r}/25.4"), fill=FILL_FORMULA, fmt="0.0")

        if eff is not None:  # FAN 계산 대상
            style_cell(ws.cell(row=r, column=9, value=fan_model), fill=FILL_INPUT)
            style_cell(ws.cell(row=r, column=10, value=dia), fill=FILL_INPUT, fmt="0.00")
            style_cell(ws.cell(row=r, column=11,
                               value=f"=1.2*(C{r}/(60*0.785*J{r}^2))^2/(2*9.8)"),
                       fill=FILL_FORMULA, fmt="0.0")
            style_cell(ws.cell(row=r, column=12, value=eff), fill=FILL_INPUT, fmt="0")
            style_cell(ws.cell(row=r, column=13, value=f"=C{r}*G{r}*100/(6120*L{r})"),
                       fill=FILL_FORMULA, font=FONT_BOLD, fmt="0.0")
            style_cell(ws.cell(row=r, column=14, value=f"=M{r}*1.15"),
                       fill=FILL_FORMULA, font=FONT_BOLD, fmt="0.0")
            style_cell(ws.cell(row=r, column=15, value=motor_select_formula(f"N{r}")),
                       fill=FILL_RESULT, font=FONT_BOLD, fmt="0.0")
        else:  # H/G 등 고정 선정
            for col in (9, 10, 11, 12, 13, 14):
                style_cell(ws.cell(row=r, column=col, value="-"))
            style_cell(ws.cell(row=r, column=15, value=fixed_motor), fill=FILL_INPUT, font=FONT_BOLD, fmt="0.0")

        if pump_model is not None:  # PUMP 있는 장비
            style_cell(ws.cell(row=r, column=16, value=pump_model), fill=FILL_INPUT)
            if lg_ratio is not None:
                style_cell(ws.cell(row=r, column=17, value=lg_ratio), fill=FILL_INPUT, fmt="0.0")
                style_cell(ws.cell(row=r, column=18, value=f"=C{r}*Q{r}/1000"), fill=FILL_FORMULA, fmt="0.00")
            else:  # 유량 고정 입력 (다단 펌프 등)
                style_cell(ws.cell(row=r, column=17, value="-"))
                style_cell(ws.cell(row=r, column=18, value=flow_fixed), fill=FILL_INPUT, fmt="0.00")
            style_cell(ws.cell(row=r, column=19, value=head), fill=FILL_INPUT, fmt="0")
            style_cell(ws.cell(row=r, column=20, value=f"=R{r}*S{r}*1000/6120"), fill=FILL_FORMULA, fmt="0.0")
            style_cell(ws.cell(row=r, column=21, value=pump_kw), fill=FILL_INPUT, font=FONT_BOLD, fmt="0.0")
        else:
            for col in (16, 17, 18, 19, 20, 21):
                style_cell(ws.cell(row=r, column=col, value="-"))

        style_cell(ws.cell(row=r, column=22, value=note), align=LEFT)
        r += 1
    r_end = r - 1

    # 합계 행 (대당 용량 기준 단순 합계)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=14)
    style_cell(ws.cell(row=r, column=1, value="합계 (대당 용량 기준, 설치 대수 미반영)"),
               fill=FILL_HEADER, font=FONT_HEADER)
    for col in range(2, 15):
        style_cell(ws.cell(row=r, column=col), fill=FILL_HEADER)
    style_cell(ws.cell(row=r, column=15, value=f"=SUM(O{r0}:O{r_end})"),
               fill=FILL_RESULT, font=FONT_BOLD, fmt="#,##0.0")
    for col in (16, 17, 18, 19, 20):
        style_cell(ws.cell(row=r, column=col), fill=FILL_HEADER)
    style_cell(ws.cell(row=r, column=21, value=f"=SUM(U{r0}:U{r_end})"),
               fill=FILL_RESULT, font=FONT_BOLD, fmt="#,##0.0")
    style_cell(ws.cell(row=r, column=22), fill=FILL_HEADER)

    # 범례
    r += 2
    legend = [(FILL_INPUT, "입력 셀 — 설계 조건에 맞게 수정"),
              (FILL_FORMULA, "수식 셀 — 자동 계산"),
              (FILL_RESULT, "선정 결과 — 표준 모터 용량 자동 선정 (수식설명 시트의 용량표 참조)")]
    for fill, text in legend:
        style_cell(ws.cell(row=r, column=1, value=""), fill=fill)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=12)
        style_cell(ws.cell(row=r, column=2, value=text), align=LEFT, border=None)
        r += 1


# ════════════════════════════ 2. 장비계산서 ════════════════════════════
def build_calc_sheet(wb):
    ws = wb.create_sheet("장비계산서")
    ws.sheet_view.showGridLines = False

    widths = {"A": 5, "B": 20, "C": 14, "D": 12, "E": 10, "F": 12, "G": 12, "H": 24}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    ws.merge_cells("A1:H2")
    c = ws["A1"]
    c.value = "세정탑 장비 계산서 (SCRUBBER CALCULATION SHEET)"
    style_cell(c, fill=FILL_TITLE, font=FONT_TITLE, border=None)
    for row in ws["A1:H2"]:
        for cell in row:
            cell.fill = FILL_TITLE

    # 기본 정보
    info = [("장비명", "ACID SCRUBBER", "TAG NO.", "F03-SCR-AC-123007~123008"),
            ("처리 대상", "산성 배기 (ACID)", "작성일", "2026-07-09")]
    r = 4
    for l1, v1, l2, v2 in info:
        style_cell(ws.cell(row=r, column=1, value=l1), fill=FILL_HEADER, font=FONT_HEADER)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        style_cell(ws.cell(row=r, column=2, value=v1), fill=FILL_INPUT, align=LEFT)
        style_cell(ws.cell(row=r, column=3), fill=FILL_INPUT)
        style_cell(ws.cell(row=r, column=4, value=l2), fill=FILL_HEADER, font=FONT_HEADER)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        style_cell(ws.cell(row=r, column=5, value=v2), fill=FILL_INPUT, align=LEFT)
        for col in (6, 7, 8):
            style_cell(ws.cell(row=r, column=col), fill=FILL_INPUT)
        r += 1

    idx = {}  # 항목명 → 행 번호

    def table_header(note_hdr="비고 / 수식"):
        nonlocal r
        for col, h in zip(range(1, 9), ["No", "항목", "", "값", "단위", note_hdr, "", ""]):
            style_cell(ws.cell(row=r, column=col, value=h), fill=FILL_HEADER, font=FONT_HEADER)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
        r += 1

    def row(no, item, val, unit, note, kind, fmt=None):
        nonlocal r
        idx[item] = r
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
        style_cell(ws.cell(row=r, column=1, value=no))
        style_cell(ws.cell(row=r, column=2, value=item), align=LEFT)
        style_cell(ws.cell(row=r, column=3))
        fill = {"input": FILL_INPUT, "formula": FILL_FORMULA, "result": FILL_RESULT}[kind]
        font = FONT_BASE if kind == "input" else FONT_BOLD
        style_cell(ws.cell(row=r, column=4, value=val), fill=fill, font=font, fmt=fmt)
        style_cell(ws.cell(row=r, column=5, value=unit))
        style_cell(ws.cell(row=r, column=6, value=note), align=LEFT)
        style_cell(ws.cell(row=r, column=7)); style_cell(ws.cell(row=r, column=8))
        r += 1

    D = lambda item: f"D{idx[item]}"  # noqa: E731

    # ── 1. 설계 조건 ──
    r += 1
    section_header(ws, r, "1. 설계 조건 (Design Condition)")
    r += 1
    table_header()
    row(1, "처리 풍량", 1600, "CMM", "입력값", "input", "#,##0")
    row(2, "풍량 (CMH)", f"={D('처리 풍량')}*60", "CMH", "풍량 × 60", "formula", "#,##0")
    row(3, "풍량 (CFM)", f"={D('처리 풍량')}/0.0283", "CFM", "풍량 ÷ 0.0283", "formula", "#,##0")
    row(4, "FAN 정압", 314, "mmAq", "입력값", "input", "#,##0")
    row(5, "FAN 정압 (inAq)", f"={D('FAN 정압')}/25.4", "inAq", "정압 ÷ 25.4", "formula", "0.0")
    row(6, "동력 여유율", 1.15, "-", "입력값 (표준 1.15)", "input", "0.00")

    # ── 2. FAN 동력 계산 ──
    r += 1
    section_header(ws, r, "2. FAN 동력 계산")
    r += 1
    table_header()
    row(1, "흡입 직경", 1.5, "m", "입력값 (FAN 흡입구)", "input", "0.00")
    row(2, "흡입 동압", f"=1.2*({D('처리 풍량')}/(60*0.785*{D('흡입 직경')}^2))^2/(2*9.8)",
        "mmAq", "1.2×V²/(2×9.8), V=Q/(60×0.785×d²)", "formula", "0.0")
    row(3, "FAN 정압 효율", 74, "%", "입력값", "input", "0")
    row(4, "축동력", f"={D('처리 풍량')}*{D('FAN 정압')}*100/(6120*{D('FAN 정압 효율')})",
        "kW", "Q×Ps/(6120×η)", "formula", "0.0")
    row(5, "설계 동력", f"={D('축동력')}*{D('동력 여유율')}", "kW", "축동력 × 여유율", "formula", "0.0")
    row(6, "선정 모터", motor_select_formula(D("설계 동력")), "kW",
        "설계동력 이상 최소 표준 모터 자동 선정", "result", "0.0")

    # ── 3. 순환 PUMP 계산 ──
    r += 1
    section_header(ws, r, "3. 순환 PUMP 계산")
    r += 1
    table_header()
    row(1, "액기비 (L/G비)", 2.5, "L/m³", "입력값 (펌프 1대당 환산 기준)", "input", "0.0")
    row(2, "펌프 유량 (대당)", f"={D('처리 풍량')}*{D('액기비 (L/G비)')}/1000",
        "m³/min", "풍량 × 액기비 ÷ 1000", "formula", "0.00")
    row(3, "펌프 대수", 4, "대", "입력값", "input", "0")
    row(4, "총 순환수량", f"={D('펌프 유량 (대당)')}*{D('펌프 대수')}",
        "m³/min", "대당 유량 × 대수", "formula", "0.00")
    row(5, "전양정", 17, "m", "입력값", "input", "0")
    row(6, "펌프 수동력 (대당)", f"={D('펌프 유량 (대당)')}*{D('전양정')}*1000/6120",
        "kW", "γ×Q×H/6120", "formula", "0.0")
    row(7, "펌프 모터 (대당)", 30, "kW", "입력값 (카탈로그 선정, 2025모델)", "input", "0.0")

    # ── 4. 탑 본체 / 공탑속도 ──
    r += 1
    section_header(ws, r, "4. 탑 본체 / 공탑속도")
    r += 1
    table_header()
    row(1, "탑 폭 (W)", 3.5, "m", "입력값", "input", "0.00")
    row(2, "탑 길이 (L)", 5.1, "m", "입력값", "input", "0.00")
    row(3, "탑 단면적", f"={D('탑 폭 (W)')}*{D('탑 길이 (L)')}", "m²", "W × L (원형탑: 0.785×D²)", "formula", "0.00")
    row(4, "공탑속도", f"={D('처리 풍량')}/(60*{D('탑 단면적')})", "m/s", "Q/(60×단면적)", "formula", "0.00")
    row(5, "공탑속도 기준", 1.5, "m/s", "입력값 (권장 상한)", "input", "0.0")
    row(6, "공탑속도 판정", f"=IF({D('공탑속도')}<={D('공탑속도 기준')},\"OK\",\"검토 필요\")",
        "-", "기준 이내 여부 자동 판정", "result")

    # ── 5. PACKING ──
    r += 1
    section_header(ws, r, "5. PACKING (충전물)")
    r += 1
    table_header()
    row(1, "충전 높이 (합계)", 3.0, "m", "입력값 (전 단 합계)", "input", "0.0")
    row(2, "충전 여유율", 1.1, "-", "입력값 (표준 1.1)", "input", "0.0")
    row(3, "PACKING 체적", f"={D('탑 단면적')}*{D('충전 높이 (합계)')}*{D('충전 여유율')}",
        "m³", "단면적 × 충전높이 × 여유율", "result", "0.0")

    # ── 6. ELIMINATOR ──
    r += 1
    section_header(ws, r, "6. ELIMINATOR (기수분리기)")
    r += 1
    table_header()
    row(1, "1단 폭", 1.033, "m", "입력값 (CHEVRON 200T)", "input", "0.000")
    row(2, "1단 높이", 2.4, "m", "입력값", "input", "0.0")
    row(3, "1단 수량", 6, "EA", "입력값", "input", "0")
    row(4, "1단 통과풍속",
        f"={D('처리 풍량')}/(60*{D('1단 폭')}*{D('1단 높이')}*{D('1단 수량')})",
        "m/s", "Q/(60×폭×높이×EA)", "formula", "0.00")
    row(5, "2단 폭", 1.2, "m", "입력값 (CHEVRON 500T)", "input", "0.000")
    row(6, "2단 높이", 1.8, "m", "입력값", "input", "0.0")
    row(7, "2단 수량", 4, "EA", "입력값", "input", "0")
    row(8, "2단 통과풍속",
        f"={D('처리 풍량')}/(60*{D('2단 폭')}*{D('2단 높이')}*{D('2단 수량')})",
        "m/s", "Q/(60×폭×높이×EA)", "formula", "0.00")

    # ── 7. DAMPER ──
    r += 1
    section_header(ws, r, "7. DAMPER")
    r += 1
    table_header()
    row(1, "DAMPER 크기 (각형)", 1.6, "m", "입력값 (ㅁ1600)", "input", "0.00")
    row(2, "DAMPER 통과풍속", f"={D('처리 풍량')}/(60*{D('DAMPER 크기 (각형)')}^2)",
        "m/s", "Q/(60×a²) (원형: Q/(60×0.785×D²))", "formula", "0.0")

    # ── 8. 수조 ──
    r += 1
    section_header(ws, r, "8. 수조 (순환수조)")
    r += 1
    table_header()
    row(1, "수조 폭", 4.3, "m", "입력값", "input", "0.00")
    row(2, "수조 길이", 7.0, "m", "입력값", "input", "0.00")
    row(3, "유효 수심", 0.85, "m", "입력값", "input", "0.00")
    row(4, "유효 수량", f"={D('수조 폭')}*{D('수조 길이')}*{D('유효 수심')}", "m³",
        "폭 × 길이 × 유효수심", "formula", "0.0")
    row(5, "체류 시간", f"={D('유효 수량')}/{D('총 순환수량')}", "min",
        "유효수량 ÷ 총 순환수량", "result", "0.0")

    # ── 9. 배관 유속 ──
    r += 1
    section_header(ws, r, "9. 배관 유속 검토 (PVC PIPE)")
    r += 1
    headers = ["No", "구간", "", "호칭경\n(A=mm)", "유량\n(m³/min)", "유속\n(m/s)", "", "비고"]
    for col, h in zip(range(1, 9), headers):
        style_cell(ws.cell(row=r, column=col, value=h), fill=FILL_HEADER, font=FONT_HEADER)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 26
    r += 1
    pipes = [
        ("PRE-STAGE MAIN (1LINE)", 100, f"={D('펌프 유량 (대당)')}*0.2"),
        ("PRE-STAGE SUB (4LINE)", 50, f"={D('펌프 유량 (대당)')}*0.2/4"),
        ("PACKING (3LINE)", 100, f"={D('펌프 유량 (대당)')}*0.8/3"),
    ]
    for i, (name, dia_mm, flow) in enumerate(pipes, 1):
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
        style_cell(ws.cell(row=r, column=1, value=i))
        style_cell(ws.cell(row=r, column=2, value=name), align=LEFT)
        style_cell(ws.cell(row=r, column=3))
        style_cell(ws.cell(row=r, column=4, value=dia_mm), fill=FILL_INPUT, fmt="0")
        style_cell(ws.cell(row=r, column=5, value=flow), fill=FILL_FORMULA, fmt="0.00")
        style_cell(ws.cell(row=r, column=6, value=f"=E{r}/(60*0.785*(D{r}/1000)^2)"),
                   fill=FILL_FORMULA, font=FONT_BOLD, fmt="0.00")
        style_cell(ws.cell(row=r, column=7))
        style_cell(ws.cell(row=r, column=8, value="V=Q/(60×0.785×d²)"), align=LEFT)
        r += 1

    # 범례
    r += 1
    legend = [(FILL_INPUT, "입력 셀 — 설계 조건에 맞게 수정"),
              (FILL_FORMULA, "수식 셀 — 자동 계산"),
              (FILL_RESULT, "선정/판정 결과 — 자동 계산")]
    for fill, text in legend:
        style_cell(ws.cell(row=r, column=2, value=""), fill=fill)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
        style_cell(ws.cell(row=r, column=3, value=text), align=LEFT, border=None)
        r += 1


# ════════════════════════════ 3. 수식설명 ════════════════════════════
def build_formula_sheet(wb):
    ws = wb.create_sheet("수식설명")
    ws.sheet_view.showGridLines = False
    for col, w in {"A": 5, "B": 22, "C": 42, "D": 48, "E": 3, "F": 12, "G": 12}.items():
        ws.column_dimensions[col].width = w

    ws.merge_cells("A1:D1")
    c = ws["A1"]
    c.value = "적용 수식 정리"
    style_cell(c, fill=FILL_TITLE, font=Font(name="맑은 고딕", size=13, bold=True, color="FFFFFF"), border=None)
    ws.row_dimensions[1].height = 22

    for col, h in zip(range(1, 5), ["No", "항목", "수식", "설명"]):
        style_cell(ws.cell(row=3, column=col, value=h), fill=FILL_HEADER, font=FONT_HEADER)

    formulas = [
        ("풍량 환산 (CMH)", "CMH = CMM × 60", "분당 풍량을 시간당 풍량으로 환산"),
        ("풍량 환산 (CFM)", "CFM = CMM ÷ 0.0283", "1 ft³ = 0.0283 m³"),
        ("정압 환산 (inAq)", "inAq = mmAq ÷ 25.4", "1 inch = 25.4 mm"),
        ("흡입 동압", "Pd = 1.2 × V² ÷ (2×9.8),  V = Q/(60×0.785×d²)", "공기밀도 1.2kg/m³, 흡입구 유속 기준 동압 (mmAq)"),
        ("FAN 축동력", "L = Q × Ps ÷ (6120 × η)", "Q: 풍량(CMM), Ps: 정압(mmAq), η: 정압효율"),
        ("설계 동력", "Ld = L × 1.15", "동력 여유율 15% 적용"),
        ("모터 선정", "설계동력 이상인 최소 표준 용량 (INDEX/MATCH)", "우측 표준 모터 용량표에서 자동 선정"),
        ("순환수량", "Qw = Q × 액기비 ÷ 1000", "풍량(CMM) × 액기비(L/m³) → m³/min"),
        ("펌프 수동력", "Lw = γ × Qw × H ÷ 6120", "γ=1000kgf/m³, Qw(m³/min), H: 전양정(m)"),
        ("공탑속도", "Vt = Q ÷ (60 × A)", "A: 탑 단면적(m²), 각형 W×L / 원형 0.785×D²"),
        ("PACKING 체적", "Vp = A × 충전높이 × 1.1", "여유율 10% 적용"),
        ("ELIMINATOR 풍속", "Ve = Q ÷ (60 × 폭 × 높이 × EA)", "기수분리기 통과 풍속"),
        ("DAMPER 풍속", "Vd = Q ÷ (60 × a²)", "각형 댐퍼 (원형: Q/(60×0.785×D²))"),
        ("수조 체류시간", "t = 유효수량 ÷ 총 순환수량", "min 단위"),
        ("배관 유속", "V = Qw ÷ (60 × 0.785 × d²)", "d: 배관 내경(m)"),
    ]
    r = 4
    for i, (item, formula, desc) in enumerate(formulas, 1):
        style_cell(ws.cell(row=r, column=1, value=i))
        style_cell(ws.cell(row=r, column=2, value=item), align=LEFT)
        style_cell(ws.cell(row=r, column=3, value=formula), align=LEFT, font=FONT_BOLD)
        style_cell(ws.cell(row=r, column=4, value=desc), align=LEFT)
        r += 1

    # 표준 모터 용량표 (동력리스트/장비계산서의 선정 수식이 참조: G5~)
    style_cell(ws.cell(row=3, column=6, value="표준 모터"), fill=FILL_HEADER, font=FONT_HEADER)
    style_cell(ws.cell(row=3, column=7, value="용량 (kW)"), fill=FILL_HEADER, font=FONT_HEADER)
    style_cell(ws.cell(row=4, column=6, value="※ 선정 수식 참조 범위"), align=LEFT, border=None)
    style_cell(ws.cell(row=4, column=7, value="G5:G28"), border=None)
    for i, kw in enumerate(STD_MOTORS):
        style_cell(ws.cell(row=5 + i, column=6, value=i + 1))
        style_cell(ws.cell(row=5 + i, column=7, value=kw), fmt="0.0")


def main():
    wb = Workbook()
    build_power_list(wb)
    build_calc_sheet(wb)
    build_formula_sheet(wb)
    out = "장비사양서.xlsx"
    wb.save(out)
    print(f"생성 완료: {out}")


if __name__ == "__main__":
    main()
