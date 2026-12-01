"""
HW(하드웨어 · 표준부품) 구매내역서 샘플에서 템플릿을 만든다.
- 구매요약 / 구매내역서 / 견적 종합 / 구매일정계획 / 사업부담당확인 + 숨김 데이터(목록) 탭만 남기고 데이터를 비운다.
  (구매검토 · 견적서 탭은 뺀다)
- 행 서식 원본은 숨김 탭 `_proto` 에 모은다 (Apps Script 가 복사한 뒤 지운다).
    1  구매요약 업체 첫 줄(업체명 · 품목수 …)   2  구매요약 업체 둘째 줄((공급사, 국가))
    3  구매요약 합계 줄                          4  구매요약 원화 합계 줄
    11 구매내역서 품목 줄 (A~BN)                 12 구매내역서 통화 합계 줄   13 구매내역서 원화 합계 줄
    21 견적 종합 업체 줄 (A~S)
- 견적 종합 맨 앞 A열에 '선정' 체크박스(만들 때 넣음), C열은 선정 키(=IF(A,"Y"&P/N,P/N)), S열에 CUR.
  구매내역서 업체 비교 칸 다음 열에 CUR(선정 업체 통화)를 둔다 (USD 가 아닌 견적도 통화별 합계).
- 구매일정계획: 2행 연도 · 3행 월(분기) · 4~8행 막대, D열 L/T, E열부터 일정. E(묶음 첫 칸) · F(나머지 칸) 서식을 원본으로 둔다.

사용: python3 -I tools/build_hw_template.py <HW구매내역서샘플.xlsx> templates/HW_구매내역서_템플릿.xlsx
"""
import sys
from copy import copy
import openpyxl
from openpyxl.styles import Border, Side, PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter as L

KEEP = ['구매요약', '구매내역서', '견적 종합', '구매일정계획', '사업부담당확인', '데이터']
src, out = sys.argv[1:3]
wb = openpyxl.load_workbook(src)
for n in wb.sheetnames:
    if n not in KEEP:
        del wb[n]
wb._sheets = [wb[n] for n in KEEP]
S, D, Q, G, C, DATA = (wb[n] for n in KEEP)
for ws in (S, D, Q, G, C):
    ws.sheet_state = 'visible'
DATA.sheet_state = 'hidden'
P = wb.create_sheet('_proto')
P.sheet_state = 'hidden'

# 견적 종합: 맨 앞에 A '선정' 체크박스 열 (기본 양식처럼 체크로 선정). 나머지는 한 칸씩 오른쪽
_w = {k: v.width for k, v in Q.column_dimensions.items() if v.width}
Q.insert_cols(1)
for k in list(Q.column_dimensions.keys()):
    del Q.column_dimensions[k]
for k, w in _w.items():
    Q.column_dimensions[L(openpyxl.utils.column_index_from_string(k) + 1)].width = w
Q.column_dimensions['A'].width = 6
Q.freeze_panes = 'F3'


def cp(s, d):
    d._style = copy(s._style)


def proto(ws, src_row, dst_row, c1, c2):
    for c in range(c1, c2 + 1):
        cp(ws.cell(src_row, c), P.cell(dst_row, c))
    if ws.row_dimensions[src_row].height:
        P.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height


def clear(ws, r1, r2, c1, c2, keep_style=False):
    for m in list(ws.merged_cells.ranges):
        if m.min_row >= r1 and m.max_row <= r2:
            ws.unmerge_cells(str(m))
    blank = ws.cell(ws.max_row + 50, 1)._style
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            cell.value = None
            if not keep_style:
                cell._style = copy(blank)


# ---------- _proto ----------
proto(S, 4, 1, 1, 12); proto(S, 5, 2, 1, 12); proto(S, 26, 3, 1, 12); proto(S, 27, 4, 1, 12)
proto(D, 6, 11, 1, 66); proto(D, 50, 12, 1, 66); proto(D, 51, 13, 1, 66)
proto(Q, 4, 21, 1, 19)
P.cell(21, 1)._style = copy(Q.cell(4, 4)._style)           # A 선정: L/I 칸 서식 (가운데)
P.cell(21, 19)._style = copy(Q.cell(4, 8)._style)          # S CUR: UOM 칸 서식
P.cell(11, 66)._style = copy(D.cell(6, 4)._style)          # 구매내역서 CUR 칸: UOM 칸 서식
for c in (3,):                                               # 견적 종합 C(선정 키): 선정 줄 노란색은 조건부 서식으로
    P.cell(21, c).fill = PatternFill(fill_type=None)

# ---------- 구매요약: 4~27행 비움 (머리글 1~3행만) ----------
clear(S, 4, 60, 1, 12)
for r in range(4, 61):
    S.row_dimensions[r].height = None

# ---------- 구매내역서: 업체 이름(3행) · 데이터(6행~) 비움 ----------
for c in range(18, 66):
    if D.cell(3, c).value is not None:
        D.cell(3, c).value = None
clear(D, 6, 120, 1, 66)
for r in range(6, 121):
    D.row_dimensions[r].height = None
D.data_validations.dataValidation = []                     # 업체 이름 목록 · 구분 · 사유 목록은 만들 때 다시
# CUR 머리글 (업체 비교 칸 다음, 만들 때 업체 수에 맞춰 옮김)
cp(D.cell(3, 4), D.cell(3, 66)); cp(D.cell(4, 4), D.cell(4, 66)); D.cell(3, 66).value = 'CUR'
D.merge_cells(start_row=3, start_column=66, end_row=4, end_column=66)

# ---------- 견적 종합: 3행~ 비움, R열 CUR ----------
clear(Q, 3, 1000, 1, 20)
Q.data_validations.dataValidation = []
cp(Q.cell(2, 8), Q.cell(2, 19)); Q.cell(2, 19).value = 'CUR'
cp(Q.cell(1, 17), Q.cell(1, 19)); Q.cell(1, 19).value = 17
cp(Q.cell(2, 2), Q.cell(2, 1)); Q.cell(2, 1).value = '선정'
Q.cell(2, 3).value = '선정 키 ("Y"&P/N)'
Q.column_dimensions['S'].width = 8

# ---------- 구매일정계획: 머리글 · 막대 칸 다시 ----------
thin, dot, none = Side(style='thin'), Side(style='dotted'), Side(style=None)
head_font = copy(G.cell(2, 2).font)
head_fill = PatternFill('solid', fgColor='FFC9DAF8')
center = Alignment(horizontal='center', vertical='center')
bar_font = copy(G.cell(4, 3).font)
for m in list(G.merged_cells.ranges):
    if m.max_col >= 5:
        G.unmerge_cells(str(m))
for r in range(1, 40):
    for c in range(5, 60):
        cell = G.cell(r, c)
        cell.value = None
        cell._style = copy(G.cell(50, 60)._style)
for c in range(5, 60):
    G.column_dimensions[L(c)].width = 3.2
for r in (2, 3):                                             # E·F: 연도 · 월(분기) 머리글
    for c, left, right in ((5, thin, none), (6, dot, thin)):
        cell = G.cell(r, c)
        cell.font, cell.fill, cell.alignment = copy(head_font), copy(head_fill), copy(center)
        cell.border = Border(left=thin if r == 2 else left, right=thin if r == 2 else right, top=thin, bottom=thin)
for r in range(4, 9):                                        # 막대 줄
    for c, left, right in ((5, thin, none), (6, dot, thin)):
        cell = G.cell(r, c)
        cell.font, cell.alignment = copy(bar_font), copy(center)
        cell.border = Border(left=left, right=right, top=thin, bottom=thin)
    G.cell(r, 4).value = None                               # L/T 는 만들 때 막대 길이로

# ---------- 사업부담당확인: 값 비움 (머리글 · 날인 칸은 그대로) ----------
for a in ('A2', 'B2', 'C2'):
    C[a].value = None

# ---------- 데이터: A열(업체 이름 목록)은 만들 때 채움 ----------
for r in range(1, DATA.max_row + 1):
    DATA.cell(r, 1).value = None

wb.active = 0
wb.save(out)
print('saved', out)
