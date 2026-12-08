# 투자자 설득 순환 장(간결 플라이휠 장 바로 뒤) — 2026-12-09 사용자: 17장 기록 선순환을 바탕으로 바로 설득되는 논리
# 논리: 이사 한 번으로 고객을 만남 → 사는 동안 구매·케어로 반복 매출 → 쌓인 기록이 다음 매출을 더 싸고 정확하게
#  - 17장 3단 순환(① 이사 → ② 가구·가전 구매 → ③ 케어 구독 → ①, ①→③ 직접) 유지
#  - 카드마다 버는 돈(16장 BUSINESS MODEL 표현), 화살표마다 넘기는 한 집의 기록
#  - 가운데: 여러 집의 기록이 쌓일수록(간결 플라이휠 요약)
#  - 아래: 투자자 관점 세 줄. 숫자는 BM 엑셀 값만(5년 차 매출, 이사 밖 비중) — 작업본에서는 sync 태그(NUM)를 닮
# 양식: ROOMOVE 최종 파일(회색 배경, CJ ONLYONE, 남색·주황, BUSINESS MODEL 라벨, 로고, 점선 카드=확장 단계)
# 사용: python build_slide_investor_cycle.py final|work [png경로]
#   둘 다 간결 플라이휠 장(FS_src 도형이 있는 장) 바로 뒤. 다시 돌리면 IC_src 장을 지우고 새로 만든다.
import win32com.client as w, sys, time, os, re, json
I = 72.0
FONT = 'CJ ONLYONE'
NAVY = '042455'; SLATE = '627693'; ORANGE = 'FE5900'
BG = 'F0F0F0'; WHITE = 'FFFFFF'; DASHFILL = 'F9F9F9'; DASHLINE = 'CCCCCC'
GRAY = '888888'; RULE = 'E6E6E6'; BLACK = '000000'; DARK = '555555'

def rgb(h):
    h = h.lstrip('#'); return int(h[4:6], 16) << 16 | int(h[2:4], 16) << 8 | int(h[0:2], 16)

mode = sys.argv[1]
png = sys.argv[2] if len(sys.argv) > 2 else None
app = w.GetActiveObject('PowerPoint.Application')
key = 'ROOMOVE 최종' if mode == 'final' else '구글 1513'
p = next(x for x in app.Presentations if key in x.Name)

# BM 엑셀 값(열린 Excel 창 우선) — sync 도구의 값 계산을 그대로 씀
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import sync_deck_numbers as sdn
_cfg = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'deck_numbers_map.json'), encoding='utf-8'))
_vals = sdn.load_values(_cfg)
P1_TPL = '이사 수수료 → 구매 수수료 → 월 구독\r5년 차 매출 {rev_y5|eok} 원 중 {nonmove_share_y5|pct0}%가 이사 밖'

def has(sl, name): return any(sh.Name == name for sh in sl.Shapes)
for i in range(p.Slides.Count, 0, -1):
    if has(p.Slides(i), 'IC_src'): p.Slides(i).Delete()
anchor = next(p.Slides(i) for i in range(1, p.Slides.Count + 1) if has(p.Slides(i), 'FS_src'))
s = p.Slides.AddSlide(anchor.SlideIndex + 1, anchor.CustomLayout)
for i in range(s.Shapes.Count, 0, -1): s.Shapes(i).Delete()
s.FollowMasterBackground = 0
s.Background.Fill.Solid(); s.Background.Fill.ForeColor.RGB = rgb(BG)
s.DisplayMasterShapes = anchor.DisplayMasterShapes

def box(name, x, y, wd, h, fill=None, line=None, dash=False, shape=1, lw=1.0, radius=None):
    sh = s.Shapes.AddShape(shape, x*I, y*I, wd*I, h*I); sh.Name = name
    if fill: sh.Fill.Visible = True; sh.Fill.Solid(); sh.Fill.ForeColor.RGB = rgb(fill)
    else: sh.Fill.Visible = False
    if line:
        sh.Line.Visible = True; sh.Line.ForeColor.RGB = rgb(line); sh.Line.Weight = lw
        if dash: sh.Line.DashStyle = 4
    else: sh.Line.Visible = False
    sh.Shadow.Visible = False
    if radius is not None: sh.Adjustments.SetItem(1, radius)
    return sh

def txt(name, x, y, wd, h, t, size, bold=False, color=BLACK, align=1, anchor=1, target=None, wrap=False):
    sh = target or s.Shapes.AddTextbox(1, x*I, y*I, wd*I, h*I)
    sh.Name = name
    tf = sh.TextFrame; tf.WordWrap = wrap; tf.AutoSize = 0
    tf.MarginLeft = tf.MarginRight = tf.MarginTop = tf.MarginBottom = 0
    tf.VerticalAnchor = anchor
    tr = tf.TextRange; tr.Text = t
    tr.Font.Name = FONT; tr.Font.NameFarEast = FONT; tr.Font.Size = size; tr.Font.Bold = bold
    tr.Font.Color.RGB = rgb(color)
    tr.ParagraphFormat.Alignment = align; tr.ParagraphFormat.SpaceWithin = 1.0
    sh.TextFrame2.TextRange.LanguageID = 1042
    if target is None: sh.Width = wd*I; sh.Height = h*I; sh.Left = x*I; sh.Top = y*I
    return sh

def seg(name, x1, y1, x2, y2, color=NAVY, arrow=False, wt=2.25):
    l = s.Shapes.AddLine(x1*I, y1*I, x2*I, y2*I); l.Name = name
    l.Line.ForeColor.RGB = rgb(color); l.Line.Weight = wt
    if arrow: l.Line.EndArrowheadStyle = 2; l.Line.EndArrowheadLength = 2; l.Line.EndArrowheadWidth = 2
    return l

def chip(name, cx, cy, wd, t, color=NAVY, h=0.3):
    c = box(name, cx - wd/2, cy - h/2, wd, h, fill=WHITE, line=color, lw=1.25, shape=5, radius=0.5)
    txt(name, 0, 0, 0, 0, t, 10, True, color, align=2, anchor=3, target=c)
    return c

def numdot(name, x, y, n, d=0.29, size=11.4):
    c = box(name, x, y, d, d, fill=ORANGE, shape=9)
    txt(name, 0, 0, 0, 0, str(n), size, True, WHITE, align=2, anchor=3, target=c)

def card(k, x, y, wd, h, n, title, when, dashed):
    box(f'IC_{k}_card', x, y, wd, h, fill=DASHFILL if dashed else WHITE,
        line=DASHLINE if dashed else None, dash=dashed, lw=1.42, shape=5, radius=0.06)
    numdot(f'IC_{k}_no', x+0.18, y+0.15, n)
    txt(f'IC_{k}_title', x+0.56, y+0.12, 2.3, 0.34, title, 16, True, BLACK, anchor=3)
    txt(f'IC_{k}_when', x+wd-1.3, y+0.15, 1.12, 0.29, when, 10.5, False, GRAY, align=3, anchor=3)

def money(k, x, y, wd, t):
    seg(f'IC_{k}_rule', x, y-0.08, x+wd, y-0.08, color=RULE, wt=1.5)
    txt(f'IC_{k}_mlbl', x, y, 0.62, 0.28, '버는 돈', 10.5, False, GRAY, anchor=3)
    txt(f'IC_{k}_money', x+0.68, y, wd-0.68, 0.28, t, 12.5, True, ORANGE, anchor=3)

# 머리: 라벨 + 로고
txt('IC_label', 0.42, 0.42, 2.5, 0.2, 'BUSINESS MODEL', 11.4, True, BLACK, anchor=3)
logo = next(sh for sh in anchor.Shapes if sh.Name == 'FS_logo')
logo.Copy(); time.sleep(0.4)
lg = s.Shapes.Paste()(1); lg.Name = 'IC_logo'; lg.Left = logo.Left; lg.Top = logo.Top

# ① 이사 (실선)
X1, Y1, W1, H1 = 0.42, 0.8, 3.9, 1.3
card('m', X1, Y1, W1, H1, 1, '이사', '1년 차', False)
SW = (W1 - 0.36 - 0.16) / 3
for k, a in enumerate(['스캔', '예약', '매니저']):
    sx = X1 + 0.18 + k*(SW + 0.08)
    sb = box(f'IC_m_sub{k+1}', sx, Y1+0.5, SW, 0.3, fill=BG, shape=5, radius=0.2)
    txt(f'IC_m_sub{k+1}', 0, 0, 0, 0, a, 11.5, True, BLACK, align=2, anchor=3, target=sb)
money('m', X1+0.18, Y1+0.95, W1-0.36, '업체 중개 수수료, 매니저 이용료')

# ② 가구·가전 구매 (점선)
X2, Y2, W2, H2 = 5.68, 0.8, 3.9, 1.3
card('c', X2, Y2, W2, H2, 2, '가구·가전 구매', '2년 차부터', True)
txt('IC_c_line', X2+0.18, Y2+0.53, W2-0.36, 0.32, '새집 배치에 맞춰 바로 구매', 11.5, False, DARK, anchor=3)
money('c', X2+0.18, Y2+0.95, W2-0.36, '판매처 수수료(구매액의 %)')

# ③ 케어 구독 (점선)
X3, Y3, W3, H3 = 1.65, 3.22, 6.7, 0.95
card('k', X3, Y3, W3, H3, 3, '케어 구독', '2년 차부터', True)
txt('IC_k_line', X3+2.0, Y3+0.12, 3.2, 0.34, '에어컨 청소, 필터, 하자 보수를 때 되면', 11.5, False, DARK, anchor=3)
money('k', X3+0.18, Y3+0.6, W3-0.36, '고객 월 구독')

# 화살표 + 넘기는 한 집의 기록
# A ①→② (기록 세 개 세로로)
AX = (X1+W1+X2)/2; AY = Y1 + H1/2
seg('IC_A', X1+W1+0.04, AY, X2-0.04, AY, arrow=True)
for k, (t, wd) in enumerate([('평면·배치도', 1.12), ('방별 치수', 0.95), ('이삿날', 0.75)]):
    chip(f'IC_A_chip{k+1}', AX, AY + (k-1)*0.37, wd, t)
# C ①→③
CX = 2.45
seg('IC_C', CX, Y1+H1+0.04, CX, Y3-0.04, arrow=True)
chip('IC_C_chip1', CX, 2.5, 1.38, '입주일·하자 기록')
chip('IC_C_chip2', CX, 2.87, 0.95, '시공 부위')
# B ②→③
BX = 7.55
seg('IC_B', BX, Y2+H2+0.04, BX, Y3-0.04, arrow=True)
chip('IC_B_chip1', BX, 2.5, 1.42, '가전 모델·설치일')
chip('IC_B_chip2', BX, 2.87, 0.95, '보증 기간')
# D ③→① 되돌아오는 고리(주황)
DX = 0.95; DY = Y3 + H3/2
seg('IC_D1', X3-0.04, DY, DX, DY, color=ORANGE)
seg('IC_D2', DX, DY, DX, Y1+H1+0.04, color=ORANGE, arrow=True)
chip('IC_D_chip', DX, 2.68, 0.98, '방문 이력\n업체 평가', color=ORANGE, h=0.5)

# 가운데: 여러 집의 기록이 쌓일수록
HX, HY, HW, HH = 3.42, 2.2, 3.16, 0.94
box('IC_hub', HX, HY, HW, HH, fill=NAVY, shape=5, radius=0.18)
txt('IC_hub_t', HX, HY+0.08, HW, 0.26, '여러 집의 기록이 쌓일수록', 11.5, True, WHITE, align=2, anchor=3)
txt('IC_hub_d1', HX, HY+0.38, HW, 0.22, '추천이 맞고 업체 배정이 정확해짐', 10.5, False, 'C9D0DE', align=2, anchor=3)
txt('IC_hub_d2', HX, HY+0.63, HW, 0.24, '고객 획득비 ↓   재구매 ↑', 12, True, 'FF8A4C', align=2, anchor=3)

# 아래: 투자자 관점 세 줄
PY = 4.34; PH = 0.78; PG = 0.1; PW = (9.16 - 2*PG) / 3
points = [
    ('한 집에서 매출이 세 번 생김', sdn.render(P1_TPL, _vals)),
    ('다음 거래를 얻는 비용이 줄어듦', '이미 아는 집에 맞춰 추천해\n따로 광고하지 않아도 다음 구매로'),
    ('따라 하기 어려운 기록', '이사 때만 생기는 기록에 케어 결과가 붙음\n판매나 청소만 하는 곳은 보기 어려움'),
]
for k, (t, d) in enumerate(points):
    x = 0.42 + k*(PW + PG)
    box(f'IC_p{k+1}', x, PY, PW, PH, fill=WHITE, shape=5, radius=0.1)
    numdot(f'IC_p{k+1}_no', x+0.14, PY+0.11, k+1, d=0.24, size=10)
    txt(f'IC_p{k+1}_t', x+0.46, PY+0.08, PW-0.56, 0.3, t, 12, True, NAVY, anchor=3)
    txt(f'IC_p{k+1}_d', x+0.16, PY+0.4, PW-0.26, 0.34, d, 10, False, DARK, anchor=1)

txt('IC_src', 0.42, 5.27, 9.16, 0.16,
    '자료: 5년 차 매출과 이사 밖 비중은 당사 추정(BM v5 5개년 손익, 수수료만 매출). 그 밖은 팀 시나리오, MVP 뒤 확인',
    8.55, False, GRAY, anchor=3)

if mode != 'final':   # 작업본: 엑셀 연동 태그
    s.Tags.Add('NUMSLIDE', 'investor_cycle')
    s.Shapes('IC_p1_d').Tags.Add('NUM', 'ic_p1_d')

p.Save()
print('slide', s.SlideIndex, 'id', s.SlideID, 'count', p.Slides.Count, p.FullName)
if png: s.Export(png.replace('/', chr(92)), 'PNG', 2000, 1125)
