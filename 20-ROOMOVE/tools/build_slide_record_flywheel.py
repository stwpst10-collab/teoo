# 여러 집의 기록 플라이휠 장(기록 선순환 장 바로 뒤)
# 한 집의 기록(앞 장) → 여러 집의 기록(이 장). 바퀴: ① 가족이 늘어남 → ② 기록이 쌓임 → ③ 더 정확해짐 → ④ 업체·판매사가 붙음 → ①
# 오른쪽 표: 어디서 생기는 기록(이사·구매·사는 동안)이 무엇에 쓰이나. 숫자·법 문구 없음.
# 양식: ROOMOVE 최종 파일(회색 배경, CJ ONLYONE, 남색·주황, BUSINESS MODEL 라벨, 로고)
# 사용: python build_slide_record_flywheel.py final|work [png경로]
#   final: 열린 'ROOMOVE 최종' 덱, work: 열린 '구글 1513' 덱. 둘 다 기록 선순환 장(RC_src 도형이 있는 장) 바로 뒤.
# 다시 돌리면 이전에 만든 장(FW_src 도형이 있는 장)을 지우고 새로 만든다.
import win32com.client as w, sys, time, math
I = 72.0
FONT = 'CJ ONLYONE'
NAVY = '042455'; SLATE = '627693'; ORANGE = 'FE5900'
BG = 'F0F0F0'; WHITE = 'FFFFFF'; GRAY = '888888'; RULE = 'E6E6E6'; BLACK = '000000'; DARK = '555555'

def rgb(h):
    h = h.lstrip('#'); return int(h[4:6], 16) << 16 | int(h[2:4], 16) << 8 | int(h[0:2], 16)

mode = sys.argv[1]
png = sys.argv[2] if len(sys.argv) > 2 else None
app = w.GetActiveObject('PowerPoint.Application')
pres = {x.Name: x for x in app.Presentations}
key = 'ROOMOVE 최종' if mode == 'final' else '구글 1513'
p = next(x for n, x in pres.items() if key in n)

def has(sl, name): return any(sh.Name == name for sh in sl.Shapes)
for i in range(p.Slides.Count, 0, -1):
    if has(p.Slides(i), 'FW_src'): p.Slides(i).Delete()
anchor = next(p.Slides(i) for i in range(1, p.Slides.Count + 1) if has(p.Slides(i), 'RC_src'))
s = p.Slides.AddSlide(anchor.SlideIndex + 1, anchor.CustomLayout)
for i in range(s.Shapes.Count, 0, -1): s.Shapes(i).Delete()
s.FollowMasterBackground = 0
s.Background.Fill.Solid(); s.Background.Fill.ForeColor.RGB = rgb(BG)
s.DisplayMasterShapes = anchor.DisplayMasterShapes

def box(name, x, y, wd, h, fill=None, line=None, shape=1, lw=1.0, radius=None, dash=False):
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

def seg(name, x1, y1, x2, y2, color=NAVY, arrow=False, wt=2.0):
    l = s.Shapes.AddLine(x1*I, y1*I, x2*I, y2*I); l.Name = name
    l.Line.ForeColor.RGB = rgb(color); l.Line.Weight = wt
    if arrow: l.Line.EndArrowheadStyle = 2; l.Line.EndArrowheadLength = 2; l.Line.EndArrowheadWidth = 2
    return l

def numdot(name, cx, cy, n, d=0.27, size=10.5):
    c = box(name, cx - d/2, cy - d/2, d, d, fill=ORANGE, shape=9)
    txt(name, 0, 0, 0, 0, str(n), size, True, WHITE, align=2, anchor=3, target=c)

# 머리: 라벨 + 로고(기록 선순환 장 로고 복사)
txt('FW_label', 0.42, 0.42, 2.5, 0.2, 'BUSINESS MODEL', 11.4, True, BLACK, anchor=3)
logo = next(sh for sh in anchor.Shapes if sh.Name == 'RC_logo')
logo.Copy(); time.sleep(0.4)
lg = s.Shapes.Paste()(1); lg.Name = 'FW_logo'; lg.Left = logo.Left; lg.Top = logo.Top

# 위 띠: 한 집의 기록(앞 장) → 여러 집의 기록(이 장)
TY = 0.82; TH = 0.36
a = box('FW_one', 0.42, TY, 3.35, TH, fill=WHITE, shape=5, radius=0.5)
txt('FW_one_t', 0.6, TY, 1.1, TH, '한 집의 기록', 11, True, BLACK, anchor=3)
txt('FW_one_d', 1.68, TY, 2.0, TH, '그 집을 다시 챙길 때 씀 (앞 장)', 9.5, False, GRAY, anchor=3)
seg('FW_top_arrow', 3.85, TY + TH/2, 4.35, TY + TH/2, color=ORANGE, arrow=True, wt=2.0)
b = box('FW_many', 4.43, TY, 3.75, TH, fill=NAVY, shape=5, radius=0.5)
txt('FW_many_t', 4.62, TY, 1.25, TH, '여러 집의 기록', 11, True, WHITE, anchor=3)
txt('FW_many_d', 5.85, TY, 2.3, TH, '비슷한 집을 미리 맞힐 때 씀', 9.5, False, 'C9D0DE', anchor=3)

# 바퀴: 타원 고리 + 주황 방향 표시 + 마디 넷 + 가운데
CX, CY, RX, RY = 2.72, 3.1, 1.55, 1.28
box('FW_ring', CX - RX, CY - RY, 2*RX, 2*RY, line=SLATE, shape=9, lw=2.25)
for k, t in enumerate([-24, 24, 156, 204]):
    r = math.radians(t)
    px, py = CX + RX*math.cos(r), CY + RY*math.sin(r)
    dx, dy = -RX*math.sin(r), RY*math.cos(r)   # 시계 방향 접선
    n = math.hypot(dx, dy); ux, uy = dx/n*0.13, dy/n*0.13
    ar = seg(f'FW_dir{k+1}', px - ux, py - uy, px + ux, py + uy, color=ORANGE, arrow=True, wt=3.0)
    ar.Line.EndArrowheadLength = 3; ar.Line.EndArrowheadWidth = 3

hub = box('FW_hub', CX - 0.66, CY - 0.66, 1.32, 1.32, fill=NAVY, shape=9)
txt('FW_hub_t', CX - 0.66, CY - 0.34, 1.32, 0.3, '여러 집의 기록', 11, True, WHITE, align=2, anchor=3)
txt('FW_hub_d', CX - 0.66, CY - 0.02, 1.32, 0.36, '동의받은 기록을\n묶은 통계', 8, False, 'C9D0DE', align=2, anchor=1)

def node(k, cx, cy, wd, title, sub, h=0.58):
    box(f'FW_n{k}', cx - wd/2, cy - h/2, wd, h, fill=WHITE, line=NAVY, shape=5, lw=1.25, radius=0.3)
    numdot(f'FW_n{k}_no', cx - wd/2 + 0.04, cy - h/2 + 0.02, k)
    txt(f'FW_n{k}_t', cx - wd/2, cy - h/2 + 0.07, wd, 0.24, title, 10.5, True, NAVY, align=2, anchor=3)
    txt(f'FW_n{k}_d', cx - wd/2, cy - h/2 + 0.31, wd, 0.2, sub, 8.5, False, DARK, align=2, anchor=3)

node(1, CX, CY - RY, 2.45, '가족이 늘어남', '이사 한 번 → 사는 동안 반복 거래')
node(2, CX + RX, CY, 1.35, '기록이 쌓임', '비슷한 집끼리 묶음')
node(3, CX, CY + RY, 2.45, '더 정확해짐', '추천, 업체 배정, 견적, 교체 시점')
node(4, CX - RX, CY, 1.6, '업체·판매사가 붙음', '가족은 덜 고르고 덜 반품')

# 오른쪽 표: ② 쌓이는 기록 → ③ 정확해지는 일
TX = 5.1; TW = 9.58 - TX
HY = 1.47
numdot('FW_h2_no', TX + 0.82 + 0.13, HY + 0.12, 2, d=0.22, size=8.5)
txt('FW_h2', TX + 0.82 + 0.3, HY, 1.6, 0.24, '쌓이는 기록', 9.5, True, BLACK, anchor=3)
numdot('FW_h3_no', TX + 2.86 + 0.13, HY + 0.12, 3, d=0.22, size=8.5)
txt('FW_h3', TX + 2.86 + 0.3, HY, 1.4, 0.24, '정확해지는 일', 9.5, True, BLACK, anchor=3)
txt('FW_h1', TX + 0.08, HY, 0.66, 0.24, '생기는 때', 8.5, False, GRAY, align=2, anchor=3)

rows = [
    ('구매', '나이대·가족 구성·평형별\n가구·가전 구매 순서', '비슷한 집이 산 것 추천,\n판매사 상품 기획'),
    ('이사', '평형·구조별\n실제 배치 결과', '들어가는지 미리 판정,\n반품 줄임'),
    ('이사', '업체별 소요 시간,\n약속 지킴, 하자 재발', '배정 정확도,\n업체 단가 협상'),
    ('이사', '지역·시기별 이삿날 몰림,\n몇 년마다 이사하나', '업체 일정 미리 확보,\n재이용 시점 예측'),
    ('사는 동안', '단지·연식별 하자,\n가전 모델별 고장·세척 주기', '케어 방문 시기 예측,\n보증 연계 근거'),
    ('사는 동안', '필터·소모품 재구매, 가전 교체,\n계절 가전, 수리 호출', '교체 시점 미리 추천,\n판매사·업체 수요 예측'),
]
tagc = {'이사': NAVY, '구매': SLATE, '사는 동안': ORANGE}
RY0 = 1.78; RH = 0.47; GAP = 0.055
for k, (when, rec, use) in enumerate(rows):
    y = RY0 + k*(RH + GAP)
    box(f'FW_r{k+1}', TX, y, TW, RH, fill=WHITE, shape=5, radius=0.15)
    tg = box(f'FW_r{k+1}_tag', TX + 0.08, y + RH/2 - 0.12, 0.66, 0.24, fill=tagc[when], shape=5, radius=0.5)
    txt(f'FW_r{k+1}_tag', 0, 0, 0, 0, when, 8, True, WHITE, align=2, anchor=3, target=tg)
    txt(f'FW_r{k+1}_rec', TX + 0.84, y, 1.85, RH, rec, 9, True, BLACK, anchor=3)
    seg(f'FW_r{k+1}_ar', TX + 2.66, y + RH/2, TX + 2.8, y + RH/2, color=GRAY, arrow=True, wt=1.0)
    txt(f'FW_r{k+1}_use', TX + 2.86, y, 1.6, RH, use, 9, True, ORANGE, anchor=3)

# 따라 하기 어려운 점 한 줄
MY = 4.93
mc = box('FW_moat_tag', 0.42, MY, 1.42, 0.24, line=NAVY, fill=WHITE, shape=5, lw=1.0, radius=0.5)
txt('FW_moat_tag', 0, 0, 0, 0, '따라 하기 어려운 점', 8.5, True, NAVY, align=2, anchor=3, target=mc)
txt('FW_moat', 1.95, MY, 7.63, 0.24,
    '이사 때만 생기는 기록에, 케어 방문에서 확인한 결과가 이어 붙습니다. 판매나 청소만 하는 곳은 그 결과까지 보기 어렵습니다',
    9.5, True, NAVY, anchor=3)

txt('FW_src', 0.42, 5.27, 9.16, 0.16,
    '자료: 팀 시나리오, MVP 뒤 확인. 여러 집의 기록은 고객이 동의한 기록을 묶은 통계로만 씀',
    8.55, False, GRAY, anchor=3)

p.Save()
print('slide', s.SlideIndex, 'id', s.SlideID, 'count', p.Slides.Count, p.FullName)
if png: s.Export(png.replace('/', chr(92)), 'PNG', 2000, 1125)
