"""2027 1년 액션 플랜 장(REVENUE PLAN 바로 뒤) 만들기 (2026-12-06)

사용자 "27년 1년 액션 플랜 장표 만들어 줘." + 참고 장표 구도(맨 위 회색 띠 계획 이름, 점선 화살표 타임라인에
1월·6월·12월 동그라미, 가로 트랙 3줄 + 트랙마다 '확인할 숫자' 줄, 트랙 색은 파랑 진하기 3단계).
- 열린 팀 장표(구글 1513)의 REVENUE PLAN 장(SlideID 288)을 복제해 바로 뒤에 넣고, 라벨·자료 자리만 남긴 뒤 새로 그린다.
- 내용은 기존 장·결정 재사용: 36장 1년 차 카드(이사 매니저 출시·제휴처 확보·전환율·1건 처리 시간), 보관 ROADMAP 장
  (MVP 10~15가구 수동·반자동), IR 덱 v3 맥락(심사 전 10명 면담, 1년 차는 이사만·2년 차 커머스·케어),
  BM v5 '측정할 숫자' 탭(업체 5곳씩 면담, 중개사·관리회사 제안, 가격별 결제율), 매니저 이용료 딥리서치(4.9만·9만·14만 원 시험).
- BM 숫자는 템플릿({키|형식})으로 deck_numbers_map.json에 등록(장 키 action_2027). 이후 sync_bm_deck.py가 엑셀에서 맞춘다.
- 이미 이 장(태그 NUMSLIDE=action_2027)이 있으면 멈춘다(--rebuild 일 때만 그 장을 지우고 같은 자리에 다시).
"""
import json, sys
import sync_deck_numbers as S

sys.stdout.reconfigure(encoding='utf-8')
KEY = 'action_2027'
SRC_ID = 288   # REVENUE PLAN


def rgb(h):
    h = h.lstrip('#')
    return int(h[0:2], 16) + int(h[2:4], 16) * 256 + int(h[4:6], 16) * 65536


INK, SUB, MUTE, CARD, LINE, BLUE, WHITE = (rgb(x) for x in
                                          ('111113', '6B6B70', '9A9AA1', 'F3F3F5', 'D4D4D8', '3D38F5', 'FFFFFF'))
TRACK = [rgb('3D38F5'), rgb('8E8AFF'), rgb('D9D7FF')]       # 진하기 3단계
TRACK_TXT = [WHITE, WHITE, INK]

X0, X1 = 150, 679            # 시기 칸 영역
QW = (X1 - X0) / 4


def mx(m):                  # m월 가운데 x
    return X0 + (m - 0.5) * (X1 - X0) / 12


TRACKS = [
    ('제품', '앱, 두 집 스캔,\n일정 자동 조율',
     ['기획, MVP 준비', 'MVP\n수동·반자동 운영', '베타 → 정식 출시', '운영 고도화'],
     ['', '✓ 1건 처리 시간', '', '✓ AI가 매니저 일 {ai_y1|pct0}% 덜기']),
    ('업체 제휴', '입주청소, 부분 시공,\n이사 업체',
     ['업체 5곳씩 면담', 'MVP 권역 업체와\n첫 거래', '출시 권역\n제휴처 확보', '중개사·관리회사\n제휴 제안'],
     ['', '✓ 평균 수수료 {avg_rate|pct1}% 수락', '', '✓ 제휴로 온 고객 비중']),
    ('고객 확보', '수도권 한 권역',
     ['이사 가구 10명 면담\nMVP 가구 모집', 'MVP 10~15가구', '출시\n광고·제휴 유입 시작', '제휴 채널로\n건수 확대'],
     ['✓ 가족이 따로 연락한 업체 수', '✓ 전환율, 이용료 결제율\n(4.9만·{cs_price|man0}만·14만 원 시험)',
      '✓ 1건 공헌이익 0원 초과', '✓ 연 이사 {moves_y1|cnt}건, 매출 {rev_y1|eok} 원']),
]
MARKS = [(1, '1월', 'MVP 준비'), (6, '6월', 'MVP 결과로 출시 결정'), (12, '12월', '2년 차 커머스·케어 준비')]


def main(rebuild=False):
    cfg = json.load(open(S.MAP_PATH, encoding='utf-8'))
    vals = S.load_values(cfg)
    pres, opened_here = S.open_deck(cfg)
    src = [x for x in pres.Slides if x.SlideID == SRC_ID][0]
    old = [x for x in pres.Slides if S.tag(x, 'NUMSLIDE') == KEY]
    if old:
        if not rebuild:
            print(f'이미 있음: {old[0].SlideIndex}장 (다시 만들려면 --rebuild)')
            return
        old[0].Delete()
    shapes_map = []

    sl = src.Duplicate().Item(1)          # REVENUE PLAN 바로 뒤
    if S.tag(sl, 'NUMSLIDE'):
        sl.Tags.Delete('NUMSLIDE')
    sl.Tags.Add('NUMSLIDE', KEY)
    keep_label = keep_src = None
    for s in list(sl.Shapes):
        t = S.text_of(s) if s.HasTextFrame and s.TextFrame.HasText else ''
        if t.startswith('REVENUE PLAN') and keep_label is None:
            keep_label = s
        elif t.startswith('자료:') and keep_src is None:
            keep_src = s
        else:
            s.Delete()
    for s in (keep_label, keep_src):
        if S.tag(s, 'NUM'):
            s.Tags.Delete('NUM')

    def put(s, name, text, num=False, skip=False):
        s.Name = name
        if num:
            s.Tags.Add('NUM', name)
            shapes_map.append({'slide': KEY, 'tag': name, 'name': name, 'text': text.replace('\n', '\r')})
            text = S.render(text, vals)
        if skip:
            s.Tags.Add('NUMSKIP', '1')
        s.TextFrame.TextRange.Text = text.replace('\n', '\r')
        s.TextFrame.TextRange.LanguageID = 1042
        return s

    def style(s, size, bold, color, align, anchor):
        tf = s.TextFrame
        tf.WordWrap = -1
        tf.AutoSize = 0
        tf.MarginLeft = tf.MarginRight = tf.MarginTop = tf.MarginBottom = 0
        tf.VerticalAnchor = anchor
        tr = tf.TextRange
        tr.Font.Name = 'Malgun Gothic'
        tr.Font.Size = size
        tr.Font.Bold = -1 if bold else 0
        tr.Font.Color.RGB = color
        tr.ParagraphFormat.Alignment = align
        tr.ParagraphFormat.SpaceBefore = tr.ParagraphFormat.SpaceAfter = 0

    def box(name, x, y, w, h, text, size=9, bold=False, color=INK, align=1, anchor=1, num=False, skip=False):
        s = sl.Shapes.AddTextbox(1, x, y, w, h)
        put(s, name, text, num, skip)
        style(s, size, bold, color, align, anchor)
        s.Left, s.Top, s.Width, s.Height = x, y, w, h
        return s

    def shape(name, kind, x, y, w, h, fill, line=None, text=None, size=9, bold=False, color=INK,
              num=False, skip=False, radius=None):
        s = sl.Shapes.AddShape(kind, x, y, w, h)
        s.Name = name
        s.Fill.ForeColor.RGB = fill
        s.Shadow.Visible = 0
        if line is None:
            s.Line.Visible = 0
        else:
            s.Line.ForeColor.RGB = line
            s.Line.Weight = 1
        if radius is not None:
            s.Adjustments.SetItem(1, radius)
        if text is not None:
            put(s, name, text, num, skip)
            style(s, size, bold, color, 2, 3)
            s.TextFrame.MarginLeft = s.TextFrame.MarginRight = 3
        return s

    def line(name, x1, y1, x2, y2, color=LINE, weight=0.75, dash=None, arrow=False):
        s = sl.Shapes.AddLine(x1, y1, x2, y2)
        s.Name = name
        s.Line.ForeColor.RGB = color
        s.Line.Weight = weight
        if dash:
            s.Line.DashStyle = dash
        if arrow:
            s.Line.EndArrowheadStyle = 2
        return s

    put(keep_label, 'ap_label', 'ACTION PLAN · 2027')
    put(keep_src, 'ap_src', '자료: 당사 추정(BM v5 1년 차). 분기별 건수는 BM에 없어 적지 않았습니다. '
        '가격 시험안은 팀 안(매니저 이용료 딥리서치 2026-12-06)')

    # 맨 위 회색 띠: 계획 이름
    shape('ap_band', 1, 41, 44, 638, 30, CARD)
    box('ap_band_t', 54, 44, 400, 30, '2027 이사 매니저 출시 계획', 15, True, INK, 1, 3)
    box('ap_band_r', 430, 44, 236, 30, '상반기 MVP, 하반기 출시', 10, True, BLUE, 3, 3)

    # 점선 화살표 타임라인 + 1월·6월·12월
    TY = 96
    line('ap_tl', X0, TY, X1, TY, MUTE, 1.25, dash=3, arrow=True)
    for m, mon, what in MARKS:
        x = mx(m)
        last = m == 12
        shape(f'ap_dot_{m}', 9, x - 6, TY - 6, 12, 12, BLUE if last else WHITE, line=BLUE)
        box(f'ap_mon_{m}', x - 60, TY - 24, 120, 13, mon, 9.5, True, INK, 2)
        if last:   # 오른쪽 여백을 넘지 않게 오른쪽 끝 맞춤
            box(f'ap_what_{m}', X1 - 160, TY + 9, 160, 12, what, 8, False, SUB, 3)
        else:
            box(f'ap_what_{m}', x - 70, TY + 9, 140, 12, what, 8, False, SUB, 2)
    for q in range(4):
        box(f'ap_q{q + 1}', X0 + q * QW, 120, QW, 11, f'{q * 3 + 1}~{q * 3 + 3}월', 7.5, False, MUTE, 2)

    # 트랙 3줄
    BAND_H, CHK_H, GAP, Y0 = 44, 26, 6, 134
    for i, (name, sub, stages, checks) in enumerate(TRACKS):
        y = Y0 + i * (BAND_H + CHK_H + GAP)
        shape(f'ap_t{i}_name', 1, 41, y, 101, BAND_H, TRACK[i])
        box(f'ap_t{i}_n', 49, y + 6, 90, 16, name, 12, True, TRACK_TXT[i])
        box(f'ap_t{i}_s', 49, y + 24, 92, 18, sub, 7, False, TRACK_TXT[i])
        shape(f'ap_t{i}_bg', 1, X0, y, X1 - X0, BAND_H, CARD)
        for q, st in enumerate(stages):
            shape(f'ap_t{i}_q{q + 1}', 5, X0 + q * QW + 5, y + 6, QW - 10, BAND_H - 12, TRACK[i],
                  text=st, size=9.5, bold=True, color=TRACK_TXT[i], skip=('10' in st), radius=0.5)
            if q < 3:
                arr = shape(f'ap_t{i}_a{q + 1}', 33, X0 + (q + 1) * QW - 4, y + BAND_H / 2 - 4, 8, 8, MUTE)
        # 확인할 숫자 줄
        box(f'ap_t{i}_chk', 49, y + BAND_H + 4, 92, 12, '확인할 숫자', 7.5, True, BLUE)
        for q, c in enumerate(checks):
            if not c:
                continue
            box(f'ap_t{i}_c{q + 1}', X0 + q * QW + 6, y + BAND_H + 4, QW - 10, CHK_H - 4, c, 8, False, INK,
                num='{' in c, skip='{' not in c)   # 지표 이름(1건 처리 시간 등)은 BM 숫자 아님
        line(f'ap_t{i}_ln', 41, y + BAND_H + CHK_H, X1, y + BAND_H + CHK_H, LINE, 0.5)
    for q in range(1, 4):   # 시기 칸 세로선
        x = X0 + q * QW
        line(f'ap_v{q}', x, 128, x, Y0 + 3 * (BAND_H + CHK_H + GAP) - GAP, LINE, 0.5, dash=4)

    # 대응표 등록
    cfg = json.load(open(S.MAP_PATH, encoding='utf-8'))
    cfg['shapes'] = [e for e in cfg['shapes'] if e['slide'] != KEY] + shapes_map
    cfg['slides'][KEY] = {'slide_id': sl.SlideID, 'title': 'ACTION PLAN · 2027(REVENUE PLAN 바로 뒤, 새로 만듦)',
                          'match': 'ACTION PLAN · 2027'}
    json.dump(cfg, open(S.MAP_PATH, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print(f'새 장: {sl.SlideIndex}장 (SlideID {sl.SlideID}), 숫자 도형 {len(shapes_map)}개 등록')
    S.com_retry(lambda: pres.Save())
    print('저장함')


if __name__ == '__main__':
    main(rebuild='--rebuild' in sys.argv)
