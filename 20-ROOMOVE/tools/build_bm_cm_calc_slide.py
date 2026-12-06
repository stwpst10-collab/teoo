"""이사 BM 네 가지 → 이사 1건 공헌이익 계산 장(30장 바로 뒤) 만들기 (2026-12-06)

사용자 "우리 이사 BM은 크게 이렇게 있고 거기서 공헌이익을 계산하는 느낌으로", "PPT 장표 새로 하나 만들어 줘, 기존 거 지우지 말고".
- 열린 팀 장표(구글 1513)에 30장(SlideID 327)을 복제해 바로 뒤에 넣고, 복제본의 라벨·자료 자리만 남긴 뒤 새로 그린다.
- 숫자는 모두 템플릿({키|형식})으로 deck_numbers_map.json에 등록(장 키 bm_cm_calc). 이후 값은 sync_bm_deck.py가 엑셀에서 맞춘다.
- 이미 이 장(태그 NUMSLIDE=bm_cm_calc)이 있으면 새로 만들지 않고 멈춘다(--rebuild 일 때만 그 장을 지우고 다시).
"""
import json, os, sys
import sync_deck_numbers as S

sys.stdout.reconfigure(encoding='utf-8')
KEY = 'bm_cm_calc'
SRC_ID = 327


def rgb(h):
    h = h.lstrip('#')
    return int(h[0:2], 16) + int(h[2:4], 16) * 256 + int(h[4:6], 16) * 65536


INK, SUB, CARD, LINE, BLUE = rgb('111113'), rgb('6B6B70'), rgb('F3F3F5'), rgb('D4D4D8'), rgb('3D38F5')
SEG = {'clean': rgb('3D38F5'), 'reno': rgb('5F5BF7'), 'ac': rgb('8E8AFF'), 'cs': rgb('C9C6FF')}  # 30장 받는 돈 막대 색


def add_values(cfg):
    """1년 차 블록 값(엑셀 한눈에 보기 C60:C64, 칸이 생기기 전엔 같은 엑셀 칸으로 대체 계산)."""
    v = cfg['values']
    exprs = {k: v.pop(k) for k in list(v) if 'expr' in v[k]}
    for k, cell, fb, note in [('blk_rev_y1', 'C60', 'move_rpm', '이사 1건 매출 1년 차'),
                              ('blk_cac_y1', 'C62', 'move_rpm*cac_rate', '고객 확보비 1년 차'),
                              ('blk_pay_y1', 'C63', 'move_rpm*pay_rate_move', '거래 비용 1년 차'),
                              ('blk_srv_y1', 'C64', 'move_rpm*srv_rate', '서버·AI 1년 차')]:
        v.setdefault(k, {'sheet': '한눈에 보기', 'cell': cell, 'fallback': fb, 'note': note})
    v.update(exprs)


def snapshot(sl):
    out = []
    for s in S.iter_shapes(sl.Shapes):
        t = S.text_of(s) if s.HasTextFrame and s.TextFrame.HasText else ''
        out.append((s.Id, s.Name, round(s.Left, 1), round(s.Top, 1), round(s.Width, 1), round(s.Height, 1), t))
    return out


def main(rebuild=False):
    cfg = json.load(open(S.MAP_PATH, encoding='utf-8'))
    add_values(cfg)
    vals = S.load_values(cfg)
    pres, opened_here = S.open_deck(cfg)
    src = [x for x in pres.Slides if x.SlideID == SRC_ID][0]
    before = snapshot(src)
    old = [x for x in pres.Slides if S.tag(x, 'NUMSLIDE') == KEY]
    if old:
        if not rebuild:
            print(f'이미 있음: {old[0].SlideIndex}장 (다시 만들려면 --rebuild)')
            return
        old[0].Delete()
    shapes_map = []

    sl = src.Duplicate().Item(1)          # 30장 바로 뒤
    sl.Tags.Delete('NUMSLIDE') if S.tag(sl, 'NUMSLIDE') else None
    sl.Tags.Add('NUMSLIDE', KEY)
    keep_label = keep_src = None
    for s in list(sl.Shapes):
        t = S.text_of(s) if s.HasTextFrame and s.TextFrame.HasText else ''
        if t.startswith('BUSINESS MODEL') and keep_label is None:
            keep_label = s
        elif t.startswith('자료:') and keep_src is None:
            keep_src = s
        else:
            s.Delete()
    for s in (keep_label, keep_src):
        if S.tag(s, 'NUM'):
            s.Tags.Delete('NUM')

    def put(s, name, text, num=False):
        s.Name = name
        if num:
            s.Tags.Add('NUM', name)
            shapes_map.append({'slide': KEY, 'tag': name, 'name': name, 'text': text})
            text = S.render(text, vals)
        s.TextFrame.TextRange.Text = text
        return s

    def box(name, x, y, w, h, text, size=9, bold=False, color=INK, align=1, num=False, anchor=1):
        s = sl.Shapes.AddTextbox(1, x, y, w, h)
        tf = s.TextFrame
        tf.WordWrap = -1
        tf.AutoSize = 0
        tf.MarginLeft = tf.MarginRight = tf.MarginTop = tf.MarginBottom = 0
        tf.VerticalAnchor = anchor
        put(s, name, text, num)
        tr = tf.TextRange
        tr.Font.Name = 'Malgun Gothic'
        tr.Font.Size = size
        tr.Font.Bold = -1 if bold else 0
        tr.Font.Color.RGB = color
        tr.ParagraphFormat.Alignment = align
        tr.ParagraphFormat.SpaceBefore = tr.ParagraphFormat.SpaceAfter = 0
        s.Left, s.Top, s.Width, s.Height = x, y, w, h
        return s

    def rect(name, x, y, w, h, fill):
        s = sl.Shapes.AddShape(1, x, y, w, h)
        s.Name = name
        s.Fill.ForeColor.RGB = fill
        s.Line.Visible = 0
        s.Shadow.Visible = 0
        return s

    def line(name, x1, y, x2, color=LINE, weight=0.75):
        s = sl.Shapes.AddLine(x1, y, x2, y)
        s.Name = name
        s.Line.ForeColor.RGB = color
        s.Line.Weight = weight
        return s

    put(keep_label, 'bmcalc_label', 'BUSINESS MODEL · 이사 1건 공헌이익')
    put(keep_src, 'bmcalc_src', '자료: 당사 추정(BM v5). 업체 수수료는 직거래 이탈 {leak|pct0}% 뺀 값. '
        '고객 확보비 {cac_rate|pct0}%·거래 비용 {pay_rate_move|pct0}%·서버·AI {srv_rate|pct1}%와 AI가 맡는 일은 팀 가정, '
        '회사 전체 비율을 이사 1건에 적용', num=True)
    box('bmcalc_title', 40, 45, 640, 24,
        '이사 1건에서 네 가지로 받고, 비용을 빼면 5년 차에 {blk_cm_y5|man1}만 원이 남습니다', 17, True, num=True)

    # 왼쪽: 이사 BM 네 가지
    box('bmcalc_lhead', 40, 86, 150, 16, '이사 BM 네 가지', 10.5, True)
    box('bmcalc_lnote', 150, 89, 210, 12, '이사 1건당 · 업체 몫은 직거래 이탈 {leak|pct0}% 뺀 값', 7.5, False, SUB, align=3, num=True)
    cards = [
        ('clean', '입주청소', '업체가 냄 · {clean_amt|man0}만 원 × 이용 {clean_use|pct0}% × 수수료 {clean_rate|pct0}%', '{fee_clean|man1}만'),
        ('reno', '부분 시공', '업체가 냄 · {reno_amt|man0}만 원 × 이용 {reno_use|pct0}% × 수수료 {reno_rate|pct0}%', '{fee_reno|man1}만'),
        ('ac', '에어컨 설치', '업체가 냄 · {ac_amt|man0}만 원 × 이용 {ac_use|pct0}% × 수수료 {ac_rate|pct0}%', '{fee_ac|man1}만'),
        ('cs', '매니저 이용료', '고객이 냄 · {cs_price|man0}만 원, {cs_payrate|inv}명 중 1명', '{move_cs|man1}만'),
    ]
    y = 106
    for k, name, formula, amt in cards:
        rect(f'bmcalc_card_{k}', 40, y, 320, 48, CARD)
        rect(f'bmcalc_bar_{k}', 40, y, 5, 48, SEG[k])
        box(f'bmcalc_name_{k}', 56, y + 8, 180, 15, name, 10.5, True)
        box(f'bmcalc_f_{k}', 56, y + 26, 220, 13, formula, 8, False, SUB, num=True)
        box(f'bmcalc_amt_{k}', 260, y + 12, 88, 24, amt, 16, True, align=3, anchor=3, num=True)
        y += 54
    box('bmcalc_lsum', 40, 324, 320, 13,
        '합계 {blk_rev_y5|man1}만 원 = 업체 {move_fee|man1}만 + 고객 {move_cs|man1}만', 8, True, align=3, num=True)

    # 오른쪽: 1건 공헌이익 계산 표
    X0, XC1, XC5, W = 384, 530, 606, 74
    box('bmcalc_rhead', X0, 86, 200, 16, '이사 1건 공헌이익 계산', 10.5, True).Tags.Add('NUMSKIP', '1')
    box('bmcalc_h1', XC1, 108, W, 12, '1년 차', 8, True, SUB, align=3)
    box('bmcalc_h5', XC5, 108, W, 12, '5년 차', 8, True, BLUE, align=3)
    line('bmcalc_ln_head', X0, 124, 680, INK, 1)
    rows = [  # 이름, 라벨, 1년 차, 5년 차, 굵게, 들여쓰기
        ('rev', '받는 돈', '{blk_rev_y1|man1}만', '{blk_rev_y5|man1}만', True, False),
        ('fee', '업체 연결 수수료', '{move_fee|man1}만', '{move_fee|man1}만', False, True),
        ('cs', '매니저 이용료(고객)', '{move_cs|man1}만', '{move_cs|man1}만', False, True),
        ('cac', '고객 확보비 · 매출의 {cac_rate|pct0}%', '−{blk_cac_y1|man1}만', '−{blk_cac_y5|man1}만', False, False),
        ('pay', '거래 비용 · 결제·쿠폰 등 {pay_rate_move|pct0}%', '−{blk_pay_y1|man1}만', '−{blk_pay_y5|man1}만', False, False),
        ('mgr', '매니저 인건비 · AI가 일 {ai_y1|pct0}→{ai_y5|pct0}% 맡음', '−{blk_mgr_y1|man1}만', '−{blk_mgr_y5|man1}만', False, False),
        ('srv', '서버·AI · 매출의 {srv_rate|pct1}%', '−{blk_srv_y1|man1}만', '−{blk_srv_y5|man1}만', False, False),
    ]
    y = 129
    for k, lab, v1, v5, bold, indent in rows:
        has_num = '{' in lab
        box(f'bmcalc_r_{k}', X0 + (10 if indent else 0), y, 150, 14, lab, 8.5 if not indent else 8,
            bold, SUB if indent else INK, num=has_num)
        box(f'bmcalc_v1_{k}', XC1, y, W, 14, v1, 9 if not indent else 8, bold, SUB if indent else INK, align=3, num=True)
        box(f'bmcalc_v5_{k}', XC5, y, W, 14, v5, 9 if not indent else 8, bold, SUB if indent else INK, align=3, num=True)
        y += 20
        if k == 'cs':
            line('bmcalc_ln_rev', X0, y - 3, 680)
    line('bmcalc_ln_cm', X0, y - 2, 680, INK, 1)
    y += 3
    box('bmcalc_r_cm', X0, y, 150, 20, '남는 돈', 11, True, anchor=3)
    box('bmcalc_v1_cm', XC1, y, W, 20, '{blk_cm_y1|man1}만', 13, True, align=3, anchor=3, num=True)
    box('bmcalc_v5_cm', XC5, y, W, 20, '{blk_cm_y5|man1}만', 13, True, BLUE, align=3, anchor=3, num=True)
    y += 24
    box('bmcalc_r_cmr', X0, y, 150, 14, '공헌이익률(남는 돈 ÷ 받는 돈)', 8.5)
    box('bmcalc_v1_cmr', XC1, y, W, 14, '{blk_cmr_y1|pct0}%', 9, True, align=3, num=True)
    box('bmcalc_v5_cmr', XC5, y, W, 14, '{blk_cmr_y5|pct0}%', 9, True, BLUE, align=3, num=True)
    y += 20
    line('bmcalc_ln_end', X0, y, 680)
    box('bmcalc_why', X0, y + 6, 296, 26,
        '이익률이 오르는 이유: AI가 맡는 매니저 일이 {ai_y1|pct0}%에서 {ai_y5|pct0}%로 늘어 '
        '1건 인건비가 {blk_mgr_y1|man1}만 원에서 {blk_mgr_y5|man1}만 원으로 줄어듦', 8, False, INK, num=True)

    # 대응표 등록
    cfg = json.load(open(S.MAP_PATH, encoding='utf-8'))
    cfg['shapes'] = [e for e in cfg['shapes'] if e['slide'] != KEY] + shapes_map
    cfg['slides'][KEY] = {'slide_id': sl.SlideID, 'title': 'BUSINESS MODEL · 이사 1건 공헌이익(31장, 새로 만듦)'}
    add_values(cfg)
    json.dump(cfg, open(S.MAP_PATH, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)

    after = snapshot(src)
    print(f'새 장: {sl.SlideIndex}장 (SlideID {sl.SlideID}), 숫자 도형 {len(shapes_map)}개 등록')
    print('30장 원본 동일:', before == after, f'(30장은 지금 {src.SlideIndex}장)')
    S.com_retry(lambda: pres.Save())
    print('저장함')


if __name__ == '__main__':
    main(rebuild='--rebuild' in sys.argv)
