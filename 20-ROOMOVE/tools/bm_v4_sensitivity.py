# -*- coding: utf-8 -*-
"""BM v5 민감도·흑자 조건 계산 (엑셀로 다시 계산해 json으로 저장). 파일 이름은 v4 그대로

2026-12-03 v5: 흑자 조건 4개(확보비·매니저·수수료율·고정 인력), SOM 상한 반영, 반복·커머스 가정 추가

build_bm_3y_v4.py가 만든 사본(xlsx)과 이름표(json)를 받아, 가정을 바꿔 가며 '계산' 시트 값을 읽는다.
원본 엑셀은 건드리지 않는다(사본만 열고 닫음, 이 스크립트가 띄운 Excel만 종료).

사용: python 20-ROOMOVE/tools/bm_v4_sensitivity.py <사본 xlsx> <이름표 json> <출력 json>
"""
import json
import os
import sys
import threading
import time

import win32com.client as w
import win32con
import win32gui
import win32process

path, names_path, out = os.path.abspath(sys.argv[1]), sys.argv[2], sys.argv[3]
M = json.load(open(names_path, encoding='utf-8'))
NAME, YN, R = M['name'], M['yname'], M['R']

xl = w.DispatchEx('Excel.Application')
_, pid = win32process.GetWindowThreadProcessId(xl.Hwnd)
stop = False


def closer():
    while not stop:
        def cb(h, _):
            try:
                if win32process.GetWindowThreadProcessId(h)[1] == pid and win32gui.GetClassName(h) == 'NUIDialog':
                    win32gui.PostMessage(h, win32con.WM_CLOSE, 0, 0)
            except Exception:
                pass
            return True
        win32gui.EnumWindows(cb, None)
        time.sleep(0.5)


threading.Thread(target=closer, daemon=True).start()


def rt(fn):
    for _ in range(240):
        try:
            return fn()
        except Exception:
            time.sleep(0.5)
    raise RuntimeError('excel busy')


EOK = 1e8
YCOL = {'A': 'CDE', 'B': 'FGH'}

try:
    rt(lambda: setattr(xl, 'DisplayAlerts', False))
    wb = rt(lambda: xl.Workbooks.Open(path))
    ga = wb.Worksheets('가정'); pl = wb.Worksheets('계산')

    def calc():
        xl.CalculateFull()

    def getc(key):
        return ga.Range(NAME[key].split('!')[1].replace('$', '')).Value

    def setc(key, v):
        ga.Range(NAME[key].split('!')[1].replace('$', '')).Value = v

    def gety(key, sc='A'):
        return [ga.Range(f'{c}{YN[key]}').Value for c in YCOL[sc]]

    def sety(key, vals, sc='A'):
        for c, v in zip(YCOL[sc], vals):
            ga.Range(f'{c}{YN[key]}').Value = v

    def val(key, sc='A', y=3):
        return pl.Range(f'{YCOL[sc][y - 1]}{R[key]}').Value

    def snap(sc='A'):
        return {'op3': val('op', sc) / EOK, 'rev3': val('rev', sc) / EOK, 'cum3': val('cum', sc) / EOK}

    calc()
    # 전체 값 덤프(두 시나리오 × 3년)
    dump = {k: {'A': [val(k, 'A', y) for y in (1, 2, 3)], 'B': [val(k, 'B', y) for y in (1, 2, 3)]} for k in R}
    base = snap('A')

    # 1) 토네이도: 기본안 3년 차
    T = [
        ('pshare', 'y', '제휴 채널 유입 비중'), ('mgcap', 'y', '매니저 1명 월 처리 건수'),
        ('cs_use', 'c', "'일정 전체 관리' 결제 비율"), ('cs_price', 'c', "'일정 전체 관리' 이용료"),
        ('cpc', 'c', '유료 방문 1회당 광고비'), ('paid', 'y', '자체 유입 중 유료 광고 비중'),
        ('c3', 'c', '일정표 → 업체 예약 전환'), ('vg', 'c', '방문 수 월 성장률'),
        ('cl_take', 'y', '입주청소 수수료율'), ('pt_take', 'y', '부분 시공 수수료율'), ('pt_use', 'c', '부분 시공 이용률'),
        ('ac_use', 'c', '에어컨 설치 이용률'), ('net_fee', 'c', '인터넷 가입 연결 몫'), ('net_use', 'c', '인터넷 가입 연결 이용률'),
        ('mg_conv', 'c', '관리 연결 전환율'), ('mb_price', 'c', '관리 업체 월 멤버십'), ('mvs_price', 'c', '이사 업체 월 구독'),
        ('buy', 'c', '커머스 연결 주문 비율'), ('mg_cost', 'c', '매니저 1명 월 비용'), ('hc_cost', 'c', '고정 인력 1명 월 비용'),
        ('hc', 'y', '고정 인력 수'), ('care_rate', 'c', '설비·하자 보수 재연결 비율'), ('rent_rate', 'c', '렌탈 연결 비율'),
        ('rb_rate', 'c', '커머스 재구매 비율'), ('mg_churn', 'c', '관리 고객 월 이탈률'),
    ]
    tornado = []
    for key, kind, label in T:
        orig = gety(key) if kind == 'y' else getc(key)
        res = []
        for f in (0.8, 1.2):
            if kind == 'y':
                sety(key, [v * f for v in orig])
            else:
                setc(key, orig * f)
            calc(); res.append(val('op') / EOK)
        if kind == 'y':
            sety(key, orig)
        else:
            setc(key, orig)
        tornado.append({'key': key, 'label': label, 'lo': res[0], 'hi': res[1], 'swing': abs(res[1] - res[0]) / 2})
    calc()
    tornado.sort(key=lambda r: -r['swing'])

    # 2) 흑자 조건: 흑자 조건 값(B열)을 기본안에 하나씩 옮김
    groups = [
        ('조건 1. 확보비: 제휴 80%(제휴처 36곳) + 유료 광고 비중 25%', ['pshare', 'partners', 'paid']),
        ('조건 2. 매니저 1명 월 처리 3년 차 80건(자동화 포함)', ['mgcap']),
        ('조건 3. 업체 수수료율: 입주청소 20%(보도 범위 하단), 부분 시공 5%(조사 범위 상단), 2년 차부터', ['cl_take', 'pt_take']),
        ('조건 4. 고정 인력 3년 차까지 4명 유지', ['hc']),
    ]
    conds = [dict(label='기본안', **base, note='지금 근거로 둔 값')]
    for label, keys in groups:
        orig = {k: gety(k) for k in keys}
        for k in keys: sety(k, gety(k, 'B'))
        calc(); conds.append(dict(label=label + '만', **snap('A'), note='나머지는 기본안'))
        for k in keys: sety(k, orig[k])
    calc()
    pair = [('조건 1 + 2', ['pshare', 'partners', 'paid', 'mgcap']), ('조건 1 + 2 + 3', ['pshare', 'partners', 'paid', 'mgcap', 'cl_take', 'pt_take']),
            ('조건 1 + 2 + 4', ['pshare', 'partners', 'paid', 'mgcap', 'hc']), ('조건 2 + 3 + 4', ['mgcap', 'cl_take', 'pt_take', 'hc']),
            ('조건 1 + 3 + 4', ['pshare', 'partners', 'paid', 'cl_take', 'pt_take', 'hc'])]
    for label, keys in pair:
        orig = {k: gety(k) for k in keys}
        for k in keys: sety(k, gety(k, 'B'))
        calc(); conds.append(dict(label=label, **snap('A'), note=''))
        for k in keys: sety(k, orig[k])
    calc()
    conds.append(dict(label='네 조건 모두(= 흑자 조건 시나리오)', **snap('B'), note=''))

    # 3) 격자: 3년 차 제휴 비중 × 매니저 실효 처리 건수
    autos = gety('auto')
    a3 = autos[2]
    o_ps, o_pa, o_mc = gety('pshare'), gety('partners'), gety('mgcap')
    rows_ps = [0.5, 0.7, 0.8]
    cols_cap = [33, 50, 80]
    vals = []
    for ps in rows_ps:
        line = []
        for cap in cols_cap:
            sety('pshare', [o_ps[0], o_ps[1], ps])
            sety('partners', [o_pa[0], o_pa[1], round(24 * ps / 0.5)])
            sety('mgcap', [o_mc[0], o_mc[1], cap * (1 - a3)])
            calc(); line.append(val('op') / EOK)
        vals.append(line)
    sety('pshare', o_ps); sety('partners', o_pa); sety('mgcap', o_mc); calc()
    grid = {'title': '3년 차 영업이익(억): 제휴 채널 비중 × 매니저 1명 월 처리 건수(자동화 포함 실효값). 제휴처 수는 제휴 이사에 비례(이사 건수는 SOM 상한)',
            'corner': '제휴 비중 \\ 매니저 월 처리', 'cols': [f'{c}건' for c in cols_cap], 'rows': [f'{int(p * 100)}%' for p in rows_ps], 'vals': vals}

    rt(lambda: wb.Close(False))
    json.dump({'base_op3': base['op3'], 'base_rev3': base['rev3'], 'tornado': tornado, 'conditions': conds, 'grid': grid, 'dump': dump},
              open(out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print('saved', out)
finally:
    rt(lambda: xl.Quit())
    stop = True
