# -*- coding: utf-8 -*-
"""ROOMOVE 3개년 BM 간단판 (2026-11-29)

상세판 v4(가정 90여 개)를 큰 가정 틀로 줄인 한 장짜리 엑셀.
  영업이익 = 이사 고객 수 × (1건 매출 − 1건 확보 비용 − 1건 처리 비용 − 결제·변동비) − 고정비 + 기타 반복 매출의 이익 + 정기 케어 이익
2026-11-29 수정(사용자 지시): 커머스는 2년 차부터(1년 차 구매 비율 0%), 정기 케어 서비스(연 1회형 관리 묶음)도 2년 차부터.
  정기 케어 근거: 리서치/확장/정기 홈서비스 근거 2026-11-29.md 7절
틀: 리서치/시뮬레이션/ROOMOVE 큰 가정 5개 2026-11-29.md

처음 값은 상세판 v4에 저장된 기본안 값(data_only)에서 환산한다. v4를 고쳐 저장한 뒤 다시 돌리면 처음 값이 따라온다.
사용: python 20-ROOMOVE/tools/build_bm_simple.py [v4 xlsx] [출력 xlsx]
그다음 엑셀 재계산·창 표시 저장: python 20-ROOMOVE/tools/build_bm_simple.py --finalize <출력 xlsx>
"""
import os
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.join(HERE, '..', '산출물')
V4 = os.path.join(OUT_DIR, 'ROOMOVE 3개년 BM 2026-11-29 v4.xlsx')
OUT = os.path.join(OUT_DIR, 'ROOMOVE 3개년 BM 간단판 2026-11-29.xlsx')
EOK = 100000000
# 정기 케어 처음 값: 연 1회형 관리 묶음(근거 문서 7절)
REG_DEFAULT = dict(conv=0.10, fee=round((100000 * 2 + 120000 * 0.5 + 30000 * 3) * 0.10), opex=3000 * 5.5, ret=0.797)

YELLOW = PatternFill('solid', fgColor='FFF2CC')
HDR_FILL = PatternFill('solid', fgColor='D9D9D9')
SEC_FILL = PatternFill('solid', fgColor='F2F2F2')
KEY_FILL = PatternFill('solid', fgColor='DDEBF7')
BOLD = Font(bold=True)
TITLE = Font(bold=True, size=14)
GREY = Font(color='595959', size=9)
THIN = Side(style='thin', color='BFBFBF')
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
F_WON = '#,##0;(#,##0);"-"'
F_EOK = '#,##0.00;(#,##0.00);"-"'
F_PCT = '0.0%;(0.0%);"-"'
F_CNT = '#,##0;(#,##0);"-"'
F_PCT2 = '0.00%;(0.00%);"-"'


# ---------------- v4에서 기본안 값 읽기
def read_v4(path):
    wb = load_workbook(path, data_only=True)
    calc, ga = wb['계산'], wb['가정']
    if calc['K5'].value not in (None, '기본'):
        print('주의: v4가 보수안 선택 상태로 저장됨. 기본안 열(F:H)을 그대로 읽음')
    c = {}
    for r in range(5, 200):  # 첫 블록(선택 확장 축)만
        lab = calc.cell(row=r, column=2).value
        if lab and lab not in c:
            c[lab] = [calc.cell(row=r, column=k).value or 0 for k in (6, 7, 8)]
    g, gy = {}, {}
    for r in range(5, 200):
        lab = ga.cell(row=r, column=1).value
        if lab and lab not in g:
            g[lab] = ga.cell(row=r, column=3).value
            gy[lab] = [ga.cell(row=r, column=k).value for k in (6, 7, 8)]  # 기본 1~3년 차
    axis = g['3년 확장 축']
    return c, g, gy, axis


def derive(c, g, gy):
    mv = c['MOVE 이사 프로젝트(제휴 채널 포함)']
    svc = c['이사 1건: 서비스·이사 연결(이탈 반영)'][0]
    buy = g['[이사] 커머스 구매 가구 비율']
    basket = gy['[이사] 커머스 구매 목록(구매 가구 1곳)']
    ctk = c['적용 커머스 수수료율']
    pgr = c['적용 PG 수수료율(그해 결제액 구간)']
    cac = c['이사 1건 유입비(광고 + 제휴처 확보)']
    mgu = c['매니저비(이사 1건 기준)']
    vcase = g['프로젝트 1건 운영 변동비(알림톡·통화)']
    vrate = g['정산·분쟁 충당(매출 대비)']
    fix = c['고정비(인력·서버·초기 개발)']
    care, rb = c['CARE 욕실·설비 보수 프로젝트'], c['기존 고객 재구매(지난해까지 고객 × 비율)']
    etc_rev = [a + b + d for a, b, d in zip(c['① 중개 수수료: CARE 보수 공사'], c['② 커머스 수수료: 기존 고객 재구매'],
                                            c['③ 제휴처 이용료(B2B)'])]
    rb_basket = g['[재구매] 1회 구매 목록']
    lvcac = c['거주 중 신규 고객 유입비']
    # 기타 매출(CARE·재구매·제휴처)에 드는 직접비: CARE 신규 고객 광고 + 재구매 결제 수수료 + 건당 운영비
    etc_cost = [lv + r * rb_basket * p + (ca + r) * vcase for lv, r, p, ca in zip(lvcac, rb, pgr, care)]
    etc_rate = round(sum(etc_cost) / sum(etc_rev), 2) if sum(etc_rev) else 0
    return dict(
        mv=[round(x) for x in mv], svc=round(svc), buy=buy, basket=basket, ctk=ctk, pgr=pgr,
        cac=[round(x) for x in cac], proc=[round(m + vcase) for m in mgu], vrate=vrate,
        fix=[round(x / EOK, 3) for x in fix], etc=[round(x / EOK, 3) for x in etc_rev], etc_rate=etc_rate,
        etc_cost_raw=etc_cost, etc_rev_raw=etc_rev,
        v4_rev=[x / EOK for x in c['매출 합계']], v4_op=[x / EOK for x in c['영업손익']],
        v4_u0=c['MOVE 1건 공헌이익(유입비 빼기 전)'], v4_u=c['MOVE 1건 공헌이익'])


def won(x):
    return f'{x:,.0f}'


def build(v4_path, out):
    c, g, gy, axis = read_v4(v4_path)
    d = derive(c, g, gy)
    G = lambda k: g[k]
    svc_txt = (f"v4: 입주청소 {G('[이사] 입주청소 이용률'):.0%}(이용률)×{won(G('[이사] 입주청소 1건 거래액(32평)'))}원×{G('[이사] 입주청소 수수료율'):.0%}(수수료)"  # 괄호 표기는 사용자가 엑셀에서 직접 고친 것(2026-11-29)
               f" + 부분시공 {G('[이사] 부분시공 이용률'):.0%}×{won(G('[이사] 부분시공 1건 거래액'))}원×{G('부분시공·보수 수수료율(이사·CARE 공통)'):.0%}"
               f" + 이사 제휴 {G('[이사] 이사 업체 연결 이용률'):.0%}×{won(G('[이사] 이사 제휴 정액(건당, 성과 수수료 아님)'))}원"
               f", 직거래 이탈 {G('직거래 이탈(서비스 수수료 중 못 받는 비율)'):.0%} 뺌. "
               "법 검토 필요: 개정 화물법상 이사 건당 6만 원은 허가 없이 못 받음, 월 제휴비로 바꾸면 건당 3만 원 → 1건 약 7.3만 원")
    paid, cpc = G('자체 유입 중 유료 광고 비중'), G('유료 방문 1회당 광고비')
    conv = G('방문 → 회원가입') * G('회원가입 → 공간 계획 생성') * G('공간 계획 → 거래 프로젝트')
    INPUTS = [
        # (키, 입력, 단위, 값: 숫자 하나 또는 [1,2,3년 차], 형식, 근거 성격, 근거 한 줄)
        ('n', '이사 고객 수(연)', '건', d['mv'], F_CNT, '팀 추정',
         f"v4: 방문 월 {G('방문 수 월 성장률'):.0%} 성장(상한 월 {won(G('월 방문 수 상한'))}회) × 가입 {G('방문 → 회원가입'):.0%} × 계획 {G('회원가입 → 공간 계획 생성'):.0%} × 거래 {G('공간 계획 → 거래 프로젝트'):.0%}, 2·3년 차는 제휴 채널 30·50% 더함"),
        ('svc', '이사 1건 서비스 중개 수수료(청소·부분시공·이사 제휴)', '원', d['svc'], F_WON, '업체 자료 + 팀 추정', svc_txt),
        ('buy', '커머스 구매 비율(이사 고객 중)', '%', [0, d['buy'], d['buy']], F_PCT, '해외 설문 참고',
         f"커머스는 2년 차부터(사용자 지시 2026-11-29): 1년 차 0%로 두어 1년 차 커머스 매출 0. 2·3년 차는 v4 {d['buy']:.0%}. 미국 이사 1년 안 가구·장식 구매 47%(Porch 설문). MVP 실거래로 측정"),
        ('basket', '커머스 구매 금액(구매 가구 1곳)', '원', d['basket'], F_WON, '팀 추정',
         'v4 그대로. 덱 19장 예시 74만 원 → 가구·가전 포함 확대. 오늘의집 무빙패스 적립 구간 100만~1,000만 원(언론)'),
        ('ctk', '커머스 수수료율(판매자가 내는 비율)', '%', d['ctk'], F_PCT, '공식·업체 자료',
         'v4 그대로. 1년 차 제휴 3%(아마존 제휴) → 입점 판매 6%(스마트스토어 3~6%) → 10%(공정위 온라인몰 평균 실질 10.0%)'),
        ('pgr', '결제 수수료율(구매 금액 대비, 우리가 결제 받을 때)', '%', d['pgr'], F_PCT2, '업체 자료',
         'v4 자동 구간값. 1년 차는 판매자 몰 결제라 0, 2년 차 연 결제 5억~10억 구간 2.48%, 3년 차 30억 초과 3.3%(스마트스토어 수수료표). 실수령률 = 수수료율 − 이 값'),
        ('cac', '이사 1건 확보 비용(광고·제휴)', '원', d['cac'], F_WON, '팀 추정',
         f"v4: 클릭당 {won(cpc)}원 × 유료 {paid:.0%} ÷ 전환율 {conv:.1%} = 1건 {won(cpc * paid / conv)}원(1년 차), 2·3년 차는 제휴 채널(광고비 없음)·제휴처 확보비가 섞여 낮아짐"),
        ('proc', '이사 1건 처리 비용(매니저·운영)', '원', d['proc'], F_WON, '팀 추정',
         f"v4: 자동화율 100%라 매니저비 0원 + 건당 운영비(알림톡·통화) {won(G('프로젝트 1건 운영 변동비(알림톡·통화)'))}원. 자동화 0%면 매니저 1명 월 {won(G('매니저 1명 월 비용(부담 포함)'))}원 ÷ {G('매니저 1명 월 처리 건수(자동화 0%)'):.0f}건 = 11.5만 원"),
        ('vrate', '운영 변동비(매출 대비: 정산·분쟁 충당)', '%', d['vrate'], F_PCT, '팀 추정',
         'v4 그대로(파손·추가 요금 분쟁, 환불·정산 오차). 건당 운영비는 해마다 비율이 달라져 처리 비용 줄에 넣음'),
        ('fix', '고정비(연)', '억 원', d['fix'], F_EOK, '팀 추정',
         f"v4: 고정 인력 0명 + 서버·법무·사무·AI 월 {won(G('서버,법무,사무,AI구독 등 월 고정비'))}원 × 12 + 1년 차 초기 개발 {won(G('초기 개발비(1년차 한 번)'))}원. 인력을 1명 넣으면 연 0.66억 늘어남"),
        ('etc', '기타 반복 매출(재구매·CARE·제휴처 이용료)', '억 원', d['etc'], F_EOK, '팀 추정',
         'v4: 기존 고객 재구매(지난해까지 고객 20% × 74만 원 × 커머스 수수료) + CARE 보수(3년 차 이사의 10% × 480만 원 × 3%). 제휴처 이용료는 v4에서 꺼 둠(0)'),
        ('etc_rate', '기타 반복 매출에 드는 비용(그 매출 대비)', '%', d['etc_rate'], F_PCT, '팀 추정',
         'v4: CARE 신규 고객 광고비 + 재구매 결제 수수료 + 건당 운영비 ÷ 기타 매출(2·3년 차 합으로 환산)'),
    ]
    REG = REG_DEFAULT
    REG_INPUTS = [
        ('rconv', '정기 케어 전환율(지난해까지 이사 고객 중 아직 안 쓴 사람이 그해 시작)', '%', REG['conv'], F_PCT, '팀 추정',
         '근거 문서 7절 추천 10%(범위 5~20%). 국내·해외 근거 없음, 단건이라 시작 문턱이 낮다고 봄. 정기 청소로 바꾸려면 5%'),
        ('rfee', '정기 케어 고객 1명 연 수수료 매출', '원', REG['fee'], F_WON, '업체 자료 + 팀 추정',
         '연 1회형 관리 묶음: (에어컨 10만 원 × 2대 + 세탁기 12만 원 × 0.5회 + 방역 3만 원 × 3회) = 연 35만 원(연 5.5회, 1회 평균 약 6만3,600원) × 수수료 10%. 정기 청소로 바꾸려면 172,512(5만9,900원 × 24회 × 15% × (1 − 직거래 이탈 20%))'),
        ('ropex', '정기 케어 고객 1명 연 운영비', '원', REG['opex'], F_WON, '팀 추정',
         '방문 건당 운영비(알림톡·통화) 3,000원 × 연 5.5회. 방문 원가는 업체가 짐(연결 방식). 정기 청소로 바꾸려면 72,000(3,000원 × 24회)'),
        ('rret', '정기 케어 연 유지율', '%', REG['ret'], F_PCT, '공시(해외)',
         'Frontdoor 연 유지율 79.7%(공시, 미국 주택 보증). 정기 청소로 바꾸려면 61.3%(월 이탈 4% → 0.96^12)'),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = '한눈에'
    ws.sheet_view.showGridLines = False
    ws['A1'] = 'ROOMOVE 3개년 BM 간단판'; ws['A1'].font = TITLE
    ws['A2'] = '사용법 1. 노란 칸만 바꾸세요. 아래 결과와 차트가 따라 바뀝니다(나머지 칸은 모두 수식).'
    ws['A3'] = ('사용법 2. 처음 값은 상세판 v4 기본안(확장 축 "' + str(axis) + '")에서 옮긴 값이며, 근거는 각 줄 오른쪽에 있습니다. '
                '세부 계산은 상세판 v4를 보세요.')
    for a in ('A2', 'A3'): ws[a].font = Font(color='1F3864')

    def head(r, labels):
        for i, v in enumerate(labels):
            cell = ws.cell(row=r, column=1 + i, value=v)
            cell.font = BOLD; cell.fill = HDR_FILL; cell.border = BOX
            cell.alignment = Alignment(horizontal='center', vertical='center')

    r = 5
    ws.cell(row=r, column=1, value='입력 (노란 칸)').font = Font(bold=True, size=12)
    r += 1
    head(r, ['#', '입력', '단위', '1년 차', '2년 차', '3년 차', '근거 성격', '근거(상세판 v4에서 환산)'])
    r += 1
    A = {}  # 키 → (1·2·3년 차 셀 주소)
    ALL = INPUTS + [None] + REG_INPUTS
    i = 0
    for it in ALL:
        if it is None:  # 정기 케어 소제목 줄
            ws.cell(row=r, column=2, value='정기 케어 서비스(2년 차부터, 연 1회형 관리 묶음: 에어컨·세탁기 세척, 방역)').font = BOLD
            for cc in range(1, 9): ws.cell(row=r, column=cc).fill = SEC_FILL
            ws.cell(row=r, column=8, value='계산 방식은 근거 시트. 1년 차는 지난해 이사 고객이 없어 0').font = GREY
            r += 1
            continue
        k, lab, unit, val, fmt, kind, src = it
        i += 1
        ws.cell(row=r, column=1, value=i).alignment = Alignment(horizontal='center')
        ws.cell(row=r, column=2, value=lab)
        ws.cell(row=r, column=3, value=unit).alignment = Alignment(horizontal='center')
        if isinstance(val, list):
            for y in range(3):
                cell = ws.cell(row=r, column=4 + y, value=val[y])
                cell.fill = YELLOW; cell.number_format = fmt
            A[k] = [f'{col}{r}' for col in 'DEF']
        else:
            cell = ws.cell(row=r, column=4, value=val)
            cell.fill = YELLOW; cell.number_format = fmt
            cell.alignment = Alignment(horizontal='center')
            ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
            A[k] = [f'$D${r}'] * 3
        ws.cell(row=r, column=7, value=kind).font = GREY
        ws.cell(row=r, column=8, value=src).font = GREY
        for cc in range(1, 9): ws.cell(row=r, column=cc).border = BOX
        r += 1

    # ---------------- 결과
    r += 1
    ws.cell(row=r, column=1, value='결과 (수식, 고치지 마세요)').font = Font(bold=True, size=12)
    r += 1
    head(r, ['', '항목', '단위', '1년 차', '2년 차', '3년 차', '', '계산'])
    r += 1
    RES = {}

    def row(key, lab, unit, fn, fmt, note='', style=''):
        nonlocal r
        RES[key] = [f'{col}{r}' for col in 'DEF']
        ws.cell(row=r, column=2, value=lab)
        ws.cell(row=r, column=3, value=unit).alignment = Alignment(horizontal='center')
        for y in range(3):
            cell = ws.cell(row=r, column=4 + y, value=fn(y))
            cell.number_format = fmt
        ws.cell(row=r, column=8, value=note).font = GREY
        for cc in range(1, 9):
            cell = ws.cell(row=r, column=cc)
            cell.border = BOX
            if 'b' in style: cell.font = BOLD if cc != 8 else GREY
            if 'k' in style: cell.fill = KEY_FILL
        if 'i' in style: ws.cell(row=r, column=2).alignment = Alignment(indent=1)
        r += 1

    def sec(lab):
        nonlocal r
        ws.cell(row=r, column=2, value=lab).font = BOLD
        for cc in range(1, 9): ws.cell(row=r, column=cc).fill = SEC_FILL
        r += 1

    a = lambda k, y: A[k][y]
    x = lambda k, y: RES[k][y]
    sec('이사 1건')
    row('u_com', '커머스 수수료', '원', lambda y: f"={a('buy', y)}*{a('basket', y)}*{a('ctk', y)}", F_WON, '구매 비율 × 구매 금액 × 수수료율', 'i')
    row('u_rev', '이사 1건 매출(중개 + 커머스)', '원', lambda y: f"={a('svc', y)}+{x('u_com', y)}", F_WON, '', 'b')
    row('u_pg', '결제 수수료', '원', lambda y: f"={a('buy', y)}*{a('basket', y)}*{a('pgr', y)}", F_WON, '구매 비율 × 구매 금액 × 결제 수수료율', 'i')
    row('u_var', '운영 변동비', '원', lambda y: f"={x('u_rev', y)}*{a('vrate', y)}", F_WON, '1건 매출 × 변동비율', 'i')
    row('u_proc', '처리 비용', '원', lambda y: f"={a('proc', y)}", F_WON, '', 'i')
    row('u0', '1건 공헌이익 ① 확보 비용 빼기 전', '원', lambda y: f"={x('u_rev', y)}-{x('u_pg', y)}-{x('u_var', y)}-{x('u_proc', y)}", F_WON, '매출 − 결제 수수료 − 변동비 − 처리 비용. 0보다 커야 사업이 됨', 'b')
    row('u1', '1건 공헌이익 ② 확보 비용 뺀 뒤', '원', lambda y: f"={x('u0', y)}-{a('cac', y)}", F_WON, '① − 1건 확보 비용. 0보다 커야 고객이 늘수록 이익', 'b k')
    sec('정기 케어 고객')
    row('reg_pool', '제안 대상(지난해까지 이사 고객 중 아직 안 쓴 사람)', '명',
        lambda y: '=0' if y == 0 else f"={x('reg_pool', y - 1)}*(1-{a('rconv', y - 1)})+{a('n', y - 1)}", F_CNT,
        '지난해 대상 × (1 − 전환율) + 지난해 이사 고객 수', 'i')
    row('reg_new', '그해 새로 시작', '명', lambda y: f"={x('reg_pool', y)}*{a('rconv', y)}", F_CNT, '제안 대상 × 전환율', 'i')
    row('reg_n', '정기 케어 고객 수', '명',
        lambda y: f"={x('reg_new', y)}" if y == 0 else f"={x('reg_n', y - 1)}*{a('rret', y)}+{x('reg_new', y)}", F_CNT,
        '지난해 정기 고객 × 유지율 + 그해 새로 시작', 'b')
    sec('한 해 손익 (억 원)')
    row('r_mv', '이사 매출', '억 원', lambda y: f"={a('n', y)}*{x('u_rev', y)}/{EOK}", F_EOK, '이사 고객 수 × 1건 매출', 'i')
    row('r_etc', '기타 반복 매출', '억 원', lambda y: f"={a('etc', y)}", F_EOK, '재구매·CARE·제휴처 이용료(정기 케어는 들어 있지 않음)', 'i')
    row('r_reg', '정기 케어 매출', '억 원', lambda y: f"={x('reg_n', y)}*{a('rfee', y)}/{EOK}", F_EOK, '정기 케어 고객 수 × 1명 연 수수료', 'i')
    row('rev', '매출', '억 원', lambda y: f"={x('r_mv', y)}+{x('r_etc', y)}+{x('r_reg', y)}", F_EOK, '판매 대금이 아니라 수수료만 매출', 'b k')
    row('c_cac', '확보 비용', '억 원', lambda y: f"={a('n', y)}*{a('cac', y)}/{EOK}", F_EOK, '고객 수 × 1건 확보 비용', 'i')
    row('c_proc', '처리 비용', '억 원', lambda y: f"={a('n', y)}*{a('proc', y)}/{EOK}", F_EOK, '고객 수 × 1건 처리 비용', 'i')
    row('c_pg', '결제 수수료', '억 원', lambda y: f"={a('n', y)}*{x('u_pg', y)}/{EOK}", F_EOK, '고객 수 × 1건 결제 수수료', 'i')
    row('c_var', '운영 변동비', '억 원', lambda y: f"={x('rev', y)}*{a('vrate', y)}", F_EOK, '매출 × 변동비율(기타 매출 포함)', 'i')
    row('c_etc', '기타 매출 비용', '억 원', lambda y: f"={a('etc', y)}*{a('etc_rate', y)}", F_EOK, '기타 반복 매출 × 비용률', 'i')
    row('c_reg', '정기 케어 운영비', '억 원', lambda y: f"={x('reg_n', y)}*{a('ropex', y)}/{EOK}", F_EOK, '정기 케어 고객 수 × 1명 연 운영비', 'i')
    row('c_fix', '고정비', '억 원', lambda y: f"={a('fix', y)}", F_EOK, '', 'i')
    row('cost', '비용', '억 원', lambda y: '=' + '+'.join(x(k, y) for k in ('c_cac', 'c_proc', 'c_pg', 'c_var', 'c_etc', 'c_reg', 'c_fix')), F_EOK, '', 'b')
    row('op', '영업이익', '억 원', lambda y: f"={x('rev', y)}-{x('cost', y)}", F_EOK, '매출 − 비용', 'b k')
    row('opm', '영업이익률', '%', lambda y: f"=IF({x('rev', y)}=0,0,{x('op', y)}/{x('rev', y)})", F_PCT, '')
    row('cum', '누적 영업이익', '억 원', lambda y: f"={x('op', y)}" if y == 0 else f"={x('cum', y - 1)}+{x('op', y)}", F_EOK, '3년간 필요한 자금의 하한', 'b')
    row('be', '손익분기 이사 고객 수', '건', lambda y: f"=IF({x('u1', y)}<=0,\"1건이 손해\",{a('fix', y)}*{EOK}/{x('u1', y)})", F_CNT,
        '고정비 ÷ 1건 공헌이익②(기타 매출 제외). 위 이사 고객 수와 비교', 'b')
    for k in ('be',):
        for ref in RES[k]: ws[ref].alignment = Alignment(horizontal='right')
    res_end = r

    # ---------------- 차트: 매출·영업이익 막대(억 원)
    r += 1
    ws.cell(row=r, column=10, value='차트 데이터').font = GREY
    ws.cell(row=r + 1, column=10, value='연차'); ws.cell(row=r + 1, column=11, value='매출'); ws.cell(row=r + 1, column=12, value='영업이익')
    for y in range(3):
        ws.cell(row=r + 2 + y, column=10, value=f'{y + 1}년 차')
        ws.cell(row=r + 2 + y, column=11, value=f"={x('rev', y)}").number_format = F_EOK
        ws.cell(row=r + 2 + y, column=12, value=f"={x('op', y)}").number_format = F_EOK
    for rr in range(r, r + 5):
        for cc in (10, 11, 12): ws.cell(row=rr, column=cc).font = GREY
    ch = BarChart()
    ch.type = 'col'
    ch.title = '매출·영업이익 (억 원)'
    ch.y_axis.title = '억 원'
    ch.y_axis.numFmt = '0.0'
    ch.y_axis.majorGridlines = None
    ch.add_data(Reference(ws, min_col=11, max_col=12, min_row=r + 1, max_row=r + 4), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=10, min_row=r + 2, max_row=r + 4))
    ch.series[0].graphicalProperties.solidFill = '1F3864'
    ch.series[1].graphicalProperties.solidFill = '9DC3E6'
    ch.y_axis.delete = False; ch.x_axis.delete = False
    from openpyxl.chart.label import DataLabelList
    ch.dataLabels = DataLabelList(); ch.dataLabels.showVal = True; ch.dataLabels.numFmt = '0.00'
    ch.legend.position = 'b'
    ch.height, ch.width = 7.5, 15
    ws.add_chart(ch, f'B{r}')

    widths = {'A': 4, 'B': 46, 'C': 7, 'D': 13, 'E': 13, 'F': 13, 'G': 15, 'H': 120, 'J': 8, 'K': 8, 'L': 8}
    for col, wdt in widths.items(): ws.column_dimensions[col].width = wdt
    ws.freeze_panes = 'D7'

    # ---------------- 근거 시트: v4와 맞추기
    gs = wb.create_sheet('근거')
    gs.sheet_view.showGridLines = False
    gs['A1'] = '상세판 v4 기본안과 맞추기'; gs['A1'].font = TITLE
    gs['A2'] = ('v4 값은 이 파일을 만들 때 v4에서 읽어 숫자로 적은 것. 간단판 값은 한눈에 시트 수식. '
                '2026-11-29부터 간단판은 1년 차 커머스 0·정기 케어 추가라 v4와 차이가 남(1년 차 매출 −커머스 수수료, 2·3년 차 +정기 케어). '
                '두 가지를 v4처럼 되돌리면(1년 차 구매 비율 40%, 정기 케어 전환율 0%) 차이가 ±0.05억 안이어야 함')
    gs['A2'].font = GREY
    hdr = ['항목', '단위', 'v4 1년 차', 'v4 2년 차', 'v4 3년 차', '간단판 1년 차', '간단판 2년 차', '간단판 3년 차', '차이 1', '차이 2', '차이 3']
    for i, v in enumerate(hdr):
        cell = gs.cell(row=4, column=1 + i, value=v); cell.font = BOLD; cell.fill = HDR_FILL; cell.border = BOX
    checks = [('매출', '억 원', d['v4_rev'], 'rev', F_EOK), ('영업이익', '억 원', d['v4_op'], 'op', F_EOK),
              ('1건 공헌이익 ①', '원', d['v4_u0'], 'u0', F_WON), ('1건 공헌이익 ②', '원', d['v4_u'], 'u1', F_WON)]
    rr = 5
    for lab, unit, v4v, key, fmt in checks:
        gs.cell(row=rr, column=1, value=lab); gs.cell(row=rr, column=2, value=unit)
        for y in range(3):
            gs.cell(row=rr, column=3 + y, value=round(v4v[y], 4)).number_format = fmt
            gs.cell(row=rr, column=6 + y, value=f"=한눈에!{RES[key][y]}").number_format = fmt
            gs.cell(row=rr, column=9 + y, value=f'={"FGH"[y]}{rr}-{"CDE"[y]}{rr}').number_format = fmt
        for cc in range(1, 12): gs.cell(row=rr, column=cc).border = BOX
        rr += 1
    rr += 1
    notes = [
        '환산 방법',
        '· 이사 고객 수 = v4 "MOVE 이사 프로젝트(제휴 채널 포함)"를 반올림. CARE 프로젝트는 고객 수에 넣지 않고 기타 반복 매출로 뺌',
        '· 1건 중개 수수료 = v4 "이사 1건: 서비스·이사 연결(이탈 반영)"',
        '· 커머스 수수료율·결제 수수료율 = v4 "적용 커머스 수수료율"·"적용 PG 수수료율". v4는 결제 수수료율을 그해 결제액 구간으로 자동으로 고르지만 간단판은 직접 넣음',
        '  (지시에는 실수령률 한 줄이었으나, 그러면 매출이 결제 수수료만큼 v4보다 작게 보여 두 줄로 나눔. 실수령률 = 수수료율 − 결제 수수료율)',
        '· 1건 확보 비용 = v4 "이사 1건 유입비(광고 + 제휴처 확보)". CARE 신규 고객 광고비는 기타 매출 비용으로 옮김',
        '· 1건 처리 비용 = v4 "매니저비(이사 1건 기준)" + 건당 운영비 3,000원',
        '· 운영 변동비 = v4 "정산·분쟁 충당(매출 대비)" 2%. 건당 운영비는 매출 대비로 바꾸면 해마다 값(5.0%·4.2%·3.5%)이 달라져 처리 비용에 넣음',
        '· 고정비 = v4 "고정비(인력·서버·초기 개발)"',
        '· 기타 반복 매출 = v4 CARE 보수 수수료 + 기존 고객 재구매 수수료 + 제휴처 이용료',
        f"· 기타 매출 비용률 = (CARE 신규 고객 광고비 + 재구매 결제 수수료 + 건당 운영비) ÷ 기타 매출, 2·3년 차 합으로 {d['etc_rate']:.0%}. 해마다 값은 "
        + ' / '.join(f'{(cst / rv if rv else 0):.0%}' for cst, rv in zip(d['etc_cost_raw'], d['etc_rev_raw'])) + '라 한 값으로 묶은 만큼 작은 차이가 남',
    ]
    notes += [
        '',
        '커머스·정기 케어 2년 차부터 (사용자 지시 2026-11-29)',
        '· 커머스: 입력 칸을 늘리지 않고 커머스 구매 비율을 연차별로 나눠 1년 차를 0%로 둠 → 1년 차 커머스 수수료·결제 수수료 0. 2·3년 차는 v4 40%',
        '· 정기 케어 = 연 1회형 관리 묶음(에어컨·세탁기 세척, 방역). 이사 때 연결한 설치·청소 업체 네트워크를 다시 쓰는 쪽(근거 문서 8절 3번)',
        '· 계산: 제안 대상(올해) = 제안 대상(지난해) × (1 − 전환율) + 지난해 이사 고객 수. 1년 차 제안 대상은 0',
        '  그해 새로 시작 = 제안 대상 × 전환율. 정기 케어 고객 수 = 지난해 정기 고객 × 유지율 + 그해 새로 시작',
        '  한 번 시작했다가 그만둔 사람은 제안 대상으로 돌아오지 않음. 올해 이사 고객은 이듬해부터 제안 대상(입주 뒤 첫 관리 시기)',
        '· 매출 = 고객 수 × 1명 연 수수료, 비용 = 고객 수 × 1명 연 운영비. 정산·분쟁 충당(운영 변동비 2%)은 매출 합계에 걸려 정기 케어에도 붙음',
        '· 겹침 확인: 기타 반복 매출은 v4 "커머스 중심" 축의 ① CARE 보수 공사 ② 기존 고객 재구매(커머스) ③ 제휴처 이용료 합이라 정기 서비스 수수료가 들어 있지 않음',
        '  (v4의 정기 서비스 수수료 줄은 확장 축 "정기 서비스 중심"일 때만 계산되고 간단판은 그 줄을 읽지 않음)',
        '· 처음 값(근거 문서 7절): 전환 10%(범위 5~20%, 팀 추정) / 1명 연 수수료 35,000원 = (10만 원 × 2대 + 12만 원 × 0.5회 + 3만 원 × 3회) × 10%',
        '  / 1명 연 운영비 16,500원 = 3,000원 × 5.5회 / 연 유지율 79.7%(Frontdoor 공시)',
        '· 대안 정기 청소(근거 문서 7절): 전환 5%, 1명 연 수수료 172,512원(5만9,900원 × 24회 × 15% × 0.8), 연 운영비 72,000원, 연 유지율 61.3%(월 이탈 4%).',
        '  한눈에 시트의 정기 케어 노란 칸 4개를 이 값으로 바꾸면 정기 청소 기준이 됨. 두 가지를 함께 쓰려면 1명 연 수수료·운영비를 전환율로 가중 평균해 넣음',
    ]
    for t in notes:
        gs.cell(row=rr, column=1, value=t).font = BOLD if t in ('환산 방법', '커머스·정기 케어 2년 차부터 (사용자 지시 2026-11-29)') else Font()
        rr += 1
    gs.column_dimensions['A'].width = 18
    for col in 'BCDEFGHIJK': gs.column_dimensions[col].width = 13

    wb.active = 0
    wb.save(out)
    print('saved', out)
    return d


def finalize(path):
    """엑셀로 전체 재계산, 창 보이게, 한눈에 시트 열고 저장(사용자 엑셀과 따로 띄운 인스턴스, 내가 연 것만 닫음)"""
    import threading, time
    import win32com.client as w, win32con, win32gui, win32process
    path = os.path.abspath(path)
    xl = w.DispatchEx('Excel.Application')
    _, pid = win32process.GetWindowThreadProcessId(xl.Hwnd)
    stop = [False]

    def closer():
        while not stop[0]:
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
    try:
        rt(lambda: setattr(xl, 'DisplayAlerts', False))
        wb = rt(lambda: xl.Workbooks.Open(path))
        rt(lambda: xl.CalculateFull())
        rt(lambda: setattr(wb.Windows(1), 'Visible', True))
        rt(lambda: wb.Worksheets('한눈에').Activate())
        rt(lambda: wb.Worksheets('한눈에').Range('A1').Select())
        rt(lambda: wb.Save())
        rt(lambda: wb.Close(False))
        print('finalized', path)
    finally:
        rt(lambda: xl.Quit())
        stop[0] = True


if __name__ == '__main__':
    if len(sys.argv) > 2 and sys.argv[1] == '--finalize':
        finalize(sys.argv[2])
    else:
        v4 = sys.argv[1] if len(sys.argv) > 1 else V4
        out = sys.argv[2] if len(sys.argv) > 2 else OUT
        d = build(v4, out)
        finalize(out)
