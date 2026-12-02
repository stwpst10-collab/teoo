# -*- coding: utf-8 -*-
"""ROOMOVE 3개년 BM 엑셀 v3 (2026-11-29)

v2(build_bm_3y_v2.py)에서 바뀐 것 (사용자 결정 2026-11-29)
- IMPROVE(방 재구성·수납) 영역 삭제. 거주 중 확장은 CARE(욕실·설비 보수)만
- 계획 이용료 삭제: 고객에게 공간 계획 값을 받지 않음
- 매출을 계정별로: ① 중개 수수료(청소·부분시공·이사 정액·CARE) ② 커머스 수수료(이사 구매 목록만) ③ 제휴처 이용료(B2B)
- 결정 스위치 3개: 커머스 입점 전환, 제휴처 이용료, 데이터 자동화 효과
- 근거: 리서치/시뮬레이션/ROOMOVE 확장 사업범위·수익모델 2026-11-29.md

사용: python 20-ROOMOVE/tools/build_bm_3y_v3.py <출력 xlsx>
"""
import re
import sys
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

BLUE = Font(color='0000FF')
BLUE_B = Font(color='0000FF', bold=True)
BOLD = Font(bold=True)
TITLE = Font(bold=True, size=14)
GREY = Font(color='808080', size=9)
HDR_FILL = PatternFill('solid', fgColor='1F3864')
HDR_FONT = Font(bold=True, color='FFFFFF')
SEC_FILL = PatternFill('solid', fgColor='E7E6E6')
KEY_FILL = PatternFill('solid', fgColor='DDEBF7')
INPUT_FILL = PatternFill('solid', fgColor='F2F7FF')
SW_FILL = PatternFill('solid', fgColor='FFF2CC')
THIN = Side(style='thin', color='BFBFBF')
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
WRAP = Alignment(wrap_text=True, vertical='top')
FMT = {'pct': '0.0%', 'won': '#,##0;[Red]-#,##0', 'cnt': '#,##0', 'dec': '0.0',
       'eok2': '#,##0.00"억";[Red]-#,##0.00"억"', 'txt': '@'}

R_PRICE = '수익모델·규제 검증 2026-11-25'
R_FIN = 'build_finance_model.py 기본 시나리오'
R_EXP = '확장 사업범위·수익모델 2026-11-29'

# ---------------- 결정 스위치
SWITCH = [
    ('sw_com', '2년 차부터 커머스를 입점 판매로 바꾸기', '예',
     '예: 연도별 "입점 판매 수수료율"(12%) 적용 / 아니오: 제휴 수수료율(3%) 유지. 덱 7장 "중립적 조합" 주장과 맞는 쪽은 아니오'),
    ('sw_pfee', '제휴처(건설사·관리·중개)에서 월 이용료 받기', '예',
     '아니오면 Updater처럼 제휴처 무료(업체 자료). 제휴처 확보비는 그대로 듦'),
    ('sw_auto', '해결 사례 데이터로 매니저 시간 줄이기(자동화율 적용)', '예',
     '아니오면 매니저 1명 월 20건에 머무는 경우. 덱 29장 "검증할 가설"'),
]

# ---------------- 공통 가정 (한 값)
COMMON = [
    ('v1', '첫 달 방문 수', '회/월', 'cnt', 3000, '가정', R_FIN),
    ('vg', '방문 수 월 성장률', '%/월', 'pct', 0.08, '가정', R_FIN),
    ('vcap', '월 방문 수 상한', '회/월', 'cnt', 40000, '가정', R_FIN),
    ('c1', '방문 → 회원가입', '%', 'pct', 0.06, '가정', R_FIN),
    ('c2', '회원가입 → 공간 계획 생성', '%', 'pct', 0.40, '가정', R_FIN),
    ('c3', '공간 계획 → 거래 프로젝트', '%', 'pct', 0.30, '가정', R_FIN),
    ('paid', '자체 유입 중 유료 광고 비중', '%', 'pct', 0.70, '가정', R_FIN),
    ('cpc', '유료 방문 1회당 광고비', '원', 'won', 2000, '가정', R_FIN + ' (검색광고 클릭당 수천 원~1~2만 원, 업체 자료)'),
    # MOVE
    ('cl_use', '[이사] 입주청소 이용률', '%', 'pct', 0.70, '가정', R_FIN),
    ('cl_gmv', '[이사] 입주청소 1건 거래액(32평)', '원', 'won', 350000, '업체 자료', R_PRICE + ' 3-1 (30만~45만 원)'),
    ('cl_take', '[이사] 입주청소 수수료율', '%', 'pct', 0.10, '가정', '청소 중개 20~35% 보도(2019)보다 낮게. 업체 인터뷰 필요'),
    ('pt_use', '[이사] 부분시공 이용률', '%', 'pct', 0.30, '가정', R_FIN + '. 28장 759만 원은 이용률 100%에 가까운 값'),
    ('pt_gmv', '[이사] 부분시공 1건 거래액', '원', 'won', 4000000, '가정', R_FIN + ' (1,500만 원 미만 경미 공사)'),
    ('pt_take', '부분시공·보수 수수료율(이사·CARE 공통)', '%', 'pct', 0.03, '가정', '팀 초안 3%. 오늘의집은 정액 광고 월 20만~80만 원(2022)'),
    ('mv_use', '[이사] 이사 업체 연결 이용률', '%', 'pct', 0.70, '가정', R_FIN),
    ('mv_gmv', '[이사] 포장이사 1건 거래액(30평대)', '원', 'won', 1200000, '업체 자료', R_PRICE + ' 3-1 (90만~170만 원). 거래액 계산에만 씀'),
    ('mv_fix', '[이사] 이사 제휴 정액(건당, 성과 수수료 아님)', '원', 'won', 60000, '가정', '화물법상 운송주선 위험 → 성과 수수료 제외. 정액 허용 여부 법 검토 필요. ' + R_PRICE + ' 5-1'),
    ('buy', '[이사] 커머스 구매 가구 비율', '%', 'pct', 0.40, '가정', '측정 필요(MVP 실거래). 미국 이사 1년 안 가구·장식 구매 47%(Porch 설문)'),
    ('aff_take', '커머스 제휴 수수료율(스위치 아니오일 때)', '%', 'pct', 0.03, '업체 자료', '아마존 제휴 가구·주거 3%(공식 수수료표)'),
    ('leak', '직거래 이탈(서비스 수수료 중 못 받는 비율)', '%', 'pct', 0.10, '가정', R_FIN),
    # CARE
    ('care_gmv', '[CARE] 욕실·설비 보수 1건 거래액', '원', 'won', 4800000, '업체 자료(신뢰도 낮음)', '욕실 리모델링 사례 407.7만 원(블로그), 계산기 중간값 565만 원(glasswallet). 1,500만 원 미만'),
    ('care_load', '[CARE] 매니저 부하(이사 1건=1)', '배', 'dec', 0.8, '가정', '전문가 현장 진단·자재·시공 일정 조율'),
    # 거주 중 공통
    ('reuse', '거주 중 프로젝트 중 기존 고객 재이용 비중', '%', 'pct', 0.5, '가정', '나머지는 신규 고객이라 자체 유입 1건 광고비만큼 듦. 1단계 고객 입주 6개월 뒤 재문의율로 측정'),
    # 제휴처
    ('p_fee', '제휴처 월 이용료(스위치 예일 때)', '원/월', 'won', 300000, '가정', 'Updater는 운영자 무료(업체 자료). 받을 수 있는지 측정'),
    ('p_cac', '제휴처 1곳 확보비', '원', 'won', 1000000, '가정', R_FIN),
    ('p_act', '제휴처 연중 평균 가동 비율', '%', 'pct', 0.5, '가정', '연중 순차 확보 가정'),
    # 운영
    ('mg_cap', '매니저 1명 월 처리 건수(자동화 0%)', '건/월', 'cnt', 20, '가정', '웨딩플래너 월 8~10건(인터뷰 1건). MVP 실측 1순위'),
    ('mg_cost', '매니저 1명 월 비용(부담 포함)', '원/월', 'won', 4200000, '가정', '급여 350만 원 × 1.2'),
    ('var_rate', '결제·정산·분쟁 충당(매출 대비)', '%', 'pct', 0.05, '가정', R_FIN),
    ('var_case', '프로젝트 1건 운영 변동비(알림톡·통화)', '원', 'won', 3000, '가정', R_FIN),
    ('hc_cost', '고정 인력 1명 월 비용(부담 포함)', '원/월', 'won', 5500000, '가정', R_FIN),
    ('etc', '서버·법무·사무 등 월 고정비', '원/월', 'won', 4000000, '가정', R_FIN),
    ('dev', '초기 개발비(1년차 한 번)', '원', 'won', 70000000, '가정', R_FIN),
]

# ---------------- 연도별 가정: (키, 항목, 단위, fmt, 보수[3], 기본[3], 근거)
YEARLY = [
    ('ramp', '자체 유입 가동 비율(1년 차 상반기 MVP)', '%', 'pct', [0.5, 1, 1], [0.5, 1, 1], '32장 1단계: MVP 10~15가구 후 출시'),
    ('pshare', '제휴 채널 유입 비중(이사 프로젝트 중)', '%', 'pct', [0, 0, 0], [0, 0.3, 0.5], '27장 채널 후보(입주 커뮤니티·부동산 계약 직후·건설사·CJ 채널). 확정 제휴 없음'),
    ('care_ratio', 'CARE 프로젝트(이사 프로젝트 대비)', '%', 'pct', [0, 0, 0.1], [0, 0, 0.1], '32장 3단계. 수요는 가정'),
    ('basket', '[이사] 커머스 구매 목록(구매 가구 1곳)', '원', 'won', [740000] * 3, [740000, 2000000, 3000000],
     '19장 예시 74만 원 / 기본안은 가구·가전 포함 확대 가정. 오늘의집 무빙패스 적립 구간 100만·200만~300만·300만~1,000만 원(언론)'),
    ('ctake', '입점 판매 수수료율(스위치 예일 때)', '%', 'pct', [0.03, 0.12, 0.12], [0.03, 0.12, 0.12], '1년 차는 제휴 3% 고정 → 입점 12%(오늘의집 10~23%, 신뢰도 낮음)'),
    ('partners', '제휴처 수(연중 평균)', '곳', 'cnt', [0, 6, 24], [0, 6, 24], '가정'),
    ('auto', '자동화율(매니저 처리 건수 상승, 스위치 예일 때)', '%', 'pct', [0, 0.2, 0.4], [0, 0.2, 0.4], '29장 해결 사례 축적 → 계획 작성 시간 감소(가설)'),
    ('hc', '고정 인력(개발·기획·영업)', '명', 'cnt', [4, 5, 6], [4, 5, 6], R_FIN),
]

COLS = {'A': ['C', 'D', 'E'], 'B': ['F', 'G', 'H']}
SC_LABEL = ['보수 1년 차', '보수 2년 차', '보수 3년 차', '기본 1년 차', '기본 2년 차', '기본 3년 차']


def hdr(ws, r, vals, start=1):
    for i, v in enumerate(vals):
        c = ws.cell(row=r, column=start + i, value=v)
        c.fill, c.font, c.border = HDR_FILL, HDR_FONT, BOX
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)


def build(out):
    wb = Workbook()
    ga = wb.active
    ga.title = '가정'
    ga['A1'] = 'ROOMOVE 3개년 BM 가정 v3'; ga['A1'].font = TITLE
    ga['A2'] = ('노란 칸 = 결정 스위치(예/아니오), 파란 글씨 = 입력값. 바꾸면 손익 시트가 따라 움직임. '
                '보수안 = 덱 그대로(커머스 74만 원, 제휴 채널 없음), 기본안 = 성립 조건 반영')
    ga['A2'].font = GREY
    name = {}

    r = 4
    ga.cell(row=r, column=1, value='0. 결정 스위치 (보수·기본안 모두에 적용)').font = BOLD
    ga.cell(row=r, column=1).fill = SEC_FILL
    r += 1
    hdr(ga, r, ['결정', '', '선택', '', '뜻'])
    ga.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
    r += 1
    dv = DataValidation(type='list', formula1='"예,아니오"', allow_blank=False)
    ga.add_data_validation(dv)
    for k, lab, v, desc in SWITCH:
        ga.cell(row=r, column=1, value=lab)
        c = ga.cell(row=r, column=3, value=v); c.font = BLUE_B; c.fill = SW_FILL
        c.alignment = Alignment(horizontal='center')
        dv.add(c)
        ga.cell(row=r, column=5, value=desc).alignment = WRAP
        ga.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
        for cc in range(1, 10): ga.cell(row=r, column=cc).border = BOX
        ga.row_dimensions[r].height = 30
        name[k] = f'가정!$C${r}'
        r += 1

    r += 1
    ga.cell(row=r, column=1, value='1. 공통 가정 (보수·기본안 같은 값)').font = BOLD
    ga.cell(row=r, column=1).fill = SEC_FILL
    r += 1
    hdr(ga, r, ['항목', '단위', '값', '근거 성격', '근거·출처'])
    ga.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
    r += 1
    for k, lab, unit, f, v, kind, src in COMMON:
        ga.cell(row=r, column=1, value=lab)
        ga.cell(row=r, column=2, value=unit)
        c = ga.cell(row=r, column=3, value=v); c.font = BLUE; c.fill = INPUT_FILL; c.number_format = FMT[f]
        ga.cell(row=r, column=4, value=kind)
        ga.cell(row=r, column=5, value=src).alignment = WRAP
        ga.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
        for cc in range(1, 10): ga.cell(row=r, column=cc).border = BOX
        name[k] = f'가정!$C${r}'
        r += 1

    r += 1
    ga.cell(row=r, column=1, value='2. 연도별 가정').font = BOLD
    ga.cell(row=r, column=1).fill = SEC_FILL
    r += 1
    hdr(ga, r, ['항목', '단위'] + SC_LABEL + ['근거·출처'])
    r += 1
    yname = {}
    for k, lab, unit, f, a, b, src in YEARLY:
        ga.cell(row=r, column=1, value=lab)
        ga.cell(row=r, column=2, value=unit)
        for i, v in enumerate(a + b):
            c = ga.cell(row=r, column=3 + i, value=v); c.font = BLUE; c.fill = INPUT_FILL; c.number_format = FMT[f]
        ga.cell(row=r, column=9, value=src).alignment = WRAP
        for cc in range(1, 10): ga.cell(row=r, column=cc).border = BOX
        yname[k] = r
        r += 1
    ga.column_dimensions['A'].width = 46
    ga.column_dimensions['B'].width = 8
    for col in 'CDEFGH': ga.column_dimensions[col].width = 13
    ga.column_dimensions['I'].width = 60
    ga.freeze_panes = 'A4'

    # ---------------- 월별 방문
    mv = wb.create_sheet('월별방문')
    mv['A1'] = '월별 방문 수 = MIN(상한, 첫 달 × (1+성장률)^(월−1))'; mv['A1'].font = BOLD
    hdr(mv, 2, ['개월차', '연차', '방문 수'])
    for m in range(1, 37):
        rr = 2 + m
        mv.cell(row=rr, column=1, value=m)
        mv.cell(row=rr, column=2, value=f'=ROUNDUP(A{rr}/12,0)')
        c = mv.cell(row=rr, column=3, value=f"=MIN({name['vcap']},{name['v1']}*(1+{name['vg']})^(A{rr}-1))")
        c.number_format = FMT['cnt']
    mv.column_dimensions['C'].width = 12

    # ---------------- 손익
    pl = wb.create_sheet('손익')
    pl['A1'] = 'ROOMOVE 3개년 손익 v3 (보수안: 덱 그대로 / 기본안: 성립 조건 반영)'; pl['A1'].font = TITLE
    pl['A2'] = '단위: 건·원. 억 표시 행은 원 ÷ 1억. 모든 값은 가정에서 계산한 당사 추정이며 MVP 결과로 다시 산정. 결정 스위치는 가정 시트 맨 위'
    pl['A2'].font = GREY
    hdr(pl, 4, ['구분', '항목'] + SC_LABEL + ['계산식'])
    N = name

    def Y(k, col):
        return f'가정!{col}${yname[k]}'

    rows = []

    def add(sec_, key, lab, f, fn, desc, keyrow=False):
        rows.append((sec_, key, lab, f, fn, desc, keyrow))

    # 유입
    add('유입', 'visits', '방문 수(연)', 'cnt', lambda c, y: f'=SUMIF(월별방문!$B$3:$B$38,{y},월별방문!$C$3:$C$38)', '월별방문 시트 합')
    add('유입', 'own', '자체 유입 이사 프로젝트', 'cnt', lambda c, y: f"={{visits}}*{N['c1']}*{N['c2']}*{N['c3']}*{Y('ramp', c)}", '방문 × 가입 × 계획 × 거래 × 가동 비율')
    add('유입', 'mv', 'MOVE 이사 프로젝트(제휴 채널 포함)', 'cnt', lambda c, y: f"={{own}}/(1-{Y('pshare', c)})", '자체 ÷ (1 − 제휴 비중)', True)
    add('유입', 'care', 'CARE 욕실·설비 보수 프로젝트', 'cnt', lambda c, y: f"={{mv}}*{Y('care_ratio', c)}", '이사 × 비율', True)
    add('유입', 'n', '프로젝트 합계', 'cnt', lambda c, y: '={mv}+{care}', '')
    # 건당
    add('1건 매출', 'ctk', '적용 커머스 수수료율', 'pct', lambda c, y: f"=IF({N['sw_com']}=\"예\",{Y('ctake', c)},{N['aff_take']})", '스위치: 입점 판매 / 제휴')
    add('1건 매출', 'svc', '이사 1건: 서비스·이사 연결(이탈 반영)', 'won',
        lambda c, y: f"=({N['cl_use']}*{N['cl_gmv']}*{N['cl_take']}+{N['pt_use']}*{N['pt_gmv']}*{N['pt_take']}+{N['mv_use']}*{N['mv_fix']})*(1-{N['leak']})",
        '(청소 + 부분시공 + 이사 정액) × (1 − 이탈)')
    add('1건 매출', 'com', '이사 1건: 커머스', 'won', lambda c, y: f"={N['buy']}*{Y('basket', c)}*{{ctk}}", '구매 비율 × 구매 목록 × 수수료율')
    add('1건 매출', 'rpp', '이사 1건 매출 합계', 'won', lambda c, y: '={svc}+{com}', '', True)
    add('1건 매출', 'gmv', '이사 1건 거래액(28장 759만 원과 비교)', 'won',
        lambda c, y: f"={N['cl_use']}*{N['cl_gmv']}+{N['pt_use']}*{N['pt_gmv']}+{N['mv_use']}*{N['mv_gmv']}+{N['buy']}*{Y('basket', c)}",
        '이용률 반영 기대 거래액(청소 + 부분시공 + 이사 + 커머스)')
    add('1건 매출', 'take', '이사 1건 실효 수수료율(매출 ÷ 거래액)', 'pct', lambda c, y: '={rpp}/{gmv}', '')
    add('1건 매출', 'care_rpp', 'CARE 1건 매출', 'won', lambda c, y: f"={N['care_gmv']}*{N['pt_take']}*(1-{N['leak']})", '보수 공사 × 3% × (1 − 이탈)')
    # 매출
    add('매출', 'r_svc', '① 중개 수수료: 이사 고객(청소·부분시공·이사 정액)', 'won', lambda c, y: '={mv}*{svc}', '업체가 냄')
    add('매출', 'r_care', '① 중개 수수료: CARE 보수 공사', 'won', lambda c, y: '={care}*{care_rpp}', '시공 업체가 냄')
    add('매출', 'r_fee', '① 중개 수수료 소계', 'won', lambda c, y: '={r_svc}+{r_care}', '', True)
    add('매출', 'r_com', '② 커머스 수수료(이사 구매 목록)', 'won', lambda c, y: '={mv}*{com}', '판매자가 냄. 판매 대금이 아니라 수수료만 매출', True)
    add('매출', 'r_p', '③ 제휴처 이용료(B2B)', 'won', lambda c, y: f"=IF({N['sw_pfee']}=\"예\",{Y('partners', c)}*{N['p_fee']}*12*{N['p_act']},0)", '스위치. 건설사·관리회사·중개사가 냄', True)
    add('매출', 'rev', '매출 합계', 'won', lambda c, y: '={r_fee}+{r_com}+{r_p}', '', True)
    add('매출', 'com_sh', '커머스 매출 비중', 'pct', lambda c, y: '=IF({rev}=0,0,{r_com}/{rev})', '가장 근거가 약한 매출의 비중')
    add('매출', 'rev_mv', '(참고) MOVE 영역 매출', 'won', lambda c, y: '={r_svc}+{r_com}', '이사 고객에게서 나온 매출')
    add('매출', 'rev_care', '(참고) CARE 영역 매출', 'won', lambda c, y: '={r_care}', '')
    # 비용
    add('비용', 'ads', '광고비(자체 유입 이사)', 'won', lambda c, y: f"={{visits}}*{Y('ramp', c)}*{N['paid']}*{N['cpc']}", '방문 × 가동 × 유료 비중 × 클릭당')
    add('비용', 'cac1', '자체 유입 이사 1건 광고비', 'won', lambda c, y: '={ads}/{own}', '')
    add('비용', 'lvcac', '거주 중 신규 고객 유입비', 'won', lambda c, y: f"={{care}}*(1-{N['reuse']})*{{cac1}}", 'CARE × 신규 비중 × 1건 광고비')
    add('비용', 'pcac', '제휴처 확보비', 'won', lambda c, y: f"={Y('partners', c)}*{N['p_cac']}", '')
    add('비용', 'cap', '매니저 1명 월 처리 건수(이사 기준)', 'dec', lambda c, y: f"={N['mg_cap']}/(1-IF({N['sw_auto']}=\"예\",{Y('auto', c)},0))", '스위치. 처리 건수 ÷ (1 − 자동화)')
    add('비용', 'mgn', '매니저 수', 'dec', lambda c, y: f"=MAX(1,({{mv}}+{{care}}*{N['care_load']})/12/{{cap}})", '(이사 + CARE × 부하) ÷ 12 ÷ 처리 건수')
    add('비용', 'mgc', '매니저 비용', 'won', lambda c, y: f"={{mgn}}*{N['mg_cost']}*12", '')
    add('비용', 'var', '변동비(결제·충당·운영)', 'won', lambda c, y: f"={{rev}}*{N['var_rate']}+{{n}}*{N['var_case']}", '')
    add('비용', 'fix', '고정비(인력·서버·초기 개발)', 'won', lambda c, y: f"={Y('hc', c)}*{N['hc_cost']}*12+{N['etc']}*12+IF({y}=1,{N['dev']},0)", '')
    add('비용', 'cost', '비용 합계', 'won', lambda c, y: '={ads}+{lvcac}+{pcac}+{mgc}+{var}+{fix}', '', True)
    # 손익
    add('손익', 'op', '영업손익', 'won', lambda c, y: '={rev}-{cost}', '', True)
    add('손익', 'cum', '누적 영업손익', 'won', lambda c, y: '={op}' if y == 1 else '={op}+{cum@prev}', '')
    add('손익', 'rev_e', '매출(억)', 'eok2', lambda c, y: '={rev}/100000000', '', True)
    add('손익', 'op_e', '영업손익(억)', 'eok2', lambda c, y: '={op}/100000000', '', True)
    add('손익', 'cum_e', '누적 영업손익(억)', 'eok2', lambda c, y: '={cum}/100000000', '', True)
    # 단위경제
    add('단위경제', 'mgu', '매니저비(이사 1건 기준)', 'won', lambda c, y: f"={{mgc}}/({{mv}}+{{care}}*{N['care_load']})", '실제 가동률 반영')
    add('단위경제', 'u_mv', 'MOVE 1건 공헌이익', 'won',
        lambda c, y: f"={{rpp}}*(1-{N['var_rate']})-{N['var_case']}-({{ads}}+{{pcac}})/{{mv}}-{{mgu}}", '매출 − 변동비 − 유입비(광고 + 제휴처 확보) − 매니저비', True)
    add('단위경제', 'u_care', 'CARE 1건 공헌이익', 'won',
        lambda c, y: f"={{care_rpp}}*(1-{N['var_rate']})-{N['var_case']}-(1-{N['reuse']})*{{cac1}}-{{mgu}}*{N['care_load']}", '아직 CARE가 없는 해에도 들어갔을 때의 값', True)
    add('단위경제', 'u_ct', '프로젝트 1건 평균 공헌이익(32장 조건: 양수)', 'won',
        lambda c, y: f"=(({{rev}}-{{r_p}})*(1-{N['var_rate']})-{{n}}*{N['var_case']}-{{ads}}-{{lvcac}}-{{pcac}}-{{mgc}})/{{n}}", '제휴처 이용료 제외', True)
    add('단위경제', 'be', '고정비를 메우는 데 필요한 연 프로젝트 수', 'cnt',
        lambda c, y: '=IF({u_ct}>0,({fix}-{r_p})/{u_ct},"1건이 손해")', '(고정비 − 제휴처 이용료) ÷ 1건 공헌이익. 현재 프로젝트 합계와 비교')

    R = {}
    r = 5
    prev_sec = None
    for sec_, key, lab, f, fn, desc, keyrow in rows:
        R[key] = r
        r += 1
    for sec_, key, lab, f, fn, desc, keyrow in rows:
        rr = R[key]
        pl.cell(row=rr, column=1, value=sec_ if sec_ != prev_sec else None)
        prev_sec = sec_
        pl.cell(row=rr, column=2, value=lab)
        for sc in ('A', 'B'):
            for yi, col in enumerate(COLS[sc]):
                y = yi + 1
                formula = fn(col, y)
                prev = COLS[sc][yi - 1] if yi > 0 else None

                def sub(m):
                    k = m.group(1)
                    if k.endswith('@prev'):
                        return f'{prev}{R[k[:-5]]}'
                    return f'{col}{R[k]}'
                formula = re.sub(r'\{([a-z_0-9]+(?:@prev)?)\}', sub, formula)
                c = pl.cell(row=rr, column=3 + (0 if sc == 'A' else 3) + yi, value=formula)
                c.number_format = FMT[f]
        pl.cell(row=rr, column=9, value=desc).font = GREY
        for cc in range(1, 10):
            cell = pl.cell(row=rr, column=cc)
            cell.border = BOX
            if keyrow:
                cell.fill = KEY_FILL
                if cc <= 8: cell.font = BOLD
    pl.column_dimensions['A'].width = 10
    pl.column_dimensions['B'].width = 42
    for col in 'CDEFGH': pl.column_dimensions[col].width = 15
    pl.column_dimensions['I'].width = 50
    pl.freeze_panes = 'C5'

    ch = BarChart()
    ch.type = 'col'
    ch.title = '매출과 영업손익(억 원): 보수 1~3년 차 | 기본 1~3년 차'
    ch.y_axis.title = '억 원'
    data = Reference(pl, min_col=2, max_col=8, min_row=R['rev_e'], max_row=R['op_e'])
    ch.add_data(data, from_rows=True, titles_from_data=True)
    ch.set_categories(Reference(pl, min_col=3, max_col=8, min_row=4, max_row=4))
    ch.height, ch.width = 9, 22
    pl.add_chart(ch, f'B{r + 2}')

    # ---------------- 확장 범위
    sc = wb.create_sheet('확장 범위')
    sc['A1'] = '단계별 확장 범위와 수익원 (덱 31·32장 기준)'; sc['A1'].font = TITLE
    hdr(sc, 3, ['', '1단계: 이사·입주 MVP (1년 차)', '2단계: 거주 중 수요 검증 (2년 차)', '3단계: 공급·자동화 확대 (3년 차)'])
    scope = [
        ('다루는 공간 문제', 'MOVE 이사·입주', 'MOVE 심화(제휴 채널·입점 판매), CARE 수요 검증', '+ CARE 욕실·설비 보수'),
        ('고객을 만나는 길', '입주 예정자 커뮤니티, 부동산 계약 직후', '+ 건설사 입주 지원·중개 제휴 실험', '+ 제휴 채널 본격(CJ 채널은 후보)'),
        ('우리 역할', '검증 업체·판매자 연결, 일정 조율', '+ 구매 목록 입점 판매(스위치)', '+ 공급사·업체 네트워크, 반복 업무 자동화'),
        ('돈이 들어오는 곳', '① 중개 수수료(청소·부분시공·이사 정액) ② 커머스 제휴 3%', '+ ② 입점 판매(스위치) ③ 제휴처 이용료(스위치)', '+ ① CARE 보수 공사 중개 수수료'),
        ('다음 단계로 넘어갈 조건(32장)', 'MOVE 1건 공헌이익 > 0 (MVP 실측)', '거주 중 고객 유입비 < 1건 매출, 거래 전환 확인', '반복 수요·방문 원가 확인 뒤 4단계 결정'),
        ('하지 않는 것', '이사 성과 수수료, 무등록 업체에 1,500만 원 이상 공사 연결', '생필품·소모품 판매(31장)', '구독 선판매(31장), 고객 데이터 판매'),
        ('4단계 후보(숫자에 넣지 않음)', '', '', '직영 부분시공(오늘의집 자회사 사례), 집 관리 구독·보증(Frontdoor 원가 약 45%), 건설사용 입주 솔루션(홈닉 협약 21곳)'),
    ]
    for i, row in enumerate(scope):
        for j, v in enumerate(row):
            c = sc.cell(row=4 + i, column=1 + j, value=v); c.alignment = WRAP; c.border = BOX
            if j == 0: c.font = BOLD
        sc.row_dimensions[4 + i].height = 45
    for col, w in zip('ABCD', (26, 40, 40, 46)): sc.column_dimensions[col].width = w
    sc['A13'] = f'근거 문서: venture/20-ROOMOVE/리서치/시뮬레이션/ROOMOVE {R_EXP}.md'; sc['A13'].font = GREY

    # ---------------- 측정할 숫자
    ms = wb.create_sheet('측정할 숫자')
    ms['A1'] = 'BM을 가르는 숫자 (MVP·2단계에서 먼저 잴 것)'; ms['A1'].font = TITLE
    hdr(ms, 3, ['숫자', '지금 가정', '틀리면', '재는 방법'])
    meas = [
        ('이사 1건 거래액 구성(부분시공 이용률, 구매 목록)', '28장 759만 원(출처 없음) / 부분시공 30% / 목록 74만~300만 원', 'BM 전체', 'MVP 10~15가구 실거래 기록'),
        ('매니저 1건 투입 시간', '월 20건(자동화 0%)', '매니저비가 매출을 넘음', 'MVP 건당 시간 기록'),
        ('제휴 채널 유입 비중·유입비', '기본안 2년 차 30%, 3년 차 50%', '광고비가 매출을 넘음', '입주 커뮤니티·부동산 계약 직후 접점 실험(27장)'),
        ('입점 판매 수수료 조건', '12%', '3년 차 커머스 매출이 1/4로', '판매자 3~5곳 입점 조건 협상'),
        ('거주 중 재이용·신규 유입비', '재이용 50%, 나머지는 이사 1건 광고비와 같음', 'CARE 손익', '1단계 고객 입주 6개월 뒤 재문의율, 거주 중 고객 따로 모집'),
    ]
    for i, row in enumerate(meas):
        for j, v in enumerate(row):
            c = ms.cell(row=4 + i, column=1 + j, value=v); c.alignment = WRAP; c.border = BOX
    for col, w in zip('ABCD', (34, 40, 26, 44)): ms.column_dimensions[col].width = w
    ms['A12'] = '이사 연결은 성과 수수료를 빼고 정액으로 둠(화물자동차 운수사업법 개정 2026-08-26 국회 통과, 무허가 유상 중개 금지). 정액 허용 여부도 법 검토 필요'; ms['A12'].font = GREY

    # ---------------- 바뀐 점
    ch_ = wb.create_sheet('v1과 달라진 점')
    ch_['A1'] = 'v2 → v3(2026-11-29, 사용자 결정)'; ch_['A1'].font = TITLE
    changes = [
        ('IMPROVE 삭제', '방 재구성·수납 영역을 뺌. 거주 중 확장은 CARE(욕실·설비 보수)만. 덱 31·32장의 IMPROVE 표기는 별도 논의'),
        ('계획 이용료 삭제', '고객은 공간 계획에 돈을 내지 않음. 고객 매출 0, 돈은 업체·판매자·제휴처가 냄'),
        ('매출 계정', '① 중개 수수료 ② 커머스 수수료 ③ 제휴처 이용료로 나눔. 커머스는 다른 줄에 섞지 않음. 영역별(MOVE·CARE)은 참고 줄로'),
        ('결정 스위치', 'IMPROVE 셀프 진행 스위치 삭제. 커머스 입점 전환, 제휴처 이용료, 데이터 자동화 효과 3개'),
        ('v2에서 이어진 것', '보수·기본안, CARE 유입비(신규 50%), 이사 1건 거래액, 손익분기 프로젝트 수'),
    ]
    hdr(ch_, 3, ['바뀐 곳', '내용'])
    for i, (a, b) in enumerate(changes):
        ch_.cell(row=4 + i, column=1, value=a).border = BOX
        c = ch_.cell(row=4 + i, column=2, value=b); c.alignment = WRAP; c.border = BOX
    ch_.column_dimensions['A'].width = 20
    ch_.column_dimensions['B'].width = 100

    wb.move_sheet('손익', offset=-2)
    wb.active = 0
    wb.save(out)
    print('saved', out)


if __name__ == '__main__':
    build(sys.argv[1])
