# -*- coding: utf-8 -*-
"""ROOMOVE 3개년 BM 엑셀 v4 (2026-11-29)

v3(build_bm_3y_v3.py)에서 바뀐 것 (사용자 결정 2026-11-29)
- 커머스 입점 수수료 12% → 2년 차 6%, 3년 차 10%(스마트스토어 약 3~6%, 공정위 온라인몰 평균 실질수수료율 10.0%, 쿠팡 가구 10.8%)
- 기존 이사 고객 재구매 커머스 추가: 커머스 수수료만, 지난해까지 쌓인 이사 고객만(유입비 0), 매니저 없음
- 근거: 리서치/시뮬레이션/ROOMOVE 확장 사업범위·수익모델 2026-11-29.md
- 확장 축 스위치(2026-11-29): "커머스 중심"(기존) / "정기 서비스 중심"(커머스는 3년 내내 제휴 3%,
  입주 후 정기 홈서비스 중개 수수료). 계산 시트 아래에 두 축을 고정해 다시 계산한 비교 블록을 두고 요약에 나란히 보임

사용: python 20-ROOMOVE/tools/build_bm_3y_v4.py <출력 xlsx>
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
     '예: 연도별 "입점 판매 수수료율" 적용 / 아니오: "커머스 제휴 수수료율" 유지. 덱 7장 "중립적 조합" 주장과 맞는 쪽은 아니오'),
    ('sw_pfee', '제휴처(건설사·관리·중개)에서 월 이용료 받기', '예',
     '아니오면 Updater처럼 제휴처 무료(업체 자료). 제휴처 확보비는 그대로 듦'),
    ('sw_auto', '해결 사례 데이터로 매니저 시간 줄이기(자동화율 적용)', '예',
     '아니오면 자동화율 0%(매니저 처리 건수가 늘지 않는 경우). 덱 29장 "검증할 가설"'),
    ('sw_axis', '3년 확장 축', '커머스 중심',
     '커머스 중심: 위 입점 판매 스위치대로. 정기 서비스 중심: 커머스는 3년 내내 제휴(소개만 3%, PG 없음), 입주 후 정기 홈서비스(청소·세척·점검) 중개 수수료를 더함(가정 ⑩). 요약 "확장 축 비교"는 이 선택과 상관없이 두 축을 모두 보임',
     '커머스 중심,정기 서비스 중심'),
]
REG_DOC = '정기 홈서비스 근거 2026-11-29'

# ---------------- 공통 가정 (한 값)
COMMON = [
    ('#', '① 트래픽·가입 전환'),
    ('v1', '첫 달 방문 수', '회/월', 'cnt', 3000, '팀 추정(근거 없음)', '근거 없음. 목업 페이지 방문 실측으로 확인'),
    ('vg', '방문 수 월 성장률', '%/월', 'pct', 0.08, '팀 추정(근거 없음)', '근거 없음. 참고: 짐싸 누적 이사 신청 매년 2배+, 청소연구소 초기 신규 고객 월 20%+(회사 발표, 경쟁사 초기 성장 경로 2026-11-29)'),
    ('vcap', '월 방문 수 상한', '회/월', 'cnt', 40000, '팀 추정(근거 없음)', '3년 차 고객이 덱 SOM 수준이 되도록 맞춘 값'),
    ('c1', '방문 → 회원가입', '%', 'pct', 0.06, '업체 자료(해외)', '랜딩페이지 방문 → 가입·신청 전환율 중앙값 6.6%, 전문 서비스(집수리 포함) 6.1%, 상위 25% 14.1% 이상(Unbounce 2024 벤치마크). 국내 O2O 수치는 못 찾음'),
    ('c2', '회원가입 → 공간 계획 생성', '%', 'pct', 0.40, '팀 추정(근거 없음)', '근거 없음. 국내·해외 공개 수치 못 찾음(2026-11-29 딥리서치). MVP에서 측정'),
    ('c3', '공간 계획 → 거래 프로젝트', '%', 'pct', 0.30, '팀 추정(근거 없음)', '숨고·짐싸·집닥 요청 → 계약 전환율 공개 수치 없음. 참고: 미국 HomeAdvisor·Angi 리드의 계약 전환 8~15%(업체 블로그, 신뢰도 낮음). MVP에서 측정'),
    ('paid', '자체 유입 중 유료 광고 비중', '%', 'pct', 0.70, '업체 자료(해외)', 'Angi 서비스 요청의 약 1/3 직접 유입, 비브랜드 검색 약 5%, 제휴 약 6%, 나머지 약 56% 유료 광고 등(2026년 3분기 실적발표, 나머지는 뺄셈 추정). 오늘의집: 유료 유입은 자연 유입보다 전환율 낮음(2022 인터뷰). 근거상 50~60%'),
    ('cpc', '유료 방문 1회당 광고비', '원', 'won', 2000, '팀 추정(근거 없음)', '이사·입주 키워드 클릭당 단가 공개 수치 못 찾음(기존 "인테리어 수천~2만 원"은 검증에서 기각). 네이버 검색광고 키워드 도구로 직접 조회 필요'),
    # 안내 문구(입력값 아님, 계산에 안 씀). 사용자 결정 2026-11-29: 문구만, 클릭당 광고비 값은 그대로
    ('!', "광고 운영 원칙: 이사업체 핵심 키워드('포장이사·입주청소' 등) 상위 자리는 사지 않고, 준비형 키워드('이사 준비', '새집 가구 배치' 등)와 SNS로 모은다. "
          "상위 자리를 사면 클릭당 약 6,200원이 되고 3년 차 영업이익이 약 1.1억 줄어든다(클릭당 광고비 추정 2026-11-29)."),
    ('#', '② 이사(MOVE) 1건: 서비스 중개 수수료'),
    ('cl_use', '[이사] 입주청소 이용률', '%', 'pct', 0.70, '팀 추정(근거 없음)', '근거 없음. 참고: 헬로입주 "신축 입주자 입주청소 90% 이상"(업체 자체 주장, 표본 미공개)'),
    ('cl_gmv', '[이사] 입주청소 1건 거래액(32평)', '원', 'won', 350000, '업체 자료', R_PRICE + ' 3-1 (30만~45만 원)'),
    ('cl_take', '[이사] 입주청소 수수료율', '%', 'pct', 0.10, '가정', '청소 중개 20~35% 보도(2019)보다 낮게. 업체 인터뷰 필요'),
    ('pt_use', '[이사] 부분시공 이용률', '%', 'pct', 0.30, '팀 추정(근거 없음)', '근거 없음. 참고: 헬로입주 "줄눈 70% 이상"(업체 자체 주장). 28장 759만 원은 이용률 100%에 가까운 값'),
    ('pt_gmv', '[이사] 부분시공 1건 거래액', '원', 'won', 4000000, '팀 추정(근거 없음)', '근거 없음. 범위 200만(줄눈·탄성코트 묶음)~800만 원의 중간. 1,500만 원 미만 경미 공사'),
    ('pt_take', '부분시공·보수 수수료율(이사·CARE 공통)', '%', 'pct', 0.03, '가정', '팀 초안 3%. 오늘의집은 정액 광고 월 20만~80만 원(2022)'),
    ('mv_use', '[이사] 이사 업체 연결 이용률', '%', 'pct', 0.70, '팀 추정(근거 없음)', '근거 없음'),
    ('mv_gmv', '[이사] 포장이사 1건 거래액(30평대)', '원', 'won', 1200000, '업체 자료', R_PRICE + ' 3-1 (90만~170만 원). 거래액 계산에만 씀'),
    ('mv_fix', '[이사] 이사 제휴 정액(건당, 성과 수수료 아님)', '원', 'won', 60000, '가정', '화물법상 운송주선 위험 → 성과 수수료 제외. 정액 허용 여부 법 검토 필요. ' + R_PRICE + ' 5-1'),
    ('leak', '직거래 이탈(서비스 수수료 중 못 받는 비율)', '%', 'pct', 0.10, '팀 추정(근거 없음)', '근거 없음. 숨고·크몽은 약관으로 직거래 제재(수익모델·규제 검증 6절)'),
    ('#', '③ 커머스'),
    ('buy', '[이사] 커머스 구매 가구 비율', '%', 'pct', 0.40, '가정', '측정 필요(MVP 실거래). 미국 이사 1년 안 가구·장식 구매 47%(Porch 설문)'),
    ('aff_take', '커머스 제휴 수수료율(스위치 아니오일 때)', '%', 'pct', 0.03, '업체 자료', '아마존 제휴 가구·주거 3%(공식 수수료표)'),
    ('#', '④ CARE(욕실·설비 보수)'),
    ('care_gmv', '[CARE] 욕실·설비 보수 1건 거래액', '원', 'won', 4800000, '업체 자료(신뢰도 낮음)', '욕실 리모델링 사례 407.7만 원(블로그), 계산기 중간값 565만 원(glasswallet). 1,500만 원 미만'),
    ('care_load', '[CARE] 매니저 부하(이사 1건=1)', '배', 'dec', 0.8, '가정', '전문가 현장 진단·자재·시공 일정 조율'),
    ('#', '⑤ 거주 중 재이용·재구매·회원(MAU)'),
    ('reuse', '거주 중 프로젝트 중 기존 고객 재이용 비중', '%', 'pct', 0.5, '가정', '나머지는 신규 고객이라 자체 유입 1건 광고비만큼 듦. 1단계 고객 입주 6개월 뒤 재문의율로 측정'),
    ('rb_rate', '[재구매] 지난해까지 쌓인 이사 고객 중 한 해에 다시 사는 비율', '%', 'pct', 0.2, '가정', '국내 근거 없음. 미국은 집 산 뒤 2·3년 차에도 가구 지출이 이사 안 한 가구보다 연 360~380달러 많음(NAHB). MVP 후 재구매율 측정'),
    ('rb_basket', '[재구매] 1회 구매 목록', '원', 'won', 740000, '가정', '덱 19장 공간별 구매 목록 예시(책상·수납장·조명). 커머스 수수료만 잡고 유입비·매니저비 없음'),
    # 회원·MAU
    ('act_m', '[MAU] 신규 회원이 활발히 쓰는 기간', '개월', 'dec', 3, '가정', '덱 26장 이사 준비 타임라인(3개월 전 계획 → 입주 후 배송·설치). 덱 27장 타깃은 이사 1~3개월 전'),
    ('mau_rate', '[MAU] 기존 회원 월 활성률(MAU ÷ 누적 이용자)', '%', 'pct', 0.07, '업계 비교', '오늘의집 MAU 322만(2022.12, 와이즈앱) ÷ 누적 다운로드 3,000만(2023, 회사 발표) ≈ 11%, Thumbtack iOS MAU 약 100만 ÷ 누적 설치 2,420만 ≈ 4%(AppGoblin 추정). 두 값의 중간 약 7%. 시점·지표가 달라 참고용'),
    ('#', '⑥ 제휴처(B2B)'),
    ('p_fee', '제휴처 월 이용료(스위치 예일 때)', '원/월', 'won', 300000, '가정', 'Updater는 운영자 무료(업체 자료). 받을 수 있는지 측정'),
    ('p_cac', '제휴처 1곳 확보비', '원', 'won', 1000000, '팀 추정(근거 없음)', '근거 없음'),
    ('p_act', '제휴처 연중 평균 가동 비율', '%', 'pct', 0.5, '가정', '연중 순차 확보 가정'),
    ('#', '⑦ 운영 비용'),
    ('mg_cap', '매니저 1명 월 처리 건수(자동화 0%)', '건/월', 'cnt', 20, '가정', '웨딩플래너 월 8~10건(인터뷰 1건). MVP 실측 1순위'),
    ('mg_cost', '매니저 1명 월 비용(부담 포함)', '원/월', 'won', 2300000, '가정', '사용자 수정(2026-11-29) 230만 원. 이전 값: 급여 350만 원 × 1.2 = 420만 원'),
    ('var_rate', '정산·분쟁 충당(매출 대비)', '%', 'pct', 0.02, '가정', '파손·추가 요금 분쟁 대응, 환불·정산 오차. 근거 없음, MVP에서 분쟁 건수·금액 측정'),
    ('var_case', '프로젝트 1건 운영 변동비(알림톡·통화)', '원', 'won', 3000, '팀 추정(근거 없음)', '근거 없음(알림톡·통화·요청서 비용)'),
    ('hc_cost', '고정 인력 1명 월 비용(부담 포함)', '원/월', 'won', 5500000, '팀 추정(근거 없음)', '근거 없음'),
    ('etc', '서버,법무,사무,AI구독 등 월 고정비', '원/월', 'won', 4000000, '팀 추정(근거 없음)', '근거 없음. 사용자가 AI 구독 포함으로 항목 확대(2026-11-29)'),
    ('dev', '초기 개발비(1년차 한 번)', '원', 'won', 4000000, '가정', '사용자 수정(2026-11-29) 400만 원. 이전 값 7,000만 원(팀 추정)'),
    ('#', '⑧ 시장 규모(점유율 계산용)'),
    ('mkt_moves', '연간 이사 가구', '가구', 'cnt', 3510000, '추정', '일반가구 2,249.5만 × 현재 집 거주 2년 이내 31.2% ÷ 2(덱 28장, 인구주택총조사·주거실태조사)'),
    ('mkt_target', '타깃 가구(연)', '가구', 'cnt', 351000, '가정', '이사 가구 × 타깃 조건 10%(덱 28장 SAM)'),
    ('som', '덱 SOM(타깃 가구 대비)', '%', 'pct', 0.01, '가정', '덱 28장: 타깃 가구의 1%'),
    ('#', '⑨ PG 결제 수수료(그해 우리 앱 결제액 구간에 따라 자동 적용)'),
    ('pgt1', 'PG 구간 경계 1: 영세(이하)', '원/년', 'won', 300000000, '공식 자료', '금융위 영세가맹점 기준 연 카드매출 3억 원 이하'),
    ('pgt2', 'PG 구간 경계 2: 중소1(이하)', '원/년', 'won', 500000000, '공식 자료', '금융위 중소가맹점 3억 초과~5억 이하'),
    ('pgt3', 'PG 구간 경계 3: 중소2(이하)', '원/년', 'won', 1000000000, '공식 자료', '5억 초과~10억 이하'),
    ('pgt4', 'PG 구간 경계 4: 중소3(이하)', '원/년', 'won', 3000000000, '공식 자료', '10억 초과~30억 이하. 넘으면 일반'),
    ('pg1', 'PG 수수료율: 영세(경계 1 이하)', '%', 'pct', 0.0177, '업체 자료', '네이버 스마트스토어 신용카드 결제수수료 구간(2025-10, VAT 별도, 수수료 계산 사이트 정리 2차 자료). 구간은 금융위 영세·중소가맹점 기준(연 카드매출). 우리 앱이 결제를 받으면 결제액 전체가 카드매출. PG사 견적으로 확인'),
    ('pg2', 'PG 수수료율: 중소1', '%', 'pct', 0.0233, '업체 자료', '같은 자료'),
    ('pg3', 'PG 수수료율: 중소2', '%', 'pct', 0.0248, '업체 자료', '같은 자료'),
    ('pg4', 'PG 수수료율: 중소3', '%', 'pct', 0.0273, '업체 자료', '같은 자료'),
    ('pg5', 'PG 수수료율: 일반(경계 4 초과)', '%', 'pct', 0.033, '업체 자료', '같은 자료'),
    ('#', '⑩ 정기 홈서비스(확장 축 = 정기 서비스 중심일 때만 계산에 씀). 근거: 리서치/확장/' + REG_DOC + '.md 7절 추천값'),
    ('reg_start', '[정기] 시작 연차', '년 차', 'cnt', 2, '팀 추정(근거 없음)', '1단계(1년 차)에 모은 청소·시공 업체 네트워크를 2년 차부터 정기 서비스에 씀'),
    ('reg_load', '[정기] 매니저 부하(이사 1건=1, 정기 이용 1회 기준)', '배', 'dec', 0.05, '팀 추정(근거 없음)', '앱 예약·업체 직접 방문이라 이사 관리보다 손이 훨씬 덜 감. 방문 원가는 업체가 지고 우리는 건당 운영비·정산·분쟁 충당만(연결 방식, 근거 문서 6절)'),
    ('reg1_conv', '[정기 청소] 전환율(지난해까지 이사 고객 중 정기 청소 시작)', '%', 'pct', 0.05, '팀 추정(해외 참고값)', '범위 2~10%. Frontdoor 미국 기존주택 거래의 5~6%에 주택 보증 동시 판매(실적 발표). 국내 근거 없음. 중개인이 계약 때 붙여 파는 구조라 상한 쪽 참고값. ' + REG_DOC + ' 2·7절'),
    ('reg1_churn', '[정기 청소] 월 이탈률(약정 없음)', '%/월', 'pct', 0.04, '업체 자료(신뢰도 낮음)', '범위 3~6%. 청소 업계 참고값 월 3~5%(업체 자료), 평균 유지 약 25개월. ' + REG_DOC + ' 3절'),
    ('reg1_price', '[정기 청소] 1회 단가(4시간)', '원', 'won', 59900, '업체 자료', '미소 정기 5만9,900원(공식 요금), 청소연구소 6만5,000원. ' + REG_DOC + ' 1절'),
    ('reg1_freq', '[정기 청소] 고객 1명 연 이용 횟수', '회/년', 'dec', 24, '팀 추정(주기는 업체 자료)', '월 2회. 매주 52·격주 26·4주 13회가 섞임, 섞이는 비율은 근거 없음. ' + REG_DOC + ' 7절'),
    ('reg1_take', '[정기 청소] 중개 수수료율', '%', 'pct', 0.15, '업체 자료(신뢰도 낮음)', '범위 10~22%. Handy 15~20%(제3자 설명), 청소연구소 요금·매니저 시급 차이 약 22%(팀 계산). ' + REG_DOC + ' 4절'),
    ('reg1_leak', '[정기 청소] 직거래 이탈', '%', 'pct', 0.20, '학술 자료 + 팀 추정', '범위 10~30%. 반복 청소는 직거래 이탈이 가장 큼(유럽 청소 플랫폼, 우회 없었으면 건수 +24%). 공통 직거래 이탈 10%보다 높게. ' + REG_DOC + ' 0·7절'),
    ('reg2_conv', '[연 1회형 관리] 전환율(에어컨·세탁기 세척, 방역)', '%', 'pct', 0.10, '팀 추정(근거 없음)', '범위 5~20%. 국내·해외 근거 없음. 단건이라 시작 문턱이 낮다고 봄. ' + REG_DOC + ' 7절'),
    ('reg2_churn', '[연 1회형 관리] 월 이탈률', '%/월', 'pct', 0.02, '공시(해외)', '범위 1.5~3%. Frontdoor 연 유지율 79.7%(2026년 3분기) → 월 약 1.9%. ' + REG_DOC + ' 3절'),
    ('reg2_price', '[연 1회형 관리] 1회 평균 단가', '원', 'won', 63600, '업체 자료 + 팀 계산', '(에어컨 세척 10만 원 × 2대 + 세탁기 세척 12만 원 × 0.5회 + 방역 3만 원 × 3회) ÷ 5.5회 ≈ 6만3,600원, 고객 1명 연 약 35만 원. ' + REG_DOC + ' 1·7절'),
    ('reg2_freq', '[연 1회형 관리] 고객 1명 연 이용 횟수', '회/년', 'dec', 5.5, '팀 추정', '에어컨 연 1회 × 2대 + 세탁기 2년에 1회 + 방역 연 3회(세스코 4개월 주기). ' + REG_DOC + ' 7절'),
    ('reg2_take', '[연 1회형 관리] 중개 수수료율', '%', 'pct', 0.10, '팀 추정(근거 없음)', '범위 5~15%. 입주청소 수수료율 10%와 같게. ' + REG_DOC + ' 7절'),
    ('reg2_leak', '[연 1회형 관리] 직거래 이탈', '%', 'pct', 0.10, '팀 추정(근거 없음)', '연 1~3회라 업체가 바뀌기 쉬워 이탈이 작다고 봄(근거 문서 6절). 공통 직거래 이탈과 같은 10%'),
]

# ---------------- 연도별 가정: (키, 항목, 단위, fmt, 보수[3], 기본[3], 근거)
YEARLY = [
    ('ramp', '자체 유입 가동 비율(1년 차 상반기 MVP)', '%', 'pct', [0.5, 1, 1], [0.5, 1, 1], '32장 1단계: MVP 10~15가구 후 출시'),
    ('pshare', '제휴 채널 유입 비중(이사 프로젝트 중)', '%', 'pct', [0, 0, 0], [0, 0.3, 0.5], '27장 채널 후보(입주 커뮤니티·부동산 계약 직후·건설사·CJ 채널). 확정 제휴 없음'),
    ('care_ratio', 'CARE 프로젝트(이사 프로젝트 대비)', '%', 'pct', [0, 0, 0.1], [0, 0, 0.1], '32장 3단계. 수요는 가정'),
    ('basket', '[이사] 커머스 구매 목록(구매 가구 1곳)', '원', 'won', [740000] * 3, [740000, 2000000, 3000000],
     '19장 예시 74만 원 / 기본안은 가구·가전 포함 확대 가정. 오늘의집 무빙패스 적립 구간 100만·200만~300만·300만~1,000만 원(언론)'),
    ('ctake', '입점 판매 수수료율(스위치 예일 때)', '%', 'pct', [0.03, 0.06, 0.10], [0.03, 0.06, 0.10], '1년 차 제휴 3% → 2년 차 6%(스마트스토어 유입+결제 약 3~6%) → 3년 차 10%(공정위 2025 실태조사 온라인몰 실질수수료율 10.0%, 쿠팡 가구 10.8%). 오늘의집 10~23%는 신뢰도 낮음'),
    ('partners', '제휴처 수(연중 평균)', '곳', 'cnt', [0, 6, 24], [0, 6, 24], '가정'),
    ('auto', '자동화율(매니저 처리 건수 상승, 스위치 예일 때)', '%', 'pct', [0, 0.2, 0.4], [0, 0.2, 0.4], '29장 해결 사례 축적 → 계획 작성 시간 감소(가설)'),
    ('hc', '고정 인력(개발·기획·영업)', '명', 'cnt', [4, 5, 6], [4, 5, 6], '팀 추정(근거 없음)'),
]

# ---------------- 큰 가정 표시(인건비 제외). 근거: 리서치/시뮬레이션/ROOMOVE 큰 가정 5개 2026-11-29.md
# 민감도 = 처음 값(기본안, 자동화율 처음 값) 기준 가정 하나를 ±20% 바꿨을 때 3년 차 영업이익 변화
BIG_FILL = PatternFill('solid', fgColor='E4DFEC')  # 연보라: 주황(처음 값과 다름)·노랑(스위치)과 구분
BIG_FONT = Font(bold=True, color='5B2C83')
BIG = {
    'ctake': ('★', '① 이사 1건 매출', '±1.25'),
    'paid': ('★', '② 이사 1건 확보 비용', '±1.10'),
    'cpc': ('★', '② 이사 1건 확보 비용', '±1.10'),
    'vg': ('★', '④ 이사 고객 수', '±0.97'),
    'basket': ('★', '① 이사 1건 매출', '±0.90'),
    'buy': ('★', '① 이사 1건 매출', '±0.90'),
    'c1': ('☆', '② 이사 1건 확보 비용', '±0.56'),
    'c2': ('☆', '② 이사 1건 확보 비용', '±0.56'),
    'c3': ('☆', '② 이사 1건 확보 비용', '±0.56'),
    'pshare': ('☆', '② 이사 1건 확보 비용', '±0.55'),
    'v1': ('☆', '④ 이사 고객 수', '±0.50'),
    'pt_take': ('☆', '① 이사 1건 매출', '±0.46'),
}
BIG_HDR = '큰 가정(3년 차 영업이익 ±억)'

COLS = {'A': ['C', 'D', 'E'], 'B': ['F', 'G', 'H']}
SC_LABEL = ['보수 1년 차', '보수 2년 차', '보수 3년 차', '기본 1년 차', '기본 2년 차', '기본 3년 차']


def hdr(ws, r, vals, start=1):
    for i, v in enumerate(vals):
        c = ws.cell(row=r, column=start + i, value=v)
        c.fill, c.font, c.border = HDR_FILL, HDR_FONT, BOX
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)


SEL = '계산!$K$5'  # 시나리오 이름(드롭다운이 계산!K4에 1·2를 넣음)
F_EOK = '#,##0.0;(#,##0.0);"-"'
F_PCT = '0.0%;(0.0%);"-"'
F_CNT = '#,##0;(#,##0);"-"'
YEARS = ['1년 차E', '2년 차E', '3년 차E']
TOPLINE = Border(top=Side(style='thin', color='000000'))
HDRLINE = Border(bottom=Side(style='medium', color='000000'))
SECFILL = PatternFill('solid', fgColor='F2F2F2')
ITAL = Font(italic=True, color='595959')


def report_sheets(wb, R, N, RX):
    """계산 엔진에서 선택 시나리오만 뽑아 주식 리포트식 추정 표로 보여 줌"""
    from openpyxl.chart.series import SeriesLabel
    eng_ws = wb['계산']
    eng_ws['J1'] = '시나리오 목록'; eng_ws['K1'] = '기본'; eng_ws['K2'] = '보수'
    eng_ws['J4'] = '선택 번호(드롭다운 연결)'; eng_ws['K4'] = 1
    eng_ws['J5'] = '선택 시나리오(이름: 시나리오)'; eng_ws['K5'] = '=IF($K$4=2,$K$2,$K$1)'
    eng_ws['J6'] = '1억(이름: 억)'; eng_ws['K6'] = 100000000; eng_ws['J6'].font = GREY
    from openpyxl.workbook.defined_name import DefinedName
    wb.defined_names['시나리오'] = DefinedName('시나리오', attr_text='계산!$K$5')
    wb.defined_names['억'] = DefinedName('억', attr_text='계산!$K$6')
    for a in ('J1', 'J4', 'J5'): eng_ws[a].font = GREY

    def pk(key, y):
        a, b = 'CDE'[y - 1], 'FGH'[y - 1]
        return f'IF(시나리오="보수",계산!{a}{R[key]},계산!{b}{R[key]})'

    def eng(key, sc, y):
        col = 'CDEFGH'[(0 if sc == '보수' else 3) + y - 1]
        return f'계산!${col}${R[key]}'

    def sheet(name, title, unit_note):
        ws = wb.create_sheet(name)
        ws.sheet_view.showGridLines = False
        ws['A1'] = title; ws['A1'].font = TITLE
        ws['A2'] = unit_note; ws['A2'].font = GREY
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 8
        for col in 'CDE': ws.column_dimensions[col].width = 13
        ws.column_dimensions['F'].width = 56
        return ws

    def head(ws, r, label):
        vals = [label, '단위'] + YEARS + ['비고']
        for i, v in enumerate(vals):
            c = ws.cell(row=r, column=1 + i, value=v)
            c.font = BOLD; c.border = HDRLINE
            c.alignment = Alignment(horizontal='left' if i in (0, 5) else 'right')

    def write(ws, r, spec):
        for item in spec:
            label, unit, kind = item[0], item[1], item[2]
            if kind == 'sec':
                ws.cell(row=r, column=1, value=label).font = BOLD
                for cc in range(1, 7): ws.cell(row=r, column=cc).fill = SECFILL
                r += 1
                continue
            _, _, _, fn, fmt, style, note = item
            st = style.split()
            ind = 2 if 'i2' in st else (1 if 'i1' in st else 0)
            ws.cell(row=r, column=1, value=label).alignment = Alignment(indent=ind)
            ws.cell(row=r, column=2, value=unit).font = GREY
            for y in (1, 2, 3):
                cell = ws.cell(row=r, column=2 + y, value=fn(y))
                cell.number_format = fmt
                cell.alignment = Alignment(horizontal='right')
            ws.cell(row=r, column=6, value=note).font = GREY
            for cc in range(1, 6):
                cell = ws.cell(row=r, column=cc)
                if 'b' in st: cell.font = BOLD
                if 'it' in st: cell.font = ITAL
                if 'top' in st: cell.border = TOPLINE
            r += 1
        return r

    def E(k):
        return lambda y: f'={pk(k, y)}/억'

    def N_(k):
        return lambda y: f'={pk(k, y)}'

    def yoy(k):
        return lambda y: None if y == 1 else f'=IFERROR({pk(k, y)}/{pk(k, y - 1)}-1,"n/a")'

    def yoy_pl(k):
        def f(y):
            if y == 1:
                return None
            a, b = pk(k, y - 1), pk(k, y)
            return (f'=IF(AND({a}<0,{b}<0),IF({b}<{a},"적자확대","적자축소"),'
                    f'IF(AND({a}<0,{b}>=0),"흑자전환",IF(AND({a}>=0,{b}<0),"적자전환",{b}/{a}-1)))')
        return f

    def ratio(a, b):
        return lambda y: f'=IFERROR({pk(a, y)}/{pk(b, y)},0)'

    cogs = lambda y: f'=({pk("mgc", y)}+{pk("pg", y)}+{pk("var", y)})/억'
    gp = lambda y: f'=({pk("rev", y)}-{pk("mgc", y)}-{pk("pg", y)}-{pk("var", y)})/억'
    sga = lambda y: f'=({pk("ads", y)}+{pk("lvcac", y)}+{pk("pcac", y)}+{pk("fix", y)})/억'
    adv = lambda y: f'=({pk("ads", y)}+{pk("lvcac", y)})/억'

    # ---------------- 손익계산서
    ws = sheet('손익계산서', 'ROOMOVE 추정 손익계산서',
               '(단위: 억원, %) 음수는 괄호. 시나리오는 오른쪽 위 드롭다운에서 선택(모든 보고 시트가 같이 바뀜). 모든 값은 당사 추정이며 MVP 결과로 다시 산정')
    ws['E1'] = '시나리오 ▶'; ws['E1'].font = BOLD; ws['E1'].alignment = Alignment(horizontal='right')
    ws['F1'].fill = SW_FILL
    head(ws, 4, '(억원)')
    spec = [
        ('매출액', '억원', 'row', E('rev'), F_EOK, 'b', '판매 대금이 아니라 수수료·이용료만 매출(순액)'),
        ('  YoY', '%', 'row', yoy('rev'), F_PCT, 'it', ''),
        ('중개 수수료', '억원', 'row', E('r_fee'), F_EOK, 'i1', '업체가 냄'),
        ('이사 고객(청소·부분시공·이사 정액)', '억원', 'row', E('r_svc'), F_EOK, 'i2', '이사는 성과 수수료 아닌 정액(화물법)'),
        ('CARE 보수 공사', '억원', 'row', E('r_care'), F_EOK, 'i2', ''),
        ('커머스 수수료', '억원', 'row', E('r_comt'), F_EOK, 'i1', f'="판매자가 냄. 적용 수수료율 "&TEXT({pk("ctk", 1)},"0%")&" → "&TEXT({pk("ctk", 2)},"0%")&" → "&TEXT({pk("ctk", 3)},"0%")'),
        ('이사 구매 목록', '억원', 'row', E('r_com'), F_EOK, 'i2', ''),
        ('기존 고객 재구매', '억원', 'row', E('r_rb'), F_EOK, 'i2', '유입비·매니저비 없음'),
        ('정기 서비스 수수료', '억원', 'row', E('r_reg'), F_EOK, 'i1', f'="입주 후 정기 홈서비스 중개(업체가 냄). 확장 축 지금 "&{N["sw_axis"]}&", 커머스 중심이면 0"'),
        ('제휴처 이용료(B2B)', '억원', 'row', E('r_p'), F_EOK, 'i1', '건설사·관리회사·중개사(스위치)'),
        ('매출원가', '억원', 'row', cogs, F_EOK, 'b top', '서비스 원가 = 매니저 인건비 + PG 결제 수수료 + 정산·분쟁 충당·건당 운영비'),
        ('매니저 인건비', '억원', 'row', E('mgc'), F_EOK, 'i1', ''),
        ('PG 결제 수수료', '억원', 'row', E('pg'), F_EOK, 'i1', f'="결제액 구간별 수수료율 "&TEXT({pk("pg_rt", 1)},"0.0%")&" → "&TEXT({pk("pg_rt", 2)},"0.0%")&" → "&TEXT({pk("pg_rt", 3)},"0.0%")&"(서비스 중개는 업체 직접 결제라 0)"'),
        ('정산·분쟁 충당·건당 운영비', '억원', 'row', E('var'), F_EOK, 'i1', f'="매출 × "&TEXT({N["var_rate"]},"0%")&" + 건당 "&TEXT({N["var_case"]},"#,##0")&"원"'),
        ('매출총이익', '억원', 'row', gp, F_EOK, 'b top', ''),
        ('  GPM', '%', 'row', lambda y: f'=IFERROR(({pk("rev", y)}-{pk("mgc", y)}-{pk("pg", y)}-{pk("var", y)})/{pk("rev", y)},0)', F_PCT, 'it', ''),
        ('판관비', '억원', 'row', sga, F_EOK, 'b top', ''),
        ('광고선전비(고객 유입)', '억원', 'row', adv, F_EOK, 'i1', '자체 유입 광고 + CARE 신규 고객 유입'),
        ('제휴처 확보비', '억원', 'row', E('pcac'), F_EOK, 'i1', ''),
        ('고정 인건비', '억원', 'row', E('f_hc'), F_EOK, 'i1', '개발·기획·영업'),
        ('서버·법무·사무·AI', '억원', 'row', E('f_etc'), F_EOK, 'i1', ''),
        ('초기 개발비', '억원', 'row', E('f_dev'), F_EOK, 'i1', '1년 차 한 번'),
        ('영업이익', '억원', 'row', E('op'), F_EOK, 'b top', ''),
        ('  OPM', '%', 'row', ratio('op', 'rev'), F_PCT, 'it', ''),
        ('누적 영업손익', '억원', 'row', E('cum'), F_EOK, 'b top', '3년간 필요한 자금 규모의 하한'),
        ('비용 비율', '', 'sec'),
        ('광고선전비 ÷ 매출', '%', 'row', lambda y: f'=IFERROR(({pk("ads", y)}+{pk("lvcac", y)})/{pk("rev", y)},0)', F_PCT, '', '숨고 2025년 32%(DART)'),
        ('매니저 인건비 ÷ 매출', '%', 'row', ratio('mgc', 'rev'), F_PCT, '', ''),
        ('커머스 수수료 ÷ 매출', '%', 'row', ratio('r_comt', 'rev'), F_PCT, '', '가장 근거가 약한 매출의 비중'),
        ('정기 서비스 수수료 ÷ 매출', '%', 'row', ratio('r_reg', 'rev'), F_PCT, '', '확장 축 = 정기 서비스 중심일 때만'),
    ]
    write(ws, 5, spec)
    ws.freeze_panes = 'C5'

    # ---------------- 핵심지표
    ws = sheet('지표값', 'ROOMOVE 핵심 지표(KPI)', '시나리오는 오른쪽 위 드롭다운에서 선택(모든 보고 시트가 같이 바뀜)')
    ws['E1'] = '시나리오 ▶'; ws['E1'].font = BOLD; ws['E1'].alignment = Alignment(horizontal='right')
    ws['F1'].fill = SW_FILL
    head(ws, 4, '')
    spec = [
        ('트래픽·회원', '', 'sec'),
        ('방문 수(연)', '회', 'row', N_('visits'), F_CNT, '', f'="첫 달 "&TEXT({N["v1"]},"#,##0")&"회, 월 "&TEXT({N["vg"]},"0%")&" 성장, 상한 "&TEXT({N["vcap"]},"#,##0")&"회"'),
        ('연말 월 방문 수', '회', 'row', N_('mvis'), F_CNT, '', '비회원 포함, MAU의 상한'),
        ('누적 회원(연말)', '명', 'row', N_('mem'), F_CNT, 'b', '자체 가입 + 제휴 채널 고객'),
        ('MAU(연평균)', '명', 'row', N_('mau'), F_CNT, 'b', f'="신규 회원 "&{N["act_m"]}&"개월 + 기존 회원 × "&TEXT({N["mau_rate"]},"0%")&"(업계 4~11%)"'),
        ('  MAU ÷ 누적 회원', '%', 'row', N_('mau_r'), F_PCT, 'it', ''),
        ('거래', '', 'sec'),
        ('이사 프로젝트', '건', 'row', N_('mv'), F_CNT, 'b', ''),
        ('  YoY', '%', 'row', yoy('mv'), F_PCT, 'it', ''),
        ('그중 제휴 채널', '건', 'row', lambda y: f'={pk("mv", y)}-{pk("own", y)}', F_CNT, 'i1', ''),
        ('CARE 보수 프로젝트', '건', 'row', N_('care'), F_CNT, '', ''),
        ('기존 고객 재구매', '건', 'row', N_('rb'), F_CNT, '', f'="지난해까지 이사 고객 × "&TEXT({N["rb_rate"]},"0%")'),
        ('정기 청소 활성 고객(연평균)', '명', 'row', N_('reg1_avg'), F_CNT, '', f'="이사 고객 × 전환율 "&TEXT({N["reg1_conv"]},"0%")&", 월 이탈 "&TEXT({N["reg1_churn"]},"0%")&", 연 "&{N["reg1_freq"]}&"회(정기 서비스 중심일 때만)"'),
        ('연 1회형 관리 활성 고객(연평균)', '명', 'row', N_('reg2_avg'), F_CNT, '', f'="이사 고객 × 전환율 "&TEXT({N["reg2_conv"]},"0%")&", 월 이탈 "&TEXT({N["reg2_churn"]},"0%")&", 연 "&{N["reg2_freq"]}&"회"'),
        ('정기 서비스 이용 횟수', '회', 'row', N_('reg_vis'), F_CNT, '', '두 갈래 합'),
        ('총거래액(GMV)', '억원', 'row', E('gmv_t'), F_EOK, 'b', ''),
        ('  실효 수수료율(매출 ÷ GMV)', '%', 'row', ratio('rev', 'gmv_t'), F_PCT, 'it', ''),
        ('이사 1건 거래액', '원', 'row', N_('gmv'), F_CNT, '', '덱 28장 759만 원과 비교'),
        ('커머스 거래액', '억원', 'row', E('com_gmv'), F_EOK, '', '입점 판매면 이 금액이 우리 앱 결제액(카드매출)'),
        ('  적용 PG 수수료율', '%', 'row', N_('pg_rt'), '0.00%', 'it', '1년 차·제휴 방식이면 0, 입점 판매면 결제액 구간에 따라'),
        ('시장 점유', '', 'sec'),
        ('연간 이사 가구 대비', '%', 'row', N_('sh_all'), '0.00%', '', f'="연간 이사 가구 "&TEXT({N["mkt_moves"]},"#,##0")&"(덱 28장 추정)"'),
        ('타깃 가구 대비', '%', 'row', N_('sh_tgt'), '0.0%', '', f'="타깃 "&TEXT({N["mkt_target"]},"#,##0")&"가구(덱 28장)"'),
        ('  덱 SOM 대비', '배', 'row', lambda y: f'=IFERROR({pk("sh_tgt", y)}/{N["som"]},0)', '0.0"배"', 'it', f'="1배 = 덱 28장 SOM(타깃의 "&TEXT({N["som"]},"0%")&")"'),
        ('운영', '', 'sec'),
        ('매니저 수', '명', 'row', N_('mgn'), '0.0', '', ''),
        ('매니저 1명 월 처리 건수', '건', 'row', N_('cap'), '0.0', '', '자동화 반영'),
    ]
    write(ws, 5, spec)
    ws.freeze_panes = 'C5'

    # ---------------- 단위경제
    ws = sheet('단위당 공헌이익', 'ROOMOVE 단위경제(1건 기준)', '(단위: 원) 시나리오는 오른쪽 위 드롭다운에서 선택. 유입비 빼기 전 공헌이익은 처음부터 양수여야 함(덱 32장 조건). 유입비 뺀 공헌이익은 초기엔 음수가 흔함(숨고 2021년 광고비 ÷ 매출 99%)')
    ws['E1'] = '시나리오 ▶'; ws['E1'].font = BOLD; ws['E1'].alignment = Alignment(horizontal='right')
    ws['F1'].fill = SW_FILL
    head(ws, 4, '(원/건)')
    cac_mv = lambda y: f'=IFERROR(({pk("ads", y)}+{pk("pcac", y)})/{pk("mv", y)},0)'
    spec = [
        ('이사(MOVE) 1건', '', 'sec'),
        ('매출', '원', 'row', N_('rpp'), F_CNT, 'b', ''),
        ('중개 수수료', '원', 'row', N_('svc'), F_CNT, 'i1', ''),
        ('커머스 수수료', '원', 'row', N_('com'), F_CNT, 'i1', ''),
        ('매니저비', '원', 'row', N_('mgu'), F_CNT, '', ''),
        ('공헌이익 ① 유입비 빼기 전', '원', 'row', N_('u_mv0'), F_CNT, 'b top', '매출 − 변동비 − PG 수수료 − 매니저비. 처음부터 양수여야 함(덱 32장 조건)'),
        ('유입비(광고 + 제휴처 확보)', '원', 'row', N_('cac_mv'), F_CNT, '', '참고: Angi 요청 1건당 소비자 마케팅비 약 22달러, 판매·마케팅비 기준 약 34.5달러(2026 공시 역산). 요청 → 계약 30%면 계약 1건당 약 10만~16만 원'),
        ('공헌이익 ② 유입비 뺀 뒤', '원', 'row', N_('u_mv'), F_CNT, 'b top', '① − 유입비. 초기엔 음수가 흔함, 언제 양수가 되는지가 중요'),
        ('  유입비 회수에 필요한 재구매 횟수', '회', 'row', N_('payback'), '0.0', 'it', '② 손실 ÷ 재구매 1건 공헌이익. 0이면 첫 이사에서 이미 회수'),
        ('CARE 1건', '', 'sec'),
        ('매출', '원', 'row', N_('care_rpp'), F_CNT, '', ''),
        ('공헌이익', '원', 'row', N_('u_care'), F_CNT, 'b top', f'="신규 고객 "&TEXT(1-{N["reuse"]},"0%")&"에 이사 1건 광고비"'),
        ('기존 고객 재구매 1건', '', 'sec'),
        ('매출', '원', 'row', N_('rb_rpp'), F_CNT, '', ''),
        ('공헌이익', '원', 'row', N_('u_rb'), F_CNT, 'b top', '유입비·매니저비 없음'),
        ('정기 서비스 이용 1회', '', 'sec'),
        ('정기 청소 매출', '원', 'row', lambda y: f'={N["reg1_price"]}*{N["reg1_take"]}*(1-{N["reg1_leak"]})', F_CNT, '', '1회 단가 × 수수료율 × (1 − 직거래 이탈)'),
        ('정기 청소 공헌이익', '원', 'row', N_('u_reg1'), F_CNT, 'b top', '유입비 0(기존 이사 고객 전환), 방문 원가는 업체 부담. 정기 서비스 중심일 때만 실제 발생'),
        ('연 1회형 관리 매출', '원', 'row', lambda y: f'={N["reg2_price"]}*{N["reg2_take"]}*(1-{N["reg2_leak"]})', F_CNT, '', '에어컨·세탁기 세척·방역 1회 평균'),
        ('연 1회형 관리 공헌이익', '원', 'row', N_('u_reg2'), F_CNT, 'b top', ''),
        ('전체', '', 'sec'),
        ('프로젝트 1건 평균 공헌이익', '원', 'row', N_('u_ct'), F_CNT, 'b', '이사·CARE 기준(재구매·제휴처 이용료 제외)'),
        ('손익분기 연 프로젝트 수', '건', 'row', N_('be'), F_CNT, '', '1건 공헌이익이 음수면 "1건이 손해"'),
    ]
    write(ws, 5, spec)
    ws.freeze_panes = 'C5'

    # ---------------- 요약
    ws = sheet('요약', 'ROOMOVE 3개년 BM 요약', '(단위: 억원, %, 건, 명, 원) 노란 칸 드롭다운에서 시나리오 선택(모든 보고 시트가 같이 바뀜). 결정 스위치는 가정 시트 맨 위')
    ws['A4'] = '시나리오 선택'; ws['A4'].font = BOLD
    ws['C4'].fill = SW_FILL
    ws['D4'] = '기본 = 성립 조건 반영(제휴 채널·구매 목록 확대) / 보수 = 덱 그대로'; ws['D4'].font = GREY
    ws['A5'] = '=IF(가정!$K$3=0,"가정: 모두 처음 값","가정: 처음 값과 다른 입력 "&가정!$K$3&"개 (가정 시트 주황색 칸)")'
    ws['A5'].font = Font(bold=True, color='C65911')
    head(ws, 6, '주요 추정치')
    spec = [
        ('매출액', '억원', 'row', E('rev'), F_EOK, 'b', ''),
        ('  YoY', '%', 'row', yoy('rev'), F_PCT, 'it', ''),
        ('매출총이익', '억원', 'row', gp, F_EOK, '', ''),
        ('영업이익', '억원', 'row', E('op'), F_EOK, 'b', ''),
        ('  OPM', '%', 'row', ratio('op', 'rev'), F_PCT, 'it', ''),
        ('누적 영업손익', '억원', 'row', E('cum'), F_EOK, '', ''),
        ('이사 프로젝트', '건', 'row', N_('mv'), F_CNT, '', ''),
        ('누적 회원', '명', 'row', N_('mem'), F_CNT, '', ''),
        ('MAU(연평균)', '명', 'row', N_('mau'), F_CNT, '', ''),
        ('이사 1건 공헌이익(유입비 빼기 전)', '원', 'row', N_('u_mv0'), F_CNT, 'b', '덱 32장 조건: 양수'),
        ('이사 1건 공헌이익(유입비 뺀 뒤)', '원', 'row', N_('u_mv'), F_CNT, '', '초기 음수는 흔함'),
    ]
    r = write(ws, 7, spec) + 1
    ws.cell(row=r, column=1, value='시나리오 비교').font = BOLD
    r += 1
    for i, v in enumerate(['(억원)', '', '1년 차E', '2년 차E', '3년 차E', '3년 합계']):
        cc = ws.cell(row=r, column=1 + i, value=v); cc.font = BOLD; cc.border = HDRLINE
        cc.alignment = Alignment(horizontal='left' if i == 0 else 'right')
    r += 1
    for sc in ('기본', '보수'):
        for lab, key in (('매출액', 'rev'), ('영업이익', 'op')):
            ws.cell(row=r, column=1, value=f'{sc}: {lab}')
            for y in (1, 2, 3):
                cc = ws.cell(row=r, column=2 + y, value=f'={eng(key, sc, y)}/억'); cc.number_format = F_EOK
            cc = ws.cell(row=r, column=6, value=f'=SUM(C{r}:E{r})'); cc.number_format = F_EOK
            cc.alignment = Alignment(horizontal='right')
            r += 1
    # 확장 축 비교(스위치와 상관없이 두 축 동시)
    def px(ax, key, y):
        a, b = 'CDE'[y - 1], 'FGH'[y - 1]
        return f'IF(시나리오="보수",계산!{a}{RX[ax][key]},계산!{b}{RX[ax][key]})'
    r += 1
    ws.cell(row=r, column=1, value='확장 축 비교').font = BOLD
    ws.cell(row=r, column=2, value='="선택 시나리오("&시나리오&") 기준, 가정 시트 확장 축 스위치와 상관없이 두 축 모두 계산. 지금 스위치: "&' + N['sw_axis']).font = GREY
    r += 1
    for i, v in enumerate(['(억원, %)', '', '1년 차E', '2년 차E', '3년 차E', '3년 합계']):
        cc = ws.cell(row=r, column=1 + i, value=v); cc.font = BOLD; cc.border = HDRLINE
        cc.alignment = Alignment(horizontal='left' if i == 0 else 'right')
    r += 1
    ax_rows = {}
    for ax in ('커머스 중심', '정기 서비스 중심'):
        for lab, key, kind in (('매출액', 'rev', 'eok'), ('영업이익', 'op', 'eok'), ('커머스 비중', 'r_comt', 'sh'), ('정기 서비스 비중', 'r_reg', 'sh')):
            ws.cell(row=r, column=1, value=f'{ax}: {lab}').font = BOLD if lab == '영업이익' else Font()
            for y in (1, 2, 3):
                f_ = f'={px(ax, key, y)}/억' if kind == 'eok' else f'=IFERROR({px(ax, key, y)}/{px(ax, "rev", y)},0)'
                cc = ws.cell(row=r, column=2 + y, value=f_); cc.number_format = F_EOK if kind == 'eok' else F_PCT
            if kind == 'eok':
                f_ = f'=SUM(C{r}:E{r})'
            else:
                num = '+'.join(px(ax, key, y) for y in (1, 2, 3)); den = '+'.join(px(ax, 'rev', y) for y in (1, 2, 3))
                f_ = f'=IFERROR(({num})/({den}),0)'
            cc = ws.cell(row=r, column=6, value=f_); cc.number_format = F_EOK if kind == 'eok' else F_PCT
            cc.alignment = Alignment(horizontal='right')
            ax_rows[(ax, key)] = r
            r += 1
    ws.cell(row=r, column=1, value='차이(정기 − 커머스): 영업이익').font = ITAL
    for col in 'CDEF':
        cc = ws[f'{col}{r}']; cc.value = f'={col}{ax_rows[("정기 서비스 중심", "op")]}-{col}{ax_rows[("커머스 중심", "op")]}'
        cc.number_format = F_EOK; cc.font = ITAL; cc.alignment = Alignment(horizontal='right')
    r += 1
    ch = BarChart(); ch.type = 'col'; ch.title = '매출액과 영업이익(억원, 선택 시나리오)'
    ch.add_data(Reference(ws, min_col=3, max_col=5, min_row=7, max_row=7), from_rows=True, titles_from_data=False)
    ch.add_data(Reference(ws, min_col=3, max_col=5, min_row=10, max_row=10), from_rows=True, titles_from_data=False)
    ch.series[0].tx = SeriesLabel(v='매출액'); ch.series[1].tx = SeriesLabel(v='영업이익')
    ch.set_categories(Reference(ws, min_col=3, max_col=5, min_row=6, max_row=6))
    ch.height, ch.width = 7.5, 16
    ws.add_chart(ch, f'A{r + 2}')

    order = ['요약', '손익계산서', '지표값', '단위당 공헌이익', '가정', '계산', '월별방문', '확장 범위', '측정할 숫자', '변경 이력']
    wb._sheets = [wb[n] for n in order]
    for n in order:
        wb[n].sheet_properties.tabColor = {'요약': '1F3864', '손익계산서': '1F3864', '지표값': '1F3864', '단위당 공헌이익': '1F3864',
                                           '가정': 'FFC000', '계산': '808080'}.get(n, 'BFBFBF')
    from openpyxl.styles import Protection
    wb['계산']['K4'].protection = Protection(locked=False)
    wb.active = 0


def build(out):
    wb = Workbook()
    ga = wb.active
    ga.title = '가정'
    ga['A1'] = 'ROOMOVE 3개년 BM 가정 v4'; ga['A1'].font = TITLE
    ga['A2'] = ('사용법: ① 노란 칸(선택)과 파란 글씨 값만 바꾸면 요약·손익계산서·지표값·단위당 공헌이익가 모두 따라 바뀝니다. '
                '② 처음 값과 달라진 칸은 주황색으로 표시됩니다. 되돌리려면 "처음 값"을 다시 입력하세요. '
                '③ 회색 글씨·흰 칸은 수식이니 고치지 마세요.\n'
                '④ ★·☆ = 결과를 크게 움직이는 큰 가정(인건비 제외). 먼저 이 칸부터 근거를 채우세요. '
                '연보라 항목 칸, J열에 큰 가정 번호와 민감도(가정 하나를 ±20% 바꿀 때 3년 차 영업이익 변화, 처음 값 기준으로 잰 값. ★ 0.9억 이상, ☆ 0.45억 이상).')
    ga['A2'].font = Font(color='1F3864', size=10)
    ga['A2'].alignment = Alignment(wrap_text=True, vertical='top')
    ga.merge_cells('A2:J2')
    ga.row_dimensions[2].height = 62
    ga['A3'] = '=IF(K3=0,"지금은 모두 처음 값입니다.","처음 값과 다른 입력: "&K3&"개 (주황색 칸)")'
    ga['A3'].font = Font(bold=True, color='C65911')
    ga['K3'] = '=SUM(K5:K400)'
    ga.column_dimensions['K'].hidden = True
    name = {}
    # 조건부 서식(dxf) 채우기는 엑셀이 bgColor를 쓴다. fgColor만 주면 색이 안 나옴(2026-11-29 수정)
    CHANGED = PatternFill(start_color='F8CBAD', end_color='F8CBAD', fill_type='solid')
    CHANGED_FONT = Font(bold=True, color='C65911')
    from openpyxl.formatting.rule import FormulaRule

    def mark_changed(cell, default, count_row=True):
        """처음 값과 다르면 주황색. K열에 바뀐 개수(숨김) 기록"""
        lit = f'"{default}"' if isinstance(default, str) else repr(default)
        ga.conditional_formatting.add(cell.coordinate, FormulaRule(formula=[f'{cell.coordinate}<>{lit}'], fill=CHANGED, font=CHANGED_FONT))
        return f'({cell.coordinate}<>{lit})'

    def mark_big(r, key):
        if key not in BIG:
            return
        star, big, sens = BIG[key]
        a = ga.cell(row=r, column=1); a.fill = BIG_FILL; a.font = BIG_FONT
        j = ga.cell(row=r, column=10, value=f'{star} {big} {sens}억')
        j.fill = BIG_FILL; j.font = BIG_FONT; j.border = BOX

    def validate(cell, f, key):
        if f == 'pct':
            top = 0.95 if key == 'pshare' else 1
            dvx = DataValidation(type='decimal', operator='between', formula1='0', formula2=str(top),
                                 showErrorMessage=True, errorTitle='입력 범위',
                                 error=f'0%~{int(top * 100)}% 사이로 입력하세요(예: 25% 또는 0.25).')
        else:
            dvx = DataValidation(type='decimal', operator='greaterThanOrEqual', formula1='0',
                                 showErrorMessage=True, errorTitle='입력 범위', error='0 이상의 숫자로 입력하세요.')
        ga.add_data_validation(dvx); dvx.add(cell)

    r = 5
    ga.cell(row=r, column=1, value='0. 결정 스위치 (보수·기본안 모두에 적용)').font = BOLD
    ga.cell(row=r, column=1).fill = SEC_FILL
    r += 1
    hdr(ga, r, ['결정', '', '선택', '처음 값', '뜻'])
    ga.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
    r += 1
    dv = DataValidation(type='list', formula1='"예,아니오"', allow_blank=False)
    ga.add_data_validation(dv)
    for sw in SWITCH:
        k, lab, v, desc = sw[:4]
        ga.cell(row=r, column=1, value=lab)
        c = ga.cell(row=r, column=3, value=v); c.font = BLUE_B; c.fill = SW_FILL
        c.alignment = Alignment(horizontal='center', wrap_text=True)
        if len(sw) > 4:
            dv2 = DataValidation(type='list', formula1=f'"{sw[4]}"', allow_blank=False)
            ga.add_data_validation(dv2); dv2.add(c)
        else:
            dv.add(c)
        ga.cell(row=r, column=4, value=v).font = GREY
        ga.cell(row=r, column=11, value=f'=--{mark_changed(c, v)}')
        ga.cell(row=r, column=5, value=desc).alignment = WRAP
        ga.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
        for cc in range(1, 10): ga.cell(row=r, column=cc).border = BOX
        ga.row_dimensions[r].height = 30 if len(sw) == 4 else 45
        name[k] = f'가정!$C${r}'
        r += 1

    r += 1
    ga.cell(row=r, column=1, value='1. 공통 가정 (보수·기본안 같은 값)').font = BOLD
    ga.cell(row=r, column=1).fill = SEC_FILL
    r += 1
    hdr(ga, r, ['항목', '단위', '값', '처음 값', '근거 성격', '근거·출처', '', '', '', BIG_HDR])
    ga.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
    r += 1
    for item in COMMON:
        if item[0] == '#':
            ga.cell(row=r, column=1, value=item[1]).font = Font(bold=True, color='1F3864')
            for cc in range(1, 10): ga.cell(row=r, column=cc).fill = PatternFill('solid', fgColor='DDEBF7')
            r += 1
            continue
        if item[0] == '!':  # 안내 문구 행: A~I 병합, 입력·수식 없음
            n = ga.cell(row=r, column=1, value=item[1])
            n.font = Font(bold=True, color='833C0B'); n.alignment = Alignment(wrap_text=True, vertical='center')
            ga.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
            for cc in range(1, 10):
                ga.cell(row=r, column=cc).fill = PatternFill('solid', fgColor='FCE4D6'); ga.cell(row=r, column=cc).border = BOX
            ga.row_dimensions[r].height = 32
            r += 1
            continue
        k, lab, unit, f, v, kind, src = item
        ga.cell(row=r, column=1, value=lab)
        ga.cell(row=r, column=2, value=unit)
        c = ga.cell(row=r, column=3, value=v); c.font = BLUE; c.fill = INPUT_FILL; c.number_format = FMT[f]
        validate(c, f, k)
        d = ga.cell(row=r, column=4, value=v); d.font = GREY; d.number_format = FMT[f]
        ga.cell(row=r, column=11, value=f'=--{mark_changed(c, v)}')
        ga.cell(row=r, column=5, value=kind)
        ga.cell(row=r, column=6, value=src).alignment = WRAP
        ga.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
        for cc in range(1, 10): ga.cell(row=r, column=cc).border = BOX
        mark_big(r, k)
        name[k] = f'가정!$C${r}'
        r += 1

    r += 1
    ga.cell(row=r, column=1, value='2. 연도별 가정 (처음 값과 다르면 주황색)').font = BOLD
    ga.cell(row=r, column=1).fill = SEC_FILL
    r += 1
    hdr(ga, r, ['항목', '단위'] + SC_LABEL + ['근거·출처', BIG_HDR])
    r += 1
    yname = {}
    for k, lab, unit, f, a, b, src in YEARLY:
        ga.cell(row=r, column=1, value=lab)
        ga.cell(row=r, column=2, value=unit)
        terms = []
        for i, v in enumerate(a + b):
            c = ga.cell(row=r, column=3 + i, value=v); c.font = BLUE; c.fill = INPUT_FILL; c.number_format = FMT[f]
            validate(c, f, k)
            terms.append(mark_changed(c, v))
        ga.cell(row=r, column=11, value='=' + '+'.join(terms))
        ga.cell(row=r, column=9, value=src).alignment = WRAP
        for cc in range(1, 10): ga.cell(row=r, column=cc).border = BOX
        mark_big(r, k)
        yname[k] = r
        r += 1
    ga.column_dimensions['A'].width = 50
    ga.column_dimensions['B'].width = 8
    for col in 'CDEFGH': ga.column_dimensions[col].width = 13
    ga.column_dimensions['I'].width = 60
    ga.column_dimensions['J'].width = 30
    ga.freeze_panes = 'A5'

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
    pl = wb.create_sheet('계산')
    pl['A1'] = '계산 엔진: 보수안·기본안 전체 (보고용 표는 요약·손익계산서·지표값·단위당 공헌이익 시트)'; pl['A1'].font = TITLE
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
    add('회원·MAU', 'join', '그해 자체 가입', 'cnt', lambda c, y: f"={{visits}}*{N['c1']}*{Y('ramp', c)}", '방문 × 가입률 × 가동 비율')
    add('회원·MAU', 'mnew', '그해 신규 회원(자체 가입 + 제휴 채널 고객)', 'cnt', lambda c, y: '={join}+({mv}-{own})', '')
    add('회원·MAU', 'mem', '누적 회원(연말)', 'cnt', lambda c, y: '={mnew}' if y == 1 else '={mnew}+{mem@prev}', '', True)
    add('회원·MAU', 'mau', 'MAU(연평균, 추정)', 'cnt', lambda c, y: f"={{mnew}}/12*{N['act_m']}" if y == 1 else f"={{mnew}}/12*{N['act_m']}+{{mem@prev}}*{N['mau_rate']}", '월평균 신규 회원 × 활발 기간 + 지난해까지 회원 × 월 활성률', True)
    add('회원·MAU', 'mau_r', 'MAU ÷ 누적 회원', 'pct', lambda c, y: '=IFERROR({mau}/{mem},0)', '업계 4~11%(오늘의집·Thumbtack). 초기엔 신규 비중이 커서 높음')
    add('회원·MAU', 'mvis', '연말 월 방문 수(참고: 비회원 포함 상한)', 'cnt', lambda c, y: f'=INDEX(월별방문!$C$3:$C$38,{12 * y})', '')
    add('유입', 'cumv', '누적 이사 고객(올해까지)', 'cnt', lambda c, y: '={mv}' if y == 1 else '={mv}+{cumv@prev}', '')
    add('유입', 'rb', '기존 고객 재구매(지난해까지 고객 × 비율)', 'cnt', lambda c, y: '=0' if y == 1 else f"={{cumv@prev}}*{N['rb_rate']}", '유입비 0, 매니저 없음', True)
    add('유입', 'sh_all', '연간 이사 가구 대비 이사 프로젝트', 'pct', lambda c, y: f"=IFERROR({{mv}}/{N['mkt_moves']},0)", '')
    add('유입', 'sh_tgt', '타깃 가구 대비 이사 프로젝트', 'pct', lambda c, y: f"=IFERROR({{mv}}/{N['mkt_target']},0)", '덱 28장 SOM과 비교')
    add('유입', 'n', '프로젝트 합계', 'cnt', lambda c, y: '={mv}+{care}', '')
    # 정기 홈서비스(확장 축). REGX = 정기 서비스 중심이면 TRUE(블록마다 바꿔 넣음). 두 갈래: 1 정기 청소, 2 연 1회형 관리
    add('정기 서비스', 'reg_on', '정기 서비스 운영(1=운영)', 'cnt', lambda c, y: f"=IF(AND(REGX,{y}>={N['reg_start']}),1,0)", '확장 축 = 정기 서비스 중심이고 시작 연차 이후')
    add('정기 서비스', 'reg_pool', '그해 새로 전환 제안 대상(지난해까지 이사 고객 중 아직 제안 안 한 고객)', 'cnt',
        lambda c, y: '=0' if y == 1 else '=IF({reg_on@prev}=1,{mv@prev},{cumv@prev})', '첫해엔 지난해까지 누적 이사 고객 전체, 다음 해부터 지난해 이사 고객')
    for j, nm in ((1, '정기 청소'), (2, '연 1회형 관리')):
        m_ = N[f'reg{j}_churn']
        arr = '{0,1,2,3,4,5,6,7,8,9,10,11}'
        f_s = f'SUMPRODUCT((1-{m_})^{arr})/12'
        f_n = f'SUMPRODUCT((12-{arr})*(1-{m_})^{arr})/144'
        add('정기 서비스', f'reg{j}_new', f'[{nm}] 그해 새로 전환한 고객', 'cnt', lambda c, y, j=j: f"={{reg_on}}*{{reg_pool}}*{N[f'reg{j}_conv']}", '대상 × 전환율. 기존 이사 고객 전환이라 유입비 0')
        add('정기 서비스', f'reg{j}_avg', f'[{nm}] 활성 고객(연평균)', 'cnt',
            lambda c, y, j=j, f_s=f_s, f_n=f_n: f'={{reg{j}_new}}*{f_n}' if y == 1 else f'={{reg{j}_end@prev}}*{f_s}+{{reg{j}_new}}*{f_n}',
            '지난해 말 고객 × 연중 평균 잔존 + 그해 전환 고객(연중 고르게 전환) × 평균 잔존. 월 이탈률 반영')
        add('정기 서비스', f'reg{j}_end', f'[{nm}] 활성 고객(연말)', 'cnt',
            lambda c, y, j=j, f_s=f_s, m_=m_: f'={{reg{j}_new}}*{f_s}' if y == 1 else f'={{reg{j}_end@prev}}*(1-{m_})^12+{{reg{j}_new}}*{f_s}', '지난해 말 × (1 − 이탈)^12 + 그해 전환 고객의 연말 잔존')
        add('정기 서비스', f'reg{j}_vis', f'[{nm}] 이용 횟수(연)', 'cnt', lambda c, y, j=j: f"={{reg{j}_avg}}*{N[f'reg{j}_freq']}", '연평균 활성 고객 × 연 이용 횟수')
        add('정기 서비스', f'reg{j}_gmv', f'[{nm}] 거래액', 'won', lambda c, y, j=j: f"={{reg{j}_vis}}*{N[f'reg{j}_price']}", '이용 횟수 × 1회 단가. 업체에 직접 결제(방문 원가는 업체 부담)')
        add('정기 서비스', f'reg{j}_rev', f'[{nm}] 수수료', 'won', lambda c, y, j=j: f"={{reg{j}_gmv}}*{N[f'reg{j}_take']}*(1-{N[f'reg{j}_leak']})", '거래액 × 수수료율 × (1 − 직거래 이탈). 업체가 냄')
    add('정기 서비스', 'reg_avg', '정기 활성 고객(연평균, 두 갈래 합, 겹칠 수 있음)', 'cnt', lambda c, y: '={reg1_avg}+{reg2_avg}', '같은 고객이 두 갈래를 다 쓸 수 있어 이용 계정 수', True)
    add('정기 서비스', 'reg_vis', '정기 서비스 이용 횟수(연, 합)', 'cnt', lambda c, y: '={reg1_vis}+{reg2_vis}', '')
    add('정기 서비스', 'reg_gmv', '정기 서비스 거래액(합)', 'won', lambda c, y: '={reg1_gmv}+{reg2_gmv}', '')
    # 건당
    add('1건 매출', 'ctk', '적용 커머스 수수료율', 'pct', lambda c, y: f"=IF(REGX,{N['aff_take']},IF({N['sw_com']}=\"예\",{Y('ctake', c)},{N['aff_take']}))", '스위치: 정기 서비스 중심이면 3년 내내 제휴 / 커머스 중심이면 입점 판매 스위치대로')
    add('1건 매출', 'svc', '이사 1건: 서비스·이사 연결(이탈 반영)', 'won',
        lambda c, y: f"=({N['cl_use']}*{N['cl_gmv']}*{N['cl_take']}+{N['pt_use']}*{N['pt_gmv']}*{N['pt_take']}+{N['mv_use']}*{N['mv_fix']})*(1-{N['leak']})",
        '(청소 + 부분시공 + 이사 정액) × (1 − 이탈)')
    add('1건 매출', 'com', '이사 1건: 커머스', 'won', lambda c, y: f"={N['buy']}*{Y('basket', c)}*{{ctk}}", '구매 비율 × 구매 목록 × 수수료율')
    add('1건 매출', 'rpp', '이사 1건 매출 합계', 'won', lambda c, y: '={svc}+{com}', '', True)
    add('1건 매출', 'gmv', '이사 1건 거래액(28장 759만 원과 비교)', 'won',
        lambda c, y: f"={N['cl_use']}*{N['cl_gmv']}+{N['pt_use']}*{N['pt_gmv']}+{N['mv_use']}*{N['mv_gmv']}+{N['buy']}*{Y('basket', c)}",
        '이용률 반영 기대 거래액(청소 + 부분시공 + 이사 + 커머스)')
    add('1건 매출', 'take', '이사 1건 실효 수수료율(매출 ÷ 거래액)', 'pct', lambda c, y: '=IFERROR({rpp}/{gmv},0)', '')
    add('1건 매출', 'gmv_t', '총거래액(GMV)', 'won', lambda c, y: f"={{mv}}*{{gmv}}+{{care}}*{N['care_gmv']}+{{rb}}*{N['rb_basket']}+{{reg_gmv}}", '이사 + CARE + 재구매 + 정기 서비스 거래액')
    add('1건 매출', 'rb_rpp', '재구매 1건: 커머스 수수료', 'won', lambda c, y: f"={N['rb_basket']}*{{ctk}}", '구매 목록 × 수수료율')
    add('1건 매출', 'care_rpp', 'CARE 1건 매출', 'won', lambda c, y: f"={N['care_gmv']}*{N['pt_take']}*(1-{N['leak']})", '보수 공사 × 수수료율 × (1 − 이탈)')
    # 매출
    add('매출', 'r_svc', '① 중개 수수료: 이사 고객(청소·부분시공·이사 정액)', 'won', lambda c, y: '={mv}*{svc}', '업체가 냄')
    add('매출', 'r_care', '① 중개 수수료: CARE 보수 공사', 'won', lambda c, y: '={care}*{care_rpp}', '시공 업체가 냄')
    add('매출', 'r_fee', '① 중개 수수료 소계', 'won', lambda c, y: '={r_svc}+{r_care}', '', True)
    add('매출', 'r_com', '② 커머스 수수료: 이사 구매 목록', 'won', lambda c, y: '={mv}*{com}', '판매자가 냄. 판매 대금이 아니라 수수료만 매출')
    add('매출', 'r_rb', '② 커머스 수수료: 기존 고객 재구매', 'won', lambda c, y: '={rb}*{rb_rpp}', '이사가 아닌 공간 변화로 다시 사는 것')
    add('매출', 'r_comt', '② 커머스 수수료 소계', 'won', lambda c, y: '={r_com}+{r_rb}', '', True)
    add('매출', 'r_reg', '④ 정기 서비스 수수료', 'won', lambda c, y: '={reg1_rev}+{reg2_rev}', '정기 청소 + 연 1회형 관리 수수료. 업체가 냄', True)
    add('매출', 'r_p', '③ 제휴처 이용료(B2B)', 'won', lambda c, y: f"=IF({N['sw_pfee']}=\"예\",{Y('partners', c)}*{N['p_fee']}*12*{N['p_act']},0)", '스위치. 건설사·관리회사·중개사가 냄', True)
    add('매출', 'rev', '매출 합계', 'won', lambda c, y: '={r_fee}+{r_comt}+{r_reg}+{r_p}', '', True)
    add('매출', 'com_sh', '커머스 매출 비중', 'pct', lambda c, y: '=IF({rev}=0,0,{r_comt}/{rev})', '가장 근거가 약한 매출의 비중')
    add('매출', 'reg_sh', '정기 서비스 매출 비중', 'pct', lambda c, y: '=IF({rev}=0,0,{r_reg}/{rev})', '')
    add('매출', 'rev_mv', '(참고) MOVE 영역 매출', 'won', lambda c, y: '={r_svc}+{r_com}', '이사 고객에게서 나온 매출')
    add('매출', 'rev_care', '(참고) CARE 영역 매출', 'won', lambda c, y: '={r_care}', '')
    add('매출', 'rev_rb', '(참고) 기존 고객 재구매 매출', 'won', lambda c, y: '={r_rb}', '')
    # 비용
    add('비용', 'ads', '광고비(자체 유입 이사)', 'won', lambda c, y: f"={{visits}}*{Y('ramp', c)}*{N['paid']}*{N['cpc']}", '방문 × 가동 × 유료 비중 × 클릭당')
    add('비용', 'cac1', '자체 유입 이사 1건 광고비', 'won', lambda c, y: '=IFERROR({ads}/{own},0)', '')
    add('비용', 'lvcac', '거주 중 신규 고객 유입비', 'won', lambda c, y: f"={{care}}*(1-{N['reuse']})*{{cac1}}", 'CARE × 신규 비중 × 1건 광고비')
    add('비용', 'pcac', '제휴처 확보비', 'won', lambda c, y: f"={Y('partners', c)}*{N['p_cac']}", '')
    add('비용', 'cap', '매니저 1명 월 처리 건수(이사 기준)', 'dec', lambda c, y: f"=IF(IF({N['sw_auto']}=\"예\",{Y('auto', c)},0)>=1,\"제한 없음\",{N['mg_cap']}/(1-IF({N['sw_auto']}=\"예\",{Y('auto', c)},0)))", '스위치. 처리 건수 ÷ (1 − 자동화). 자동화 100%면 제한 없음(표시용)')
    add('비용', 'mgn', '매니저 수', 'dec', lambda c, y: f"=IF(IF({N['sw_auto']}=\"예\",{Y('auto', c)},0)>=1,0,MAX(1,({{mv}}+{{care}}*{N['care_load']}+{{reg_vis}}*{N['reg_load']})*(1-IF({N['sw_auto']}=\"예\",{Y('auto', c)},0))/12/{N['mg_cap']}))", '(이사 + CARE × 부하 + 정기 이용 × 부하) × (1 − 자동화) ÷ 12 ÷ 처리 건수. 최소 1명(예외 처리), 자동화 100%면 0명')
    add('비용', 'mgc', '매니저 비용', 'won', lambda c, y: f"={{mgn}}*{N['mg_cost']}*12", '')
    add('비용', 'pg_on', 'PG 결제 수수료 적용(1=우리가 결제 받음)', 'cnt', lambda c, y: '=0' if y == 1 else f"=IF(REGX,0,IF({N['sw_com']}=\"예\",1,0))", '1년 차는 제휴(판매자 몰 결제), 2년 차부터 입점 판매 스위치가 예이고 커머스 중심일 때만')
    add('비용', 'com_gmv', '커머스 거래액(이사 구매 목록 + 재구매)', 'won', lambda c, y: f"={{mv}}*{N['buy']}*{Y('basket', c)}+{{rb}}*{N['rb_basket']}", '')
    add('비용', 'pg_rt', '적용 PG 수수료율(그해 결제액 구간)', 'pct', lambda c, y: (
        f"=IF({{pg_on}}=0,0,IF({{com_gmv}}<={N['pgt1']},{N['pg1']},IF({{com_gmv}}<={N['pgt2']},{N['pg2']},"
        f"IF({{com_gmv}}<={N['pgt3']},{N['pg3']},IF({{com_gmv}}<={N['pgt4']},{N['pg4']},{N['pg5']})))))"), '결제를 안 받으면 0, 받으면 결제액이 어느 구간인지에 따라')
    add('비용', 'pg', 'PG 결제 수수료', 'won', lambda c, y: '={com_gmv}*{pg_rt}', '커머스 결제액 × 적용 수수료율')
    add('비용', 'var', '변동비(정산·분쟁 충당 + 건당 운영비)', 'won', lambda c, y: f"={{rev}}*{N['var_rate']}+({{n}}+{{rb}}+{{reg_vis}})*{N['var_case']}", '정기 서비스 이용 1회도 건당 운영비')
    add('비용', 'f_hc', '고정 인건비(개발·기획·영업)', 'won', lambda c, y: f"={Y('hc', c)}*{N['hc_cost']}*12", '')
    add('비용', 'f_etc', '서버·법무·사무', 'won', lambda c, y: f"={N['etc']}*12", '')
    add('비용', 'f_dev', '초기 개발비', 'won', lambda c, y: f"=IF({y}=1,{N['dev']},0)", '')
    add('비용', 'fix', '고정비(인력·서버·초기 개발)', 'won', lambda c, y: '={f_hc}+{f_etc}+{f_dev}', '')
    add('비용', 'cost', '비용 합계', 'won', lambda c, y: '={ads}+{lvcac}+{pcac}+{mgc}+{pg}+{var}+{fix}', '', True)
    # 손익
    add('손익', 'op', '영업손익', 'won', lambda c, y: '={rev}-{cost}', '', True)
    add('손익', 'cum', '누적 영업손익', 'won', lambda c, y: '={op}' if y == 1 else '={op}+{cum@prev}', '')
    add('손익', 'rev_e', '매출(억)', 'eok2', lambda c, y: '={rev}/억', '', True)
    add('손익', 'op_e', '영업손익(억)', 'eok2', lambda c, y: '={op}/억', '', True)
    add('손익', 'cum_e', '누적 영업손익(억)', 'eok2', lambda c, y: '={cum}/억', '', True)
    # 단위경제
    add('단위경제', 'mgu', '매니저비(이사 1건 기준)', 'won', lambda c, y: f"=IFERROR({{mgc}}/({{mv}}+{{care}}*{N['care_load']}+{{reg_vis}}*{N['reg_load']}),0)", '실제 가동률 반영')
    add('단위경제', 'cac_mv', '이사 1건 유입비(광고 + 제휴처 확보)', 'won', lambda c, y: '=IFERROR(({ads}+{pcac})/{mv},0)', '')
    add('단위경제', 'u_mv0', 'MOVE 1건 공헌이익(유입비 빼기 전)', 'won',
        lambda c, y: f"={{rpp}}*(1-{N['var_rate']})-{N['var_case']}-{N['buy']}*{Y('basket', c)}*{{pg_rt}}-{{mgu}}", '매출 − 변동비 − PG 수수료 − 매니저비. 덱 32장 조건(> 0)은 이 줄 기준', True)
    add('단위경제', 'u_mv', 'MOVE 1건 공헌이익', 'won',
        lambda c, y: f"={{rpp}}*(1-{N['var_rate']})-{N['var_case']}-{N['buy']}*{Y('basket', c)}*{{pg_rt}}-IFERROR(({{ads}}+{{pcac}})/{{mv}},0)-{{mgu}}", '매출 − 변동비 − PG 수수료 − 유입비(광고 + 제휴처 확보) − 매니저비', True)
    add('단위경제', 'u_care', 'CARE 1건 공헌이익', 'won',
        lambda c, y: f"={{care_rpp}}*(1-{N['var_rate']})-{N['var_case']}-(1-{N['reuse']})*{{cac1}}-{{mgu}}*{N['care_load']}", '아직 CARE가 없는 해에도 들어갔을 때의 값', True)
    add('단위경제', 'u_ct', '프로젝트 1건 평균 공헌이익(32장 조건: 양수)', 'won',
        lambda c, y: f"=IFERROR((({{rev}}-{{r_p}}-{{r_rb}}-{{r_reg}})*(1-{N['var_rate']})-{{n}}*{N['var_case']}-{{mv}}*{N['buy']}*{Y('basket', c)}*{{pg_rt}}-{{ads}}-{{lvcac}}-{{pcac}}-{{mgu}}*({{mv}}+{{care}}*{N['care_load']}))/{{n}},0)", '제휴처 이용료·재구매·정기 서비스 제외(이사·CARE 프로젝트만)', True)
    add('단위경제', 'u_rb', '재구매 1건 공헌이익', 'won', lambda c, y: f"={{rb_rpp}}*(1-{N['var_rate']})-{N['var_case']}-{N['rb_basket']}*{{pg_rt}}", '유입비·매니저비 없음, PG 수수료 반영')
    for j, nm in ((1, '정기 청소'), (2, '연 1회형 관리')):
        add('단위경제', f'u_reg{j}', f'[{nm}] 이용 1회 공헌이익', 'won',
            lambda c, y, j=j: f"={N[f'reg{j}_price']}*{N[f'reg{j}_take']}*(1-{N[f'reg{j}_leak']})*(1-{N['var_rate']})-{N['var_case']}-{{mgu}}*{N['reg_load']}", '수수료 − 정산·분쟁 충당 − 건당 운영비 − 매니저비 × 부하. 유입비 0, 방문 원가는 업체 부담')
    add('단위경제', 'payback', '이사 1건 유입비 회수에 필요한 재구매 횟수', 'dec',
        lambda c, y: '=IF({u_mv}>=0,0,IFERROR(-{u_mv}/{u_rb},"회수 불가"))', '유입비 뺀 이사 1건 손실 ÷ 재구매 1건 공헌이익. 0이면 첫 이사에서 이미 회수')
    add('단위경제', 'be', '고정비를 메우는 데 필요한 연 프로젝트 수', 'cnt',
        lambda c, y: '=IF({u_ct}<=0,"1건이 손해",MAX(0,{fix}-{r_p}-{rb}*{u_rb}-{reg1_vis}*{u_reg1}-{reg2_vis}*{u_reg2})/{u_ct})', '(고정비 − 제휴처 이용료 − 재구매 공헌 − 정기 서비스 공헌) ÷ 1건 공헌이익. 현재 프로젝트 합계와 비교')

    def write_block(start, regx):
        R = {}
        r = start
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
                    formula = fn(col, y).replace('REGX', regx)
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
        return R, r

    R, r = write_block(5, f'({N["sw_axis"]}="정기 서비스 중심")')
    # 확장 축 비교용: 같은 계산을 축을 고정해 두 번 더(가정 스위치와 상관없이 요약에 나란히 보임)
    RX = {}
    b0 = r + 24
    for ax, regx in (('커머스 중심', 'FALSE'), ('정기 서비스 중심', 'TRUE')):
        t = pl.cell(row=b0, column=1, value=f'확장 축 비교 블록: "{ax}"으로 고정해 다시 계산(가정 시트 확장 축 스위치와 상관없음, 다른 가정·스위치는 그대로)')
        t.font = Font(bold=True, size=12, color='1F3864')
        hdr(pl, b0 + 1, ['구분', '항목'] + SC_LABEL + ['계산식'])
        RX[ax], r_end = write_block(b0 + 2, regx)
        b0 = r_end + 3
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
        ('돈이 들어오는 곳', '① 중개 수수료(청소·부분시공·이사 정액) ② 커머스 제휴 3%', '+ ② 입점 판매 6%·기존 고객 재구매 ③ 제휴처 이용료(스위치)', '+ ① CARE 보수 공사 중개 수수료, ② 입점 10%'),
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
        ('입점 판매 수수료 조건', '2년 차 6%, 3년 차 10%', '커머스 매출이 비례해 줄어듦', '판매자 3~5곳 입점 조건 협상'),
        ('PG 결제 수수료율', '결제액 구간별 1.77~3.30%(스마트스토어 구간 참고)', '커머스에서 실제로 남는 몫', 'PG사 2~3곳 견적(예상 결제액 제시)'),
        ('기존 고객 재구매율', '지난해까지 이사 고객의 20%가 한 해에 74만 원', '4년 차 이후 반복 매출', '1단계 고객의 입주 6개월·12개월 뒤 구매 여부'),
        ('정기 서비스 전환율·이탈률', '정기 청소: 이사 고객 5% 전환, 월 4% 이탈, 5만9,900원 × 연 24회 × 15%. 연 1회형 관리: 10% 전환, 월 2% 이탈, 연 약 35만 원 × 10%(정기 홈서비스 근거 2026-11-29, 전환율은 국내 근거 없음)', '확장 축 선택(커머스 vs 정기)', '1단계 고객에게 입주 후 정기 청소·세척 제안, 업체 3~5곳과 정기 수수료 협상'),
        ('거주 중 재이용·신규 유입비', '재이용 50%, 나머지는 이사 1건 광고비와 같음', 'CARE 손익', '1단계 고객 입주 6개월 뒤 재문의율, 거주 중 고객 따로 모집'),
    ]
    for i, row in enumerate(meas):
        for j, v in enumerate(row):
            c = ms.cell(row=4 + i, column=1 + j, value=v); c.alignment = WRAP; c.border = BOX
    for col, w in zip('ABCD', (34, 40, 26, 44)): ms.column_dimensions[col].width = w
    ms['A12'] = '이사 연결은 성과 수수료를 빼고 정액으로 둠(화물자동차 운수사업법 개정 2026-08-26 국회 통과, 무허가 유상 중개 금지). 정액 허용 여부도 법 검토 필요'; ms['A12'].font = GREY

    # ---------------- 바뀐 점
    ch_ = wb.create_sheet('변경 이력')
    ch_['A1'] = 'v3 → v4(2026-11-29, 사용자 결정)'; ch_['A1'].font = TITLE
    changes = [
        ('확장 축 스위치(2026-11-29)', '가정 결정 스위치에 "3년 확장 축" 추가(커머스 중심 / 정기 서비스 중심, 처음 값 커머스 중심 = 기존 결과 그대로). 정기 서비스 중심이면 커머스는 3년 내내 제휴 3%(PG 없음), 입주 후 정기 홈서비스 중개 수수료 추가: 정기 고객 = 지난해까지 이사 고객 × 전환율, 월 이탈 반영 연평균 활성 고객 × 1회 단가 × 연 이용 횟수 × 수수료율 × (1 − 직거래 이탈). 방문 원가는 업체, 우리는 건당 운영비·정산·분쟁 충당·작은 매니저 부하만, 유입비 0. 정기 서비스는 두 갈래(정기 청소 / 에어컨·세탁기 세척·방역 같은 연 1회형 관리)로 나눠 가정 ⑩에 넣음(리서치/확장/정기 홈서비스 근거 2026-11-29.md 7절 추천값). 손익계산서에 "정기 서비스 수수료" 줄, 요약에 "확장 축 비교" 표(두 축 동시, 계산 시트 아래 비교 블록). 사용자 입력 16개 그대로 옮김'),
        ('광고 운영 원칙 문구(2026-11-29)', '가정 시트 "유료 방문 1회당 광고비" 바로 아래에 광고 운영 원칙 안내 문구 한 줄 추가(입력값 아님, 계산에 안 씀): 이사업체 핵심 키워드 상위 자리는 사지 않고 준비형 키워드와 SNS로 모음. 상위 자리를 사면 클릭당 약 6,200원, 3년 차 영업이익 약 1.1억 감소(클릭당 광고비 추정 2026-11-29). 클릭당 광고비 2,000원 등 모든 값은 그대로(사용자 결정)'),
        ('큰 가정 표시·근거 문구(2026-11-29)', '가정 시트에 결과를 크게 움직이는 큰 가정 12개(인건비 제외)를 표시: 항목 칸 연보라, J열에 ★·☆와 큰 가정 번호·민감도(±20%일 때 3년 차 영업이익 변화, 처음 값 기준). 딥리서치 결과로 전환율 3개·유료 광고 비중·클릭당 광고비의 근거 성격과 문구를 바꿈(값은 그대로). 단위당 공헌이익 유입비 줄 비고에 Angi 요청 1건당 마케팅비 참고값 추가'),
        ('바뀐 칸 주황색 표시 수정(2026-11-29)', '가정 시트에서 처음 값과 달라진 칸이 주황색으로 안 보이던 것을 고침(조건부 서식 채우기 색을 엑셀이 읽는 배경색으로 지정). 바뀐 칸은 주황 배경에 굵은 주황 글씨로 표시. 손익계산서 "판매비와관리비" → "판관비"(사용자 변경)'),
        ('근거 표기·공헌이익 2단계(2026-11-29)', '가정 근거에 "재무 모델 기본 시나리오"로 적혀 있던 17개를 실제 근거(대부분 팀 추정, 근거 없음)로 바꿈. 단위당 공헌이익을 ① 유입비 빼기 전(처음부터 양수여야 함) / ② 유입비 뺀 뒤로 나누고, 유입비 회수에 필요한 재구매 횟수 추가. 손익계산서 영업이익 YoY 줄은 사용자가 지워 빌더에서도 뺌'),
        ('손익분기 수 음수 오류(2026-11-29)', '고정비가 제휴처 이용료·재구매로 이미 메워지면 손익분기 프로젝트 수가 음수로 나오던 것을 0으로'),
        ('PG 수수료 구간 자동(2026-11-29)', 'PG 결제 수수료율 2.5% 고정 → 그해 우리 앱 결제액(커머스 거래액)이 3억·5억·10억·30억 중 어느 구간인지에 따라 1.77%·2.33%·2.48%·2.73%·3.30% 자동 적용. 구간 경계와 수수료율은 가정 시트 ⑨에서 수정'),
        ('시트 이름(2026-11-29, 사용자 변경)', '핵심지표 → 지표값, 단위경제 → 단위당 공헌이익. 시트 보호 해제(편집 가능)'),
        ('결제 수수료 분리(2026-11-29)', '"결제·정산·분쟁 충당 = 매출 × 5%"를 둘로 나눔: PG 결제 수수료 = 커머스 입점 판매 거래액 × 2.5%(1년 차·제휴 방식이면 0, 서비스 중개는 업체 직접 결제라 0), 정산·분쟁 충당 = 매출 × 2%. 손익계산서 매출원가에 따로 표시, 단위경제에도 반영'),
        ('수식 읽기 쉽게(2026-11-29)', '보고 시트 수식을 INDEX 대신 =IF(시나리오="보수", 계산!보수 칸, 계산!기본 칸)/억 으로. "시나리오"(계산!K5)와 "억"(계산!K6)은 이름 정의. 자동화율 100%면 매니저 0명(최소 1명 규칙 해제)'),
        ('사용성·연동 점검(2026-11-29)', '가정 88개 모두 결과에 연결 확인(엑셀로 하나씩 바꿔 시험). 핵심지표의 시장 규모 숫자(351만·35.1만 가구)를 가정 입력으로 옮김. 숫자가 박힌 비고를 가정값 연동 문구로. 가정 시트: 묶음 제목, 처음 값 열, 바뀐 칸 주황색, 바뀐 개수 표시, 입력 범위 검사. 0으로 나누기 방지. 시트 보호는 하지 않음(편집 가능)'),
        ('자동화율 100% 오류 수정(2026-11-29)', '매니저 수를 (일감 × (1 − 자동화율)) ÷ 처리 건수로 바꿔 100%에서도 0으로 나누지 않게 함. 100%면 매니저 최소 1명(예외 처리)만 남음'),
        ('시나리오 드롭다운(2026-11-29)', '요약 C4·손익계산서/핵심지표/단위경제 F1에 드롭다운. 모두 계산!K4에 연결돼 한 곳에서 바꾸면 전부 바뀜. 드롭다운은 tools/finalize_bm_xlsx.py가 엑셀로 붙임'),
        ('보고 양식(2026-11-29)', '주식 리포트 추정 손익표 형식: 요약·손익계산서·지표값·단위당 공헌이익 시트(연도 가로, 시나리오 선택, YoY·이익률, 억원, 음수 괄호). 기존 손익 시트는 "계산" 엔진으로 뒤로 보냄'),
        ('회원·MAU(2026-11-29 추가)', '누적 회원 = 자체 가입 + 제휴 채널 고객. MAU = 월평균 신규 회원 × 활발 기간 3개월 + 지난해까지 회원 × 월 활성률 7%(오늘의집 약 11%, Thumbtack 약 4%의 중간). 매출 계산에는 쓰지 않는 참고 지표'),
        ('커머스 입점 수수료', '12% → 2년 차 6%, 3년 차 10%. 12%는 오늘의집 블로그 수치(신뢰도 낮음) 하나로 잡았던 값. 공정위 온라인몰 평균 실질수수료율 10.0%, 쿠팡 가구 10.8%, 스마트스토어 약 3~6% 기준으로 바꿈'),
        ('기존 고객 재구매', '이사가 아니어도 공간 변화로 다시 사는 커머스. 커머스 수수료만 잡고, 지난해까지 쌓인 이사 고객만(유입비 0), 매니저 없음. 재구매율 20%는 가정'),
        ('단위경제', '프로젝트 1건 공헌이익은 이사·CARE만으로 계산(재구매 제외). 재구매 1건 공헌이익은 따로'),
        ('v3에서 이어진 것', 'IMPROVE·계획 이용료 없음, 계정 3개(중개 수수료·커머스 수수료·제휴처 이용료), 스위치 3개'),
    ]
    hdr(ch_, 3, ['바뀐 곳', '내용'])
    for i, (a, b) in enumerate(changes):
        ch_.cell(row=4 + i, column=1, value=a).border = BOX
        c = ch_.cell(row=4 + i, column=2, value=b); c.alignment = WRAP; c.border = BOX
    ch_.column_dimensions['A'].width = 20
    ch_.column_dimensions['B'].width = 100

    report_sheets(wb, R, N, RX)
    wb.save(out)
    print('saved', out)


if __name__ == '__main__':
    build(sys.argv[1])
