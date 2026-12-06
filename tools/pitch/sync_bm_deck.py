"""BM 엑셀 → 팀 장표 숫자 연결 (2026-12-06, 사용자 "엑셀 다 연결되게 해 달라니깐?")

장표의 BM 숫자는 손으로 고치지 않고 이 한 줄로 엑셀과 맞춘다.

  python venture/tools/pitch/sync_bm_deck.py            # 미리보기: 바뀔 값(덱 → 엑셀) 차이표만
  python venture/tools/pitch/sync_bm_deck.py --apply    # 열린 PowerPoint 창에 반영하고 저장, 전후표 출력
  python venture/tools/pitch/sync_bm_deck.py --apply --render 35 40   # 반영 뒤 장 PNG
  python venture/tools/pitch/sync_bm_deck.py --record   # 구글 왕복 대비: 도형 순서·장 제목을 대응표에 기록
  python venture/tools/pitch/sync_bm_deck.py --from-file  # 열린 Excel 대신 저장된 엑셀 파일 값

- 엑셀: BM v5가 Excel 창에 열려 있으면 그 창의 값(저장 안 된 수정 포함)을 COM으로 읽기만 한다.
  저장·닫기·교체하지 않는다. 열려 있지 않으면 저장된 파일을 읽는다.
- 장표: 열린 PowerPoint 창(팀 장표 구글 1513)을 파일 모니커로 잡아 고친다. 창을 닫지 않는다.
- 대응표: venture/20-ROOMOVE/tools/deck_numbers_map.json (도형 태그 NUM=키 ↔ 엑셀 칸 ↔ 표시 형식).
  장은 태그 NUMSLIDE → SlideID → 제목 글, 도형은 태그 NUM → 도형 이름 → 장 안 도형 순서로 찾으므로
  구글 슬라이드 왕복으로 장 번호·이름이 바뀌어도 따라간다.
- 엔진: venture/20-ROOMOVE/tools/sync_deck_numbers.py (형식·그래프·폭포 막대 처리는 거기 있음).
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOMOVE = os.path.normpath(os.path.join(HERE, '..', '..', '20-ROOMOVE'))
sys.path.insert(0, os.path.join(ROOMOVE, 'tools'))

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')

import sync_deck_numbers as engine  # noqa: E402


def main():
    args = sys.argv[1:]
    if not any(a in args for a in ('--apply', '--check', '--values', '--record')):
        args = ['--check'] + args   # 기본은 미리보기
    os.chdir(ROOMOVE)
    sys.argv = ['sync_bm_deck'] + args
    rc = engine.main()
    if '--check' in args:
        print('\n(미리보기만 함. 반영하려면 --apply)')
        return 0
    return rc


if __name__ == '__main__':
    sys.exit(main())
