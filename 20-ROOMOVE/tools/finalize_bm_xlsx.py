# -*- coding: utf-8 -*-
"""3개년 BM 엑셀 마무리: 시나리오 드롭다운(양식 컨트롤) 붙이기 + 전체 재계산 + 창 숨김 해제 후 저장

build_bm_3y_v4.py로 만든 뒤 실행한다. 'Office 인증 마법사' 창이 뜨면 자동으로 닫는다.
드롭다운은 모두 계산!$K$4(1=기본, 2=보수)에 연결돼 어느 시트에서 바꿔도 같이 바뀐다.

사용: python 20-ROOMOVE/tools/finalize_bm_xlsx.py <xlsx>
"""
import os
import sys
import threading
import time

import win32com.client as w
import win32con
import win32gui
import win32process

DROPS = [('요약', 'C4'), ('손익계산서', 'F1'), ('지표값', 'F1'), ('단위당 공헌이익', 'F1')]

path = os.path.abspath(sys.argv[1])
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


try:
    rt(lambda: setattr(xl, 'DisplayAlerts', False))
    wb = rt(lambda: xl.Workbooks.Open(path))
    for name, addr in DROPS:
        ws = rt(lambda: wb.Worksheets(name))
        rng = rt(lambda: ws.Range(addr))
        width = min(rng.Width, 90)
        dd = rt(lambda: ws.DropDowns().Add(rng.Left, rng.Top, width, rng.Height))
        dd.ListFillRange = "'계산'!$K$1:$K$2"
        dd.LinkedCell = "'계산'!$K$4"
        dd.DropDownLines = 2
    rt(lambda: setattr(wb.Worksheets('계산').Range('K4'), 'Value', 1))  # 드롭다운 연결 때 비워지는 값 복구(기본)
    # 시트 보호는 하지 않음(2026-11-29 사용자: 편집이 안 됨). 수식 칸은 회색·흰 칸 안내로만 구분
    rt(lambda: xl.CalculateFull())
    while rt(lambda: xl.CalculationState) != 0:
        time.sleep(0.5)
    rt(lambda: setattr(wb.Windows(1), 'Visible', True))
    rt(lambda: wb.Worksheets('요약').Activate())
    rt(lambda: wb.Save())
    rt(lambda: wb.Close(False))
    print('saved', path)
finally:
    rt(lambda: xl.Quit())
    stop = True
