# -*- coding: utf-8 -*-
"""excel_speed.py — 毎日の反映の前に Excel の速さを測り、遅ければ Windows 入力エクスペリエンスを再起動する。20261122

追加機能（extras/excel_speed）。tools/ に写すと、dtx14_daily_sync が毎日の回の最初に check_excel_speed を呼ぶ。
写さなければ測らない（反映はそのまま動く）。
もとは、ある PC で Windows 入力エクスペリエンス（TextInputHost.exe）が暴走して Excel の COM の呼び出しが
約25倍遅くなったことへの手当て（2026-10-28）。同じことが起きない PC では要らない。
"""
import time


XL_PROBE_N = 50              # 空のブックのセルに書く回数
XL_SLOW_SEC = 2.0            # これより遅ければ Windows 入力エクスペリエンスを再起動する（正常 約0.5秒・暴走中 約4秒）


def excel_probe(n=XL_PROBE_N):
    """Excel の COM 呼び出しの速さ = 空のブックのセルに n 回書く秒数（Excel の起動の時間は含めない）。"""
    import win32com.client
    xl = win32com.client.DispatchEx("Excel.Application")
    try:
        xl.Visible = False
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Add()
        ws = wb.Worksheets(1)
        t = time.time()
        for i in range(n):
            ws.Cells(1 + i, 1).Value = i
        sec = time.time() - t
        wb.Close(SaveChanges=False)
        return sec
    finally:
        xl.Quit()


def restart_text_input():
    """Windows 入力エクスペリエンス（TextInputHost.exe）を止める。Windows が数秒で起動し直す（20261028 実測）。"""
    import subprocess
    r = subprocess.run(["taskkill", "/F", "/IM", "TextInputHost.exe"], capture_output=True, timeout=30,
                       stdin=subprocess.DEVNULL, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return r.returncode == 0


def check_excel_speed(warn, probe=excel_probe, restart=restart_text_input, wait=5, log=print):
    """Excel が遅ければ Windows 入力エクスペリエンスを再起動する（管理者 20261028）。
    10/25 から TextInputHost が暴走して COM の呼び出しが約25倍遅くなり、15時の反映が3分→42分に延びた。
    再起動しても遅ければ警報に載せる（PC の再起動を勧める）。測れなければログだけ。"""
    try:
        sec = probe()
    except Exception as e:
        log(f"  ⚠ Excel の速さを測れない: {type(e).__name__}: {e}")
        return None
    if sec < XL_SLOW_SEC:
        log(f"  Excel の速さ: セル{XL_PROBE_N}回 {sec:.2f}秒（正常）")
        return sec
    log(f"  ⚠ Excel が遅い: セル{XL_PROBE_N}回 {sec:.2f}秒 → Windows 入力エクスペリエンスを再起動する")
    try:
        ok = restart()
    except Exception as e:
        ok = False
        log(f"  ⚠ 再起動に失敗: {type(e).__name__}: {e}")
    time.sleep(wait)
    try:
        sec2 = probe()
    except Exception as e:
        log(f"  ⚠ 再起動のあと Excel の速さを測れない: {type(e).__name__}: {e}")
        return None
    if sec2 < XL_SLOW_SEC:
        log(f"  再起動{'した' if ok else 'を試みた'} → セル{XL_PROBE_N}回 {sec2:.2f}秒（戻った）")
    else:
        msg = (f"Excel が遅いまま（セル{XL_PROBE_N}回 {sec:.2f}秒 → 入力エクスペリエンスの再起動後 {sec2:.2f}秒）。"
               "15時の反映が長引くので、PC の再起動を")
        log(f"  ⚠ {msg}")
        if msg not in warn:
            warn.append(msg)
    return sec2
