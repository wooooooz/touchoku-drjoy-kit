# -*- coding: utf-8 -*-
"""dtx_common.py — Dr.JOY の取り込み用 xlsx を作るときに使う小さな関数。20261122

もとは時間外勤務の統計（dtx18_stats.py）の中にあったもの。公開版では統計を外したので、
dtx14_to_drjoy_schedule.py と interval_v2.py が使う分だけをここに移した（中身は変えていない）。
"""
from __future__ import annotations

import glob
import os
import re
from datetime import date, datetime, timedelta
from typing import Optional

try:
    import jpholiday as _jph     # 日本の国民の祝日（入っていなければ土日だけで判定）
except Exception:
    _jph = None


def _ws_full(ws):
    """Dr.JOY直出力のxlsxは <dimension> が壊れていることがあり、read_onlyだと A1:A1 と
    誤読して1列しか読めない。reset_dimensions() で実データ全体を読めるようにする（速度は維持）。
    通常のシートでは無害。失敗は無視。20260605"""
    try:
        ws.reset_dimensions()
    except Exception:
        pass
    return ws


MAX_SLOTS = 10


def norm_name(s) -> str:
    if s is None:
        return ""
    t = str(s)
    t = t.replace("　", "").replace(" ", "")
    t = t.replace("髙", "高").replace("﨑", "崎")
    return t.strip()


_DATE_RE = re.compile(r"(\d{4})\D+(\d{1,2})\D+(\d{1,2})")

def date_ord(v) -> int:
    """日付っぽい値 -> 日単位ordinal(int)。失敗0
    対応: date/datetime, Excelシリアル(数値), '2026/5/1', '2026-05-01', '2026年05月01日' 等"""
    if v is None:
        return 0
    try:
        if hasattr(v, "toordinal"):
            return int(v.toordinal())
        if isinstance(v, (int, float)):
            # Excelシリアル(1900基準): 25569 = 1970-01-01。ここでは年月日文字列が主なので数値は稀
            return int(v)
        s = str(v).strip()
        if not s:
            return 0
        m = _DATE_RE.search(s)
        if m:
            import datetime as _dt
            y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
            return _dt.date(y, mo, d).toordinal()
    except Exception:
        pass
    return 0


DUTY_TYPES = ("昼", "夜", "休", "昼夜")


def cell_date(v):
    """セル値を date に。失敗 None。"""
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    o = date_ord(v)
    return date.fromordinal(o) if o > 0 else None


def is_jp_holiday(d) -> bool:
    """日本の国民の祝日か（土日は含めない）。jpholiday未導入ならFalse。"""
    if _jph is None:
        return False
    try:
        return bool(_jph.is_holiday(d))
    except Exception:
        return False


def is_holiday_date(d, holiday_cell=None) -> bool:
    """休日か＝土日 or 国民の祝日 or 休日列が非空。
    ※ソースの曜日/休日列は当直行で空のことがあるので、日付から土日・祝日を判定する。"""
    if d.weekday() >= 5:           # 土(5)・日(6)
        return True
    if holiday_cell is not None and str(holiday_cell).strip() != "":
        return True
    return is_jp_holiday(d)


def duty_window(d, duty_type, next_holiday):
    """当直時間帯 (start_dt, end_dt) を返す。d は date。Module4 ProcessDutyInArray 準拠。"""
    base = datetime(d.year, d.month, d.day)
    nxt = base + timedelta(days=1)
    if duty_type == "昼":
        return base + timedelta(hours=9), base + timedelta(hours=17, minutes=15)
    if duty_type in ("夜", "休"):
        s = base + timedelta(hours=17, minutes=15)
        e = (nxt + timedelta(hours=9)) if next_holiday else (nxt + timedelta(hours=8, minutes=30))
        return s, e
    if duty_type == "昼夜":
        s = base + timedelta(hours=9)
        e = (nxt + timedelta(hours=9)) if next_holiday else (nxt + timedelta(hours=8, minutes=30))
        return s, e
    return None, None


def is_er_peds(dept) -> bool:
    """救急部/小児科か（当直まるごと加算＝宿日直許可なしの対象）。
    前方一致で判定。部分一致だと「外科(肝胆膵・乳腺)」等が "小児" を含んで誤ヒットするため。"""
    d = str(dept).strip() if dept is not None else ""
    return d.startswith("救急") or d.startswith("小児")


def normalize_position(pos) -> str:
    """VBA NormalizePosition と一致"""
    if pos is None:
        return ""
    p = str(pos).strip()
    if p.endswith("専攻医") or p.startswith("専攻医"):
        return "専門研修医"
    if p.startswith("大学院生"):
        return "大学院生"
    if p == "精神保健指定医":
        return "医師"
    if "初期研" in p or "初期研修医" in p:
        return "初期研修医"
    if p == "歯科医師":
        return "医師"
    return p


def find_latest(folder: str, pattern: str) -> Optional[str]:
    """フォルダ内の最新ファイルを返す（~$ロックファイル除外）"""
    paths = []
    for p in glob.glob(os.path.join(folder, pattern)):
        name = os.path.basename(p)
        if name.startswith("~$"):
            continue
        paths.append(p)
    if not paths:
        return None
    paths.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    return paths[0]


def _dept_leaf(s: str) -> str:
    """所属名履歴（階層含む・"/科名/" 等）から末端の科名を取り出す。"""
    s = str(s or "").strip()
    for sep in (" > ", " ＞ ", "＞", ">", "/", "／"):
        if sep in s:
            parts = [x.strip() for x in s.split(sep) if x.strip()]
            if parts:
                return parts[-1]
    return s
