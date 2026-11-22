# -*- coding: utf-8 -*-
"""site_settings.py — 病院ごとに変える値（../data/site.json）を drjoy_import から読む。20261122

本体の tools/contract.py の load_site と同じファイルを読む（drjoy_import は本体の tools を import しないので、ここで読む）。
"""
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
KIT_ROOT = os.path.dirname(HERE)


def load(path=None):
    """data/site.json → dict（"_" で始まる項目は除く）。無ければ空の dict。"""
    try:
        with open(path or os.path.join(KIT_ROOT, "data", "site.json"), encoding="utf-8-sig") as f:
            return {k: v for k, v in json.load(f).items() if not k.startswith("_")}
    except FileNotFoundError:
        return {}


SITE = load()


def get(key, default=None):
    v = SITE.get(key)
    return default if v in (None, "") else v


def start_month():
    """'2026-11' → (2026, 11)。"""
    y, m = str(get("start_month", "2026-11")).split("-")
    return int(y), int(m)


def drjoy_template():
    """Dr.JOY の勤務予定の取り込み用の雛形（Dr.JOY の取り込み画面から落とす work-schedule_v3.xlsx）の場所。
    data/site.json の drjoy_template。空なら drjoy_import/work-schedule_v3.xlsx。"""
    return get("drjoy_template") or os.path.join(HERE, "work-schedule_v3.xlsx")
