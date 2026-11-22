# -*- coding: utf-8 -*-
"""naika_members.py — 内科（ファースト）の初期メンバーを「4科の専攻医＋名指しの医師」で作る。20261122

追加機能（extras/naika_members）。tools/ に写すと、月の設定（make_month.build_config）が config の fixedMembers に入れる。
写さなければ、内科（ファースト）の初期メンバーは、ほかの提出単位と同じく所属パターン（data/dept_map.json）に当たる全員。
名指しの医師は data/naika_ippan_members.json（このフォルダに見本がある）。
"""
import json
import os

import contract as C


OWNER = "内科"                     # 提出単位の名前（frames.json の owner）
MEMBERS_FILE = os.path.join(C.DATA, "naika_ippan_members.json")


def ingai_logins(year, month):
    """その月（無ければ前の月）の共有マスターで、どこかの「貴科リスト」で院外研修専従になっている医師のログイン（小文字）。"""
    import master_store as MS
    out = set()
    for y, m in ((year, month), (year - 1, 12) if month == 1 else (year, month - 1)):
        try:
            mst = MS.load(MS.master_path(C.prod_month_dir(y, m), y, m), y, m)
        except Exception:
            continue
        got = {str(x.get("login") or "").lower() for e in (mst.get("depts") or {}).values()
               for x in e.get("roster") or [] if C.work_of(x) == "ingai"}
        if any((e.get("roster") or []) for e in (mst.get("depts") or {}).values()):
            return got                            # その月に名簿があれば、その月の区分で決める
        out |= got
    return out


def members(roster, dept_map, year, month, log=print, named=None, ingai=None):
    """内科の初期メンバー [{login, name}]（管理者 20261031）。
    専攻医 = 内科の所属（dept_map の4科）に当たる専攻医の全員から、院外研修専従を除く。
    教員・大学院生 = data/naika_ippan_members.json に名指しした人（R8.9〜11 に内科の当直に入った人）だけ。
    初期研とその他の職位は入れない。"""
    pats, _ranks = C.dept_map_entry(dept_map.get(OWNER))
    if named is None:
        with open(MEMBERS_FILE, encoding="utf-8-sig") as f:
            named = {str(x["login"]).lower() for x in json.load(f).get("members") or []}
    ingai = ingai_logins(year, month) if ingai is None else ingai
    out, n_sen, n_named, n_ingai = [], 0, 0, 0
    for r in roster:
        if not r.get("doctor", True) or not any(t and t in (r.get("dept") or "") for t in pats):
            continue
        lg = str(r.get("login") or "").lower()
        rank = C.rank_of(r.get("title"))
        if rank == "専":
            if lg in ingai:
                n_ingai += 1
                continue
            n_sen += 1
        elif rank in ("教", "研") and lg in named:
            n_named += 1
        else:
            continue
        out.append({"login": r["login"], "name": r.get("name") or ""})
    log(f"  内科の初期メンバー: 専攻医 {n_sen} 名（院外研修専従 {n_ingai} 名を除く）＋ 教員・大学院生 {n_named} 名")
    return out
