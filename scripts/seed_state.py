#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""미니앱(neulbom-notices)의 SQLite에서 정적 웹 갱신 스크립트의 초기 상태를 만든다.

한 번만 돌리는 시드 도구다. update_data.py 자체는 이 스크립트나 SQLite 없이
scripts/state/*.json 만으로 동작한다.

    python scripts/seed_state.py --sqlite /경로/neulbom.sqlite3

만들어지는 파일:
    scripts/state/historical.json  광주 학교 정보, 26·25학년도 작년 공고 비교 데이터,
                                   전남 교육청 공고(수동 수집분)
    scripts/state/cache.json       공고별 상세(수업 요일·첨부 목록)와 첨부 일정 추출 캐시
"""
import os
import sys
import json
import sqlite3
import argparse

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
STATE_DIR = os.path.join(ROOT, "scripts", "state")


def load_json_text(text):
    if text is None:
        return None
    try:
        return json.loads(text)
    except Exception:
        return None


def main():
    ap = argparse.ArgumentParser(description="미니앱 SQLite에서 scripts/state 초기 시드 생성")
    ap.add_argument("--sqlite", required=True, help="neulbom.sqlite3 경로")
    args = ap.parse_args()

    con = sqlite3.connect(args.sqlite)
    meta = {k: v for k, v in con.execute("SELECT k, v FROM meta")}

    st = load_json_text(meta.get("list")) or {}
    ast = load_json_text(meta.get("after_list")) or {}
    rows = st.get("rows") or []
    after_rows = ast.get("rows") or []

    details = {}
    for nid, data in con.execute("SELECT id, data FROM details"):
        d = load_json_text(data)
        if d:
            details[nid] = d
    attf = {}
    attf_ts = {}
    for nid, ts, data in con.execute("SELECT id, ts, data FROM attf"):
        d = load_json_text(data)
        if d is not None:
            attf[nid] = d
            attf_ts[nid] = ts
    after_details = {}
    for nid, data in con.execute("SELECT id, data FROM after_details"):
        d = load_json_text(data)
        if d:
            after_details[nid] = d
    after_attf = {}
    after_attf_ts = {}
    for nid, ts, data in con.execute("SELECT id, ts, data FROM after_attf"):
        d = load_json_text(data)
        if d is not None:
            after_attf[nid] = d
            after_attf_ts[nid] = ts

    jne = []
    for (data,) in con.execute("SELECT data FROM jne_notices ORDER BY ts DESC"):
        d = load_json_text(data)
        if d:
            jne.append(d)

    historical = {
        "school_info": load_json_text(meta.get("school_info")) or {},
        "yoy_last_year": load_json_text(meta.get("yoy_last_year")) or {},
        "yoy_2025": load_json_text(meta.get("yoy_2025")) or {},
        "jne_notices": jne,
        "jne_updated_ts": float(meta.get("jne_updated_ts") or 0),
        "jne_updated_at": meta.get("jne_updated_at") or "",
    }

    hub_cache = {}
    for r in rows:
        nid = r[0]
        d = details.get(nid) or {}
        atts = []
        for a in d.get("attachments") or []:
            if a.get("file_no"):
                atts.append([a.get("name") or "", a.get("file_no")])
        ent = {
            "days": d.get("days") or "",
            "atts": atts,
            "cat": d.get("category") or "",
            "f": attf.get(nid),
            "ts": attf_ts.get(nid) or 0,
        }
        hub_cache[nid] = ent

    after_cache = {}
    for r in after_rows:
        nid = r[0]
        after_cache[nid] = {
            "d": after_details.get(nid) or {},
            "f": after_attf.get(nid),
            "ts": after_attf_ts.get(nid) or 0,
        }

    cache = {
        "_note": "update_data.py 상태 캐시 — 공고별 상세(요일·첨부 목록)와 첨부 추출 결과. 직접 고치지 않아도 된다.",
        "heur_version": 11,
        "after_heur_version": 4,
        "hub": hub_cache,
        "after": after_cache,
    }

    os.makedirs(STATE_DIR, exist_ok=True)
    with open(os.path.join(STATE_DIR, "historical.json"), "w", encoding="utf-8") as f:
        json.dump(historical, f, ensure_ascii=False, indent=1)
        f.write("\n")
    with open(os.path.join(STATE_DIR, "cache.json"), "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=1)
        f.write("\n")

    print("historical.json: 학교 %d, 작년(26) %d, 25학년도 %d, 전남교육청 %d" % (
        len((historical["school_info"] or {}).get("schools") or {}),
        len((historical["yoy_last_year"] or {}).get("schools") or {}),
        len((historical["yoy_2025"] or {}).get("schools") or {}),
        len(jne)))
    print("cache.json: 허브 %d건(첨부 추출 %d), 방과후 %d건(추출 %d)" % (
        len(hub_cache), sum(1 for v in hub_cache.values() if v.get("f")),
        len(after_cache), sum(1 for v in after_cache.values() if v.get("f"))))
    return 0


if __name__ == "__main__":
    sys.exit(main())
