#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
把抓取快照同步为工作台需要的 data/today.json 与 data/yesterday.json。
- 优先用 reports/workbench_data.json 作为 today.json（已合并新书+阅读，且含日增/排名变化）
- 同时扫描 data/fanqie_female_*_ranks_*.json，按日期合并新书榜+阅读榜
- 最新日期兜底生成 today.json，次新日期生成 yesterday.json
"""

import json
import glob
import re
from pathlib import Path

DATA_DIR = Path("data")
REPORTS_DIR = Path("reports")


def to_wan(v):
    if v is None or v == "":
        return None
    try:
        s = str(v).replace("万", "").replace("字", "").replace(",", "").strip()
        n = float(s)
    except ValueError:
        return None
    return round(n / 10000, 2) if n > 1000 else round(n, 2)


def merge_day(day_files):
    books = []
    for f in day_files:
        snap = json.load(open(f, encoding="utf-8"))
        rt = snap.get("rank_type", "")
        rank_label = "阅读榜" if ("阅读" in rt or "read" in rt.lower()) else "新书榜"
        for cat in snap.get("categories", []):
            cat_name = cat.get("name", "")
            for idx, b in enumerate(cat.get("books", [])):
                books.append({
                    "rankLabel": rank_label,
                    "gender": "女频",
                    "category": cat_name,
                    "rank": b.get("rank", idx + 1),
                    "title": b.get("title", ""),
                    "author": b.get("author", ""),
                    "readsWan": to_wan(b.get("reads")),
                    "wordWan": to_wan(b.get("wordNumber")),
                    "publishTime": b.get("publish_time", ""),
                    "url": b.get("url", ""),
                    "bookid": b.get("bookid", ""),
                    "tags": "",
                    "intro": b.get("intro", ""),
                })
    return books


def main():
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    # 1) 优先用 workbench_data.json 作为 today.json
    wb = REPORTS_DIR / "workbench_data.json"
    today_json = DATA_DIR / "today.json"
    if wb.exists():
        today_json.write_text(wb.read_text(encoding="utf-8"), encoding="utf-8")
        print("today.json <- reports/workbench_data.json")
    else:
        print("workbench_data.json 不存在，后续用快照兜底")

    # 2) 扫描所有女频快照，按日期分组
    files = glob.glob(str(DATA_DIR / "fanqie_female_*_ranks_*.json"))
    by_date = {}
    for f in files:
        m = re.search(r"_ranks_(\d{8})\.json$", f)
        if not m:
            continue
        by_date.setdefault(m.group(1), []).append(f)

    dates = sorted(by_date.keys())
    print("发现快照日期:", dates)

    # 3) 兜底生成 today.json（仅当 workbench_data.json 不存在时）
    if not today_json.exists() and dates:
        latest = dates[-1]
        today_books = merge_day(by_date[latest])
        today_json.write_text(
            json.dumps(
                {"today_date": latest, "prev_date": "", "books": today_books},
                ensure_ascii=False, indent=2,
            ),
            encoding="utf-8",
        )
        print(f"兜底生成 today.json：{latest}，{len(today_books)} 本")

    # 4) 生成 yesterday.json（次新日期，必须同时含新书榜 + 阅读榜）
    yesterday_json = DATA_DIR / "yesterday.json"
    if len(dates) >= 2:
        prev = dates[-2]
        prev_books = merge_day(by_date[prev])
        yesterday_json.write_text(
            json.dumps(
                {"prev_date": prev, "books": prev_books},
                ensure_ascii=False, indent=2,
            ),
            encoding="utf-8",
        )
        labels = sorted({b["rankLabel"] for b in prev_books})
        print(f"生成 yesterday.json：{prev}，{len(prev_books)} 本，榜单={labels}")
    else:
        print("仅一天快照，跳过 yesterday.json")


if __name__ == "__main__":
    main()
