#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
番茄小说每日扫榜 + 黑马增量监控日报（仅女频）
依赖: pandas, openpyxl
可选: jieba (分词更准确，未安装自动降级)

输出:
  - ./reports/fanqie_daily_report_YYYYMMDD.xlsx (4 个 Sheet)
  - ./reports/fanqie_daily_report_YYYYMMDD.csv  (UTF-8 CSV)
  - ./reports/workbench_data.json               (工作台 JSON)
  - ./reports/workbench_data.js                 (工作台自动加载脚本，支持 file://)
"""

import json
import re
import sys
from datetime import datetime
from pathlib import Path
from collections import Counter

import pandas as pd

# =========================
# 配置区
# =========================
DATA_DIR = Path("./data")
OUTPUT_DIR = Path("./reports")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# ---- 频道过滤：只保留女频 ----
GENDER_FILTER = "female"          # "female" / "male" / None(全部)

# ---- 黑马阈值 ----
MAX_WORD_COUNT_WAN = 30
MIN_READ_DELTA_WAN = 2
MIN_RANK_JUMP = 10

# ---- 高热评词汇阈值 ----
HOT_MIN_SCORE = 8.5
HOT_MIN_READS_WAN = 10
HOT_BLACKHORSE_WEIGHT = 3
HOT_HIGH_SCORE_WEIGHT = 2


# =========================
# 通用工具函数
# =========================

def parse_wan(value):
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, (int, float)):
        n = float(value)
        return n / 10000.0 if n > 1000 else n
    s = str(value).strip().replace(",", "").replace("字", "")
    if not s:
        return None
    if "万" in s:
        try:
            return float(s.replace("万", ""))
        except ValueError:
            return None
    try:
        n = float(s)
        return n / 10000.0 if n > 1000 else n
    except ValueError:
        return None


def safe_int(value, default=None):
    if value is None:
        return default
    if isinstance(value, (int, float)) and not pd.isna(value):
        return int(value)
    s = str(value).strip().replace("第", "").replace("名", "")
    m = re.search(r"\d+", s)
    return int(m.group()) if m else default


def _tokenize_texts(texts):
    words = []
    try:
        import jieba
        for t in texts:
            for w in jieba.cut(t):
                w = w.strip()
                if len(w) >= 2 and not re.fullmatch(r"[\d\W_]+", w):
                    words.append(w)
        return words
    except ImportError:
        pass

    for t in texts:
        tokens = re.split(r"[\s,，、。；;|/]+", t)
        for tok in tokens:
            tok = tok.strip()
            if 2 <= len(tok) <= 6:
                words.append(tok)
            for i in range(len(tok) - 1):
                pair = tok[i:i + 2]
                if re.fullmatch(r"[\u4e00-\u9fff]{2}", pair):
                    words.append(pair)
    return words


def extract_tags_from_intro(intro):
    if not intro:
        return ""
    m = re.search(r"【([^】]{1,80})】", intro)
    if not m:
        return ""
    content = m.group(1)
    parts = re.split(r"[+、，,\s/｜|]+", content)
    parts = [p.strip() for p in parts if 1 < len(p.strip()) <= 8]
    return "、".join(parts[:6])


# =========================
# 快照解析
# =========================

def extract_books_from_json(path: Path):
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)

    date_str = path.stem.split("_")[-1]
    gender = "male" if "_male_" in path.stem else ("female" if "_female_" in path.stem else "unknown")
    rank = "unknown"
    for r in ["new", "read", "peak", "completed"]:
        if f"_{r}_" in path.stem:
            rank = r
            break

    records = []

    def normalize_book(book, d, g, r, cat, idx):
        intro = str(book.get("intro") or book.get("简介") or "").strip()
        raw_url = book.get("url") or book.get("link") or ""
        book_id = (
            book.get("bookId")
            or book.get("bookid")
            or book.get("book_id")
            or book.get("id")
            or ""
        )
        book_id = str(book_id).strip()
        if not book_id and raw_url:
            m = re.search(r"/page/(\d{8,25})", raw_url)
            if m:
                book_id = m.group(1)

        tags = book.get("tags") or book.get("tag") or ""
        if not tags:
            tags = extract_tags_from_intro(intro)

        return {
            "date": d,
            "gender": g,
            "rank_type": r,
            "category": cat,
            "rank": safe_int(book.get("rank"), idx + 1),
            "title": (book.get("title") or book.get("name") or "").strip(),
            "author": (book.get("author") or "").strip(),
            "score": book.get("score") or book.get("rating") or "N/A",
            "collect": book.get("collect") or book.get("favorites") or "N/A",
            "word_count_wan": parse_wan(book.get("wordNumber")),
            "reads_wan": parse_wan(
                book.get("reads") or book.get("read_count") or book.get("readCount")
            ),
            "publish_time": book.get("publish_time") or "",
            "tags": tags,
            "intro": intro,
            "url": raw_url,
            "book_id": book_id,
            "status": book.get("status") or "",
        }

    def walk(obj):
        if isinstance(obj, dict):
            if "name" in obj and "books" in obj and isinstance(obj["books"], list):
                cat = obj["name"]
                for idx, book in enumerate(obj["books"]):
                    if isinstance(book, dict):
                        records.append(normalize_book(book, date_str, gender, rank, cat, idx))
            else:
                for v in obj.values():
                    walk(v)
        elif isinstance(obj, list):
            for item in obj:
                walk(item)

    walk(data)
    records = [r for r in records if r["title"] and r["author"]]
    return records


def _snapshot_glob_pattern(date_str=None):
    gender_part = GENDER_FILTER if GENDER_FILTER else "*"
    if date_str:
        return f"fanqie_{gender_part}_*_ranks_{date_str}.json"
    return f"fanqie_{gender_part}_*_ranks_*.json"


def find_two_latest_dates(data_dir: Path):
    dates = set()
    if not data_dir.exists():
        return []
    for p in data_dir.glob(_snapshot_glob_pattern()):
        m = re.search(r"_ranks_(\d{8})\.json$", p.name)
        if m:
            dates.add(m.group(1))
    dates = sorted(dates)
    return dates[-2:] if len(dates) >= 2 else dates


def load_snapshots_for_date(data_dir: Path, date_str: str):
    all_records = []
    for p in sorted(data_dir.glob(_snapshot_glob_pattern(date_str))):
        try:
            all_records.extend(extract_books_from_json(p))
        except Exception as e:
            print(f"[WARN] 解析失败 {p.name}: {e}", file=sys.stderr)
    return pd.DataFrame(all_records)


# =========================
# 黑马匹配
# =========================

def build_blackhorse(df_today: pd.DataFrame, df_yesterday: pd.DataFrame):
    if df_today.empty:
        return pd.DataFrame()

    today = df_today.copy()
    yesterday = df_yesterday.copy() if not df_yesterday.empty else pd.DataFrame()

    today["rank_num"] = pd.to_numeric(today["rank"], errors="coerce")
    today = today.sort_values("rank_num", ascending=True)
    today = today.drop_duplicates(subset=["title", "author", "rank_type"], keep="first")

    y_map = {}
    if not yesterday.empty:
        yesterday["rank_num_y"] = pd.to_numeric(yesterday["rank"], errors="coerce")
        yesterday = yesterday.sort_values("rank_num_y", ascending=True)
        yesterday = yesterday.drop_duplicates(subset=["title", "author", "rank_type"], keep="first")
        y_map = yesterday.set_index(["title", "author", "rank_type"])[
            ["rank_num_y", "reads_wan"]
        ].to_dict("index")

    rows = []
    for _, row in today.iterrows():
        key = (row["title"], row["author"], row["rank_type"])
        y = y_map.get(key)

        today_rank = row["rank_num"] if pd.notna(row["rank_num"]) else None
        today_reads = row["reads_wan"] if pd.notna(row["reads_wan"]) else None

        rank_change = None
        reads_delta = None
        if y is not None:
            y_rank = y.get("rank_num_y")
            y_reads = y.get("reads_wan")
            if today_rank is not None and y_rank is not None and pd.notna(y_rank):
                rank_change = int(y_rank - today_rank)
            if today_reads is not None and y_reads is not None and pd.notna(y_reads):
                reads_delta = round(today_reads - y_reads, 2)

        word_wan = row["word_count_wan"]
        is_black = False
        if word_wan is not None and pd.notna(word_wan) and word_wan <= MAX_WORD_COUNT_WAN:
            cond_read = reads_delta is not None and reads_delta >= MIN_READ_DELTA_WAN
            cond_rank = rank_change is not None and rank_change >= MIN_RANK_JUMP
            is_black = cond_read or cond_rank

        rows.append({
            "榜单类型": row["rank_type"],
            "频道": "男频" if row["gender"] == "male" else ("女频" if row["gender"] == "female" else row["gender"]),
            "分类": row["category"],
            "当前排名": today_rank,
            "书名": row["title"],
            "作者": row["author"],
            "评分": row["score"],
            "收藏数": row["collect"],
            "字数(万)": word_wan,
            "当前在读(万)": today_reads,
            "上架时间": row["publish_time"],
            "标签": row["tags"],
            "简介": str(row["intro"])[:120] + ("..." if len(str(row["intro"])) > 120 else ""),
            "作品直达链接": row["url"],
            "排名变化": rank_change,
            "在读日增量(万)": reads_delta,
            "是否黑马": "是" if is_black else "",
            "bookid": row.get("book_id", ""),
        })

    result = pd.DataFrame(rows)
    result = result.sort_values(
        by=["是否黑马", "在读日增量(万)", "排名变化"],
        ascending=[False, False, False],
        na_position="last",
    )
    return result


# =========================
# 热词统计
# =========================

def high_frequency_words(df_today: pd.DataFrame, topn=30):
    if df_today is None or df_today.empty:
        return []
    texts = [str(r.get("tags", "") or "") + " " + str(r.get("intro", "") or "")
             for _, r in df_today.iterrows()]
    return Counter(_tokenize_texts(texts)).most_common(topn)


def high_value_words(result_df, topn=30):
    if result_df is None or result_df.empty:
        return pd.DataFrame(columns=["热词", "出现频次", "加权热度"])

    df = result_df.copy()
    df["_score"] = pd.to_numeric(df.get("评分"), errors="coerce")
    df["_reads"] = pd.to_numeric(df.get("当前在读(万)"), errors="coerce")
    df["_is_black"] = df.get("是否黑马", "").astype(str).eq("是")

    hot = df[
        (df["_score"] >= HOT_MIN_SCORE)
        | (df["_reads"] >= HOT_MIN_READS_WAN)
        | (df["_is_black"])
    ]
    if hot.empty:
        return pd.DataFrame(columns=["热词", "出现频次", "加权热度"])

    raw_counter = Counter()
    weighted_counter = Counter()
    for _, row in hot.iterrows():
        text = str(row.get("标签", "") or "") + " " + str(row.get("简介", "") or "")
        words = _tokenize_texts([text])
        if not words:
            continue
        weight = 1
        if row["_is_black"]:
            weight *= HOT_BLACKHORSE_WEIGHT
        if row["_score"] >= HOT_MIN_SCORE or row["_reads"] >= HOT_MIN_READS_WAN:
            weight *= HOT_HIGH_SCORE_WEIGHT
        for w in words:
            raw_counter[w] += 1
            weighted_counter[w] += weight

    return pd.DataFrame(
        [{"热词": w, "出现频次": raw_counter[w], "加权热度": weighted_counter[w]}
         for w, _ in weighted_counter.most_common(topn)]
    )


# =========================
# 导出 Excel / CSV / 工作台数据
# =========================

def export_excel(blackhorse_df, all_df, words, output_path: Path, hot_words=None):
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        bh = (blackhorse_df[blackhorse_df["是否黑马"] == "是"].copy()
              if blackhorse_df is not None and "是否黑马" in blackhorse_df.columns
              else pd.DataFrame())
        if bh.empty:
            bh = pd.DataFrame({"提示": ["今日暂无满足黑马条件的作品"]})
        bh.to_excel(writer, sheet_name="今日黑马飙升榜", index=False)

        (all_df if all_df is not None else pd.DataFrame()).to_excel(
            writer, sheet_name="全量榜单明细", index=False)

        wf = pd.DataFrame(words, columns=["热词", "频次"]) if words else pd.DataFrame(columns=["热词", "频次"])
        wf.to_excel(writer, sheet_name="高频热词统计", index=False)

        if hot_words is not None and not hot_words.empty:
            hot_words.to_excel(writer, sheet_name="高热评词汇", index=False)
        else:
            pd.DataFrame(columns=["热词", "出现频次", "加权热度"]).to_excel(
                writer, sheet_name="高热评词汇", index=False)

        try:
            from openpyxl.styles import PatternFill, Font
            red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            red_font = Font(color="9C0006", bold=True)
        except Exception:
            red_fill = red_font = None

        ws_bh = writer.sheets["今日黑马飙升榜"]
        if red_fill and "提示" not in bh.columns:
            for r in range(2, ws_bh.max_row + 1):
                for c in range(1, ws_bh.max_column + 1):
                    ws_bh.cell(row=r, column=c).fill = red_fill
                    ws_bh.cell(row=r, column=c).font = red_font

        ws_all = writer.sheets["全量榜单明细"]
        if red_fill and all_df is not None and "是否黑马" in all_df.columns:
            col_idx = list(all_df.columns).index("是否黑马") + 1
            for r in range(2, ws_all.max_row + 1):
                if ws_all.cell(row=r, column=col_idx).value == "是":
                    for c in range(1, ws_all.max_column + 1):
                        ws_all.cell(row=r, column=c).fill = red_fill
                        ws_all.cell(row=r, column=c).font = red_font

        for ws in writer.sheets.values():
            for col in ws.columns:
                max_len = max((len(str(c.value)) for c in col if c.value is not None), default=10)
                ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 50)


def _clean_num(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    try:
        n = float(v)
        if pd.isna(n):
            return None
        return round(n, 4)
    except (ValueError, TypeError):
        return None


def export_workbench_and_csv(result_df: pd.DataFrame, d_prev: str, d_today: str):
    """导出工作台直接可用的 workbench_data.js / json 以及 CSV 日报"""
    books = []
    csv_rows = []

    for _, r in result_df.iterrows():
        rank_raw = str(r.get("榜单类型", "")).strip().lower()
        if rank_raw in ("new", "新书榜"):
            rank_label, rank_code = "新书榜", "new"
        elif rank_raw in ("read", "阅读榜"):
            rank_label, rank_code = "阅读榜", "read"
        else:
            rank_label, rank_code = "巅峰榜", "peak"

        channel_cn = str(r.get("频道", "女频"))
        gender_code = "male" if "男" in channel_cn else "female"
        channel_key = f"{gender_code}_{rank_code}"

        rank_val = int(r["当前排名"]) if pd.notna(r.get("当前排名")) else None
        rank_change = int(r["排名变化"]) if pd.notna(r.get("排名变化")) else None
        score_val = _clean_num(r.get("评分"))
        collect_val = _clean_num(r.get("收藏数"))
        word_val = _clean_num(r.get("字数(万)"))
        reads_val = _clean_num(r.get("当前在读(万)"))
        delta_val = _clean_num(r.get("在读日增量(万)"))
        is_black = str(r.get("是否黑马", "")).strip() == "是"

        item = {
            "rankLabel": rank_label,
            "rankCode": rank_code,
            "gender": "男频" if gender_code == "male" else "女频",
            "channelKey": channel_key,
            "category": str(r.get("分类", "") or ""),
            "rank": rank_val,
            "rankJump": rank_change,
            "title": str(r.get("书名", "") or ""),
            "author": str(r.get("作者", "") or ""),
            "score": score_val,
            "collect": collect_val,
            "wordWan": word_val,
            "readsWan": reads_val,
            "readsDelta": delta_val,
            "publishTime": str(r.get("上架时间", "") or ""),
            "tags": str(r.get("标签", "") or ""),
            "intro": str(r.get("简介", "") or ""),
            "url": str(r.get("作品直达链接", "") or ""),
            "bookid": str(r.get("bookid", "") or ""),
            "isBlack": is_black,
        }
        books.append(item)

        csv_rows.append({
            "榜单类型": rank_label,
            "频道": item["gender"],
            "分类": item["category"],
            "当前排名": rank_val if rank_val is not None else "",
            "排名变化": rank_change if rank_change is not None else "",
            "书名": item["title"],
            "作者": item["author"],
            "评分": score_val if score_val is not None else "N/A",
            "收藏数": collect_val if collect_val is not None else "N/A",
            "字数(万)": f"{word_val:.2f}" if word_val is not None else "",
            "当前在读(万)": f"{reads_val:.2f}" if reads_val is not None else "",
            "在读日增量(万)": f"{delta_val:.2f}" if delta_val is not None else "",
            "上架时间": item["publishTime"],
            "标签": item["tags"],
            "是否黑马": "是" if is_black else "",
            "作品直达链接": item["url"],
            "简介": item["intro"],
        })

    payload = {
        "version": "v1.0.2",
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "today_date": d_today,
        "prev_date": d_prev,
        "books": books,
    }

    json_path = OUTPUT_DIR / "workbench_data.json"
    json_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    js_path = OUTPUT_DIR / "workbench_data.js"
    js_path.write_text(
        "window.__KARLI_FANQIE_DATA__ = " + json.dumps(payload, ensure_ascii=False, indent=2) + ";\n",
        encoding="utf-8",
    )

    csv_path = OUTPUT_DIR / f"fanqie_daily_report_{d_today}.csv"
    pd.DataFrame(csv_rows).to_csv(csv_path, index=False, encoding="utf-8-sig")

    print(f"[OK] 工作台数据: {js_path.resolve()}")
    print(f"[OK] CSV 日报:   {csv_path.resolve()}")


# =========================
# 主流程
# =========================

def main():
    if not DATA_DIR.exists():
        print(f"[ERROR] 数据目录不存在: {DATA_DIR.resolve()}")
        sys.exit(1)

    dates = find_two_latest_dates(DATA_DIR)
    if len(dates) == 0:
        print(f"[ERROR] data 目录没有任何快照，请先运行: "
              f"PYTHONPATH=src python -m fanqie_index.scraper --gender female")
        sys.exit(1)

    if len(dates) == 1:
        d_today = dates[0]
        d_prev = ""
        print(f"[WARN] 只有一天快照 {d_today}，本次跳过昨日对比（日增/排名变化为空），"
              f"明天再跑一次即有对比基线。")
        df_prev = pd.DataFrame()
        df_today = load_snapshots_for_date(DATA_DIR, d_today)
    else:
        d_prev, d_today = dates[-2], dates[-1]
        print(f"读取快照: 频道={GENDER_FILTER}, 昨日={d_prev}, 今日={d_today}")
        df_prev = load_snapshots_for_date(DATA_DIR, d_prev)
        df_today = load_snapshots_for_date(DATA_DIR, d_today)
    print(f"[INFO] 今日记录数={len(df_today)}, 昨日记录数={len(df_prev)}")

    if df_today.empty:
        print("[ERROR] 今日快照为空，无法生成日报。")
        sys.exit(1)

    result = build_blackhorse(df_today, df_prev)
    words = high_frequency_words(df_today, topn=30)
    hot_words = high_value_words(result, topn=30)

    out_path = OUTPUT_DIR / f"fanqie_daily_report_{d_today}.xlsx"
    export_excel(result, result, words, out_path, hot_words=hot_words)
    export_workbench_and_csv(result, d_prev, d_today)

    print(f"[OK] Excel 日报已生成: {out_path.resolve()}")
    print(f"今日黑马数量: {(result['是否黑马'] == '是').sum()}")
    print(f"高热评词汇数量: {len(hot_words)}")


if __name__ == "__main__":
    main()
