#!/usr/bin/env python3
"""
從 outputs/北九州10天9夜_四人版.xlsx 唯讀解析全部 7 張工作表，
執行脫敏與隱私守門檢查，並產出單一自包含靜態網頁 outputs/web/index.html。
"""

from __future__ import annotations

import datetime as dt
import json
import os
import re
import shutil
import sys
import tempfile
import urllib.parse
from pathlib import Path
from typing import Any

import openpyxl

ROOT_DIR = Path(__file__).resolve().parent.parent
EXCEL_PATH = ROOT_DIR / "outputs" / "北九州10天9夜_四人版.xlsx"
CHECKLIST_MD_PATH = ROOT_DIR / "outputs" / "行前與行李清單.md"
PLACES_PATH = ROOT_DIR / "work" / "places.json"
TEMPLATE_PATH = ROOT_DIR / "work" / "web_template.html"
OUT_DIR = ROOT_DIR / "outputs" / "web"
OUT_HTML = OUT_DIR / "index.html"
OUT_NOJEKYLL = OUT_DIR / ".nojekyll"

FORBIDDEN_TERMS = [
    "企鵝",
    "小狗",
    "換匯",
    "87,092",
    "87092",
    "81,864",
    "81864",
    "410,000",
    "410000",
    "19,967",
    "5,228",
    "5228",
    "現金準備",
    "190,412",
    "88,664",
]

PRIVACY_DROP_NOTE_KEYWORDS = ["換匯", "已換現金", "現金準備", "未分類現金", "87,092"]


def s(val: Any) -> str:
    if val is None:
        return ""
    return str(val).strip()


def num(val: Any) -> float | None:
    if val is None or val == "":
        return None
    if isinstance(val, (int, float)):
        return float(val)
    cleaned = str(val).replace(",", "").replace("¥", "").replace("NT$", "").strip()
    try:
        return float(cleaned)
    except ValueError:
        return None


def sanitize_text(text: str) -> str:
    if not text:
        return ""
    # 移除「付款人：xxx」及其前導分隔符號
    out = re.sub(r"[｜|]?\s*付款人[：:][^｜|\n；;，,]+", "", text)
    # 清理重複或首尾孤立的分隔符號
    out = re.sub(r"[｜|]\s*[｜|]+", "｜", out)
    out = re.sub(r"^\s*[｜|]\s*|\s*[｜|]\s*$", "", out)
    return out.strip()


def sanitize_overview_note(text: str) -> str:
    if not text:
        return ""
    parts = [p.strip() for p in re.split(r"[；;]", text) if p.strip()]
    kept = [p for p in parts if not any(k in p for k in PRIVACY_DROP_NOTE_KEYWORDS)]
    if not kept:
        return ""
    joined = "；".join(kept)
    if not joined.endswith("。"):
        joined += "。"
    return sanitize_text(joined)


def maps_search_url(query: str) -> str:
    return "https://www.google.com/maps/search/?api=1&query=" + urllib.parse.quote_plus(query)


def maps_dir_url(origin: str, dest: str, mode: str = "driving") -> str:
    return (
        "https://www.google.com/maps/dir/?api=1"
        f"&origin={urllib.parse.quote_plus(origin)}"
        f"&destination={urllib.parse.quote_plus(dest)}"
        f"&travelmode={urllib.parse.quote_plus(mode)}"
    )


class PlaceMatcher:
    def __init__(self, places_cfg: dict[str, Any]) -> None:
        self.list_url: str = places_cfg["list_url"]
        self.dazaifu_desserts = [
            {
                "label": d["label"],
                "url": maps_search_url(d["query"]),
                "category": d.get("category", "food"),
            }
            for d in places_cfg.get("dazaifu_desserts", [])
        ]
        self.places = places_cfg.get("places", [])
        self.alias_index: list[tuple[str, dict[str, Any]]] = []
        for p in self.places:
            for alias in p.get("aliases", []):
                if alias:
                    self.alias_index.append((alias, p))
        # 長詞優先，避免短別名誤覆蓋精準分店名
        self.alias_index.sort(key=lambda x: len(x[0]), reverse=True)
        self.matched_count = 0

    def find_all(self, text: str) -> list[dict[str, Any]]:
        if not text:
            return []
        hits: list[tuple[int, dict[str, Any]]] = []
        seen_ids: set[str] = set()
        used_spans: list[tuple[int, int]] = []
        for alias, place in self.alias_index:
            if place["id"] in seen_ids:
                continue
            idx = text.find(alias)
            if idx == -1:
                continue
            span = (idx, idx + len(alias))
            if any(not (span[1] <= u[0] or span[0] >= u[1]) for u in used_spans):
                continue
            seen_ids.add(place["id"])
            used_spans.append(span)
            hits.append((idx, place))
        hits.sort(key=lambda x: x[0])
        self.matched_count += len(hits)
        return [
            {
                "id": p["id"],
                "label": p["label"],
                "query": p["query"],
                "url": maps_search_url(p["query"]),
                "category": p.get("category", "spot"),
            }
            for _, p in hits
        ]

    def find_first_url(self, text: str) -> str | None:
        hits = self.find_all(text)
        return hits[0]["url"] if hits else None


def read_sheet_rows(wb: openpyxl.Workbook, name: str) -> list[list[Any]]:
    if name not in wb.sheetnames:
        raise ValueError(f"找不到工作表：{name}")
    ws = wb[name]
    rows: list[list[Any]] = []
    for row in ws.iter_rows(values_only=True):
        rows.append(list(row))
    return rows


def find_row(rows: list[list[Any]], predicate) -> int:
    for idx, r in enumerate(rows):
        if predicate(r):
            return idx
    return -1


def parse_date_key(raw: Any) -> tuple[str, str]:
    """回傳 (date_key e.g. '1/4', date_label e.g. '1/4（一）' 或 '1/4')"""
    if isinstance(raw, (dt.datetime, dt.date)):
        key = f"{raw.month}/{raw.day}"
        return key, key
    txt = s(raw)
    m = re.search(r"(\d{1,2})/(\d{1,2})", txt)
    if m:
        key = f"{int(m.group(1))}/{int(m.group(2))}"
        return key, txt
    return "", txt


def split_timeline_cell(text: str, matcher: PlaceMatcher) -> list[dict[str, Any]]:
    if not text:
        return []
    raw_blocks: list[dict[str, Any]] = []
    move_re = re.compile(r"↓【[^】]+】")

    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue
        if "↓【" in line:
            pos = 0
            for m in move_re.finditer(line):
                before = line[pos : m.start()].strip()
                if before:
                    raw_blocks.append({"type": "event", "raw": before})
                raw_blocks.append({"type": "move", "raw": m.group(0)})
                pos = m.end()
            after = line[pos:].strip()
            if after:
                raw_blocks.append({"type": "event", "raw": after})
        else:
            raw_blocks.append({"type": "event", "raw": line})

    # 合併相鄰的純文字事件行成一個事件卡，讓時間軸更精簡可讀
    blocks: list[dict[str, Any]] = []
    time_re = re.compile(r"^((?:約)?\d{1,2}:\d{2}(?:[–\-~]\d{1,2}:\d{2})?(?:前後|左右|前)?)\s*(.*)$")

    for rb in raw_blocks:
        if rb["type"] == "move":
            blocks.append({"type": "move", "text": rb["raw"], "direction": None})
            continue
        line = rb["raw"]
        tm = time_re.match(line)
        if tm and tm.group(2):
            time_str, body = tm.group(1), tm.group(2)
            places = matcher.find_all(body)
            blocks.append({"type": "event", "time": time_str, "text": body, "places": places})
        else:
            places = matcher.find_all(line)
            # 若前一個是無時間的 event 且兩者都沒明確新時間，且目前這行是補充說明則附加
            if blocks and blocks[-1]["type"] == "event" and not places and not re.match(r"^(第4人|3人|1人|（機動）|備案)", line):
                blocks[-1]["text"] += "\n" + line
            else:
                blocks.append({"type": "event", "time": "", "text": line, "places": places})

    # 為自駕／步行移動段配對前後地點產生路線導航
    for i, b in enumerate(blocks):
        if b["type"] != "move":
            continue
        txt = b["text"]
        mode = None
        label_prefix = ""
        if "自駕" in txt:
            mode = "driving"
            label_prefix = "自駕導航"
        elif "步行" in txt:
            mode = "walking"
            label_prefix = "步行導航"
        if not mode:
            continue

        prev_place = None
        for j in range(i - 1, -1, -1):
            if blocks[j]["type"] == "event" and blocks[j].get("places"):
                prev_place = blocks[j]["places"][-1]
                break
        next_place = None
        for j in range(i + 1, len(blocks)):
            if blocks[j]["type"] == "event" and blocks[j].get("places"):
                next_place = blocks[j]["places"][0]
                break
        if prev_place and next_place and prev_place["id"] != next_place["id"]:
            b["direction"] = {
                "label": f"{label_prefix}：{prev_place['label']} → {next_place['label']}",
                "url": maps_dir_url(prev_place["query"], next_place["query"], mode),
                "mode": mode,
            }

    return blocks


def parse_budget_and_overview(
    overview_rows: list[list[Any]],
    budget_rows: list[list[Any]],
    expense_rows: list[list[Any]],
    matcher: PlaceMatcher,
) -> tuple[dict[str, Any], dict[str, dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]], int]:
    redacted_count = 0

    # 1) 總覽確定支出：設定與 KPI
    settings: list[dict[str, Any]] = []
    jpy_rate = 0.21
    set_idx = find_row(overview_rows, lambda r: s(r[0]) == "行程設定")
    if set_idx == -1:
        raise ValueError("總覽確定支出：找不到「行程設定」錨點")
    for r in overview_rows[set_idx + 1 : set_idx + 12]:
        k = s(r[0])
        if not k or k == "日期":
            break
        v = r[1]
        settings.append({"label": k, "value": v})
        if "匯率" in k and num(v):
            jpy_rate = float(num(v))

    kpi_map: dict[str, tuple[float | None, str]] = {}
    for r in overview_rows[set_idx + 1 : set_idx + 20]:
        if len(r) < 5:
            continue
        k = s(r[3])
        if not k:
            continue
        if any(bad in k for bad in ["現金準備", "已記現金支出", "未分類現金餘額"]):
            redacted_count += 1
            continue
        kpi_map[k] = (num(r[4]), sanitize_text(s(r[5]) if len(r) > 5 else ""))

    for required_kpi in ["已付合計", "確定支出合計", "每人平均"]:
        if required_kpi not in kpi_map or kpi_map[required_kpi][0] is None:
            raise ValueError(f"總覽確定支出公式快取遺失：{required_kpi}")

    # 每日確定支出
    daily_idx = find_row(overview_rows, lambda r: s(r[0]) == "日期" and len(r) >= 6)
    if daily_idx == -1:
        raise ValueError("總覽確定支出：找不到每日確定支出表")
    daily_confirmed: list[dict[str, Any]] = []
    for r in overview_rows[daily_idx + 1 :]:
        c0 = s(r[0])
        if not c0:
            break
        if c0 == "合計":
            daily_confirmed.append(
                {
                    "date_key": "total",
                    "date_label": "合計",
                    "lodging": "",
                    "hotel_twd": round(num(r[2]) or 0),
                    "local_twd": round(num(r[3]) or 0),
                    "pass_twd": round(num(r[4]) or 0),
                    "total_twd": round(num(r[5]) or 0),
                    "is_total": True,
                }
            )
            break
        dkey, _ = parse_date_key(r[0])
        daily_confirmed.append(
            {
                "date_key": dkey,
                "date_label": dkey,
                "lodging": s(r[1]),
                "hotel_twd": round(num(r[2]) or 0),
                "local_twd": round(num(r[3]) or 0),
                "pass_twd": round(num(r[4]) or 0),
                "total_twd": round(num(r[5]) or 0),
                "is_total": False,
            }
        )

    # 注意事項（過濾換匯與現金準備句）
    note_idx = find_row(overview_rows, lambda r: s(r[0]) == "注意事項")
    overview_notes: list[str] = []
    if note_idx != -1:
        for r in overview_rows[note_idx + 1 :]:
            raw_n = s(r[0])
            if not raw_n:
                continue
            cleaned = sanitize_overview_note(raw_n)
            if cleaned != raw_n:
                redacted_count += 1
            if cleaned:
                overview_notes.append(cleaned)

    # 2) 預算總覽：住宿表 & 完整預算
    hotel_idx = find_row(budget_rows, lambda r: s(r[0]) == "入住" and len(r) >= 10)
    if hotel_idx == -1:
        raise ValueError("預算總覽：找不到住宿表錨點")
    hotels: list[dict[str, Any]] = []
    hotel_totals: dict[str, Any] = {}
    city_to_hotel: dict[str, dict[str, Any]] = {}

    for r in budget_rows[hotel_idx + 1 :]:
        if s(r[3]) == "合計":
            hotel_totals = {
                "nights": int(num(r[4]) or 0),
                "budget_subtotal": round(num(r[6]) or 0),
                "actual_twd": round(num(r[7]) or 0),
                "diff_twd": round(num(r[8]) or 0),
            }
            if not hotel_totals["actual_twd"]:
                raise ValueError("預算總覽：住宿合計公式快取遺失")
            break
        if not s(r[2]):
            continue
        cin, _ = parse_date_key(r[0])
        cout, _ = parse_date_key(r[1])
        name = s(r[9])
        h_obj = {
            "checkin": cin,
            "checkout": cout,
            "city": s(r[2]),
            "area": s(r[3]),
            "nights": int(num(r[4]) or 0),
            "budget_night": round(num(r[5]) or 0),
            "budget_subtotal": round(num(r[6]) or 0),
            "actual_twd": round(num(r[7]) or 0),
            "diff_twd": round(num(r[8]) or 0),
            "name": name,
            "status": s(r[10]),
            "note": sanitize_text(s(r[11]) if len(r) > 11 else ""),
            "map_url": matcher.find_first_url(name),
        }
        hotels.append(h_obj)
        city_to_hotel[h_obj["city"]] = {
            "name": h_obj["name"],
            "room_note": h_obj["note"],
            "status": h_obj["status"],
            "checkin": cin,
            "checkout": cout,
            "nights": h_obj["nights"],
            "map_url": h_obj["map_url"],
        }

    fb_idx = find_row(budget_rows, lambda r: s(r[0]) == "項目" and len(r) >= 4 and "金額" in s(r[2]))
    if fb_idx == -1:
        raise ValueError("預算總覽：找不到完整預算表錨點")
    full_budget: list[dict[str, Any]] = []
    total_budget_twd = None
    per_person_budget_twd = None
    for r in budget_rows[fb_idx + 1 :]:
        item = s(r[0])
        if not item:
            continue
        twd_val = num(r[2])
        is_hl = item in ("總預算", "每人平均")
        if item == "總預算":
            total_budget_twd = twd_val
        elif item == "每人平均":
            per_person_budget_twd = twd_val
        full_budget.append(
            {
                "item": item,
                "twd": round(twd_val or 0),
                "basis": sanitize_text(s(r[3])),
                "is_highlight": is_hl,
            }
        )
    if total_budget_twd is None or per_person_budget_twd is None:
        raise ValueError("預算總覽：總預算或每人平均公式快取遺失")

    # 3) 支出表：脫敏解析 + 萃取航班與租車卡
    section_titles = {
        "機票": "機票",
        "住宿": "住宿",
        "交通／租車": "交通／租車",
        "門票／活動": "門票／活動",
        "其他支出／現金換匯": "其他支出",
    }
    expenses: list[dict[str, Any]] = []
    flights: list[dict[str, Any]] = []
    rentals: list[dict[str, Any]] = []
    hkd_rate = 4.10

    for r in expense_rows[:10]:
        if "HKD" in s(r[0]) and num(r[1]):
            hkd_rate = float(num(r[1]))

    i = 0
    while i < len(expense_rows):
        c0 = s(expense_rows[i][0])
        if c0 in section_titles:
            pub_sec = section_titles[c0]
            sec_items: list[dict[str, Any]] = []
            sec_subtotal = 0.0
            i += 1
            while i < len(expense_rows):
                row = expense_rows[i]
                rc0 = s(row[0])
                if rc0 in section_titles or rc0 == "已付摘要":
                    break
                if rc0 == "項目／詳細資料" or "小計" in rc0 or not rc0:
                    i += 1
                    continue
                if "換匯" in rc0:
                    redacted_count += 1
                    i += 1
                    continue
                raw_note = s(row[6]) if len(row) > 6 else ""
                clean_note = sanitize_text(raw_note)
                if clean_note != raw_note:
                    redacted_count += 1
                twd_val = num(row[4])
                orig_val = num(row[3])
                status_val = s(row[5]) if len(row) > 5 else ""
                if twd_val is None and orig_val is None and not status_val:
                    i += 1
                    continue
                if status_val == "已付" and twd_val:
                    sec_subtotal += twd_val
                sec_items.append(
                    {
                        "item": sanitize_text(rc0),
                        "currency": s(row[2]),
                        "orig_amount": orig_val,
                        "twd": round(twd_val, 2) if twd_val is not None else 0,
                        "status": status_val or "未定",
                        "note": clean_note,
                    }
                )
                if pub_sec == "機票":
                    lines = [ln.strip() for ln in rc0.splitlines() if ln.strip()]
                    flights.append(
                        {
                            "airline": lines[0] if lines else rc0,
                            "details": "\n".join(lines[1:]) if len(lines) > 1 else rc0,
                            "status": status_val,
                        }
                    )
                elif pub_sec == "交通／租車" and ("Rent-A-Car" in rc0 or "租車" in rc0):
                    lines = [ln.strip() for ln in rc0.splitlines() if ln.strip()]
                    rentals.append(
                        {
                            "name": lines[0] if lines else rc0,
                            "details": "\n".join(lines[1:]) if len(lines) > 1 else rc0,
                            "note": clean_note,
                            "status": status_val,
                            "map_url": matcher.find_first_url(rc0),
                        }
                    )
                i += 1
            expenses.append(
                {
                    "section": pub_sec,
                    "subtotal_twd": round(sec_subtotal, 2),
                    "items": sec_items,
                }
            )
            continue
        i += 1

    budget_data = {
        "jpy_rate": jpy_rate,
        "hkd_rate": hkd_rate,
        "settings": settings,
        "kpis": {
            "total_budget_twd": round(total_budget_twd),
            "per_person_budget_twd": round(per_person_budget_twd),
            "confirmed_total_twd": round(kpi_map["確定支出合計"][0], 2),
            "confirmed_per_person_twd": round(kpi_map["每人平均"][0], 2),
            "paid_twd": round(kpi_map["已付合計"][0], 2),
            "unpaid_confirmed_twd": round(kpi_map.get("待付（已確定）", (0.0, ""))[0] or 0.0, 2),
            "unpaid_detail": kpi_map.get("待付明細", (0.0, ""))[1],
        },
        "hotels": hotels,
        "hotel_totals": hotel_totals,
        "full_budget": full_budget,
        "daily_confirmed": daily_confirmed,
        "notes": overview_notes,
        "expenses": expenses,
    }
    return budget_data, city_to_hotel, flights, rentals, redacted_count


def parse_itinerary(
    rows: list[list[Any]],
    city_to_hotel: dict[str, dict[str, Any]],
    matcher: PlaceMatcher,
) -> list[dict[str, Any]]:
    hd_idx = find_row(rows, lambda r: s(r[0]) == "項目" and len(r) >= 11)
    if hd_idx == -1:
        raise ValueError("詳細行程：找不到「項目」表頭列")
    headers = rows[hd_idx]

    row_by_label: dict[str, list[Any]] = {}
    for r in rows[hd_idx + 1 :]:
        lbl = s(r[0])
        if lbl:
            row_by_label[lbl] = r

    days: list[dict[str, Any]] = []
    for col in range(1, len(headers)):
        d_raw = s(headers[col])
        if not d_raw:
            continue
        dkey, dlabel = parse_date_key(d_raw)
        if not dkey:
            continue
        m_wd = re.search(r"（([一二三四五六日])）", dlabel)
        weekday = m_wd.group(1) if m_wd else ""
        m_md = dkey.split("/")
        iso_date = f"2027-{int(m_md[0]):02d}-{int(m_md[1]):02d}"

        def cell(lbl: str) -> str:
            rr = row_by_label.get(lbl, [])
            return sanitize_text(s(rr[col]) if col < len(rr) else "")

        lodging_short = cell("住宿")
        hotel_info = city_to_hotel.get(lodging_short)

        def meal_obj(lbl: str) -> dict[str, Any]:
            txt = cell(lbl)
            return {"text": txt, "places": matcher.find_all(txt)}

        notes_raw = cell("預約／注意")
        notes_list = [ln.strip() for ln in notes_raw.splitlines() if ln.strip()]

        days.append(
            {
                "date_key": dkey,
                "date_label": dlabel,
                "iso_date": iso_date,
                "weekday": weekday,
                "city": cell("城市"),
                "lodging_short": lodging_short,
                "hotel": hotel_info,
                "meals": {
                    "breakfast": meal_obj("早餐"),
                    "lunch": meal_obj("午餐"),
                    "dinner": meal_obj("晚餐"),
                },
                "sections": {
                    "morning": split_timeline_cell(cell("上午"), matcher),
                    "afternoon": split_timeline_cell(cell("下午"), matcher),
                    "evening": split_timeline_cell(cell("晚上"), matcher),
                },
                "luggage": cell("行李"),
                "notes": notes_list,
            }
        )

    if len(days) != 10:
        raise ValueError(f"詳細行程預期 10 天，實際解析到 {len(days)} 天")
    return days


def parse_sakurajima_backup(rows: list[list[Any]], matcher: PlaceMatcher) -> dict[str, Any]:
    title = s(rows[0][0]) if rows else "1月6日櫻島備案"
    subtitle = s(rows[1][0]) if len(rows) > 1 else ""

    def section_rows(prefix: str) -> list[list[Any]]:
        start = find_row(rows, lambda r: s(r[0]).startswith(prefix))
        if start == -1:
            return []
        out: list[list[Any]] = []
        for r in rows[start + 1 :]:
            c0 = s(r[0])
            if re.match(r"^[A-H]｜", c0):
                break
            if any(s(x) for x in r):
                out.append(r)
        return out

    # A 決策樹
    a_rows = section_rows("A｜")
    decisions = [
        {"scenario": s(r[0]), "criteria": s(r[1]), "action": s(r[2])}
        for r in a_rows[1:]
        if s(r[0])
    ]

    # B 時間表
    b_rows = section_rows("B｜")
    timeline: list[dict[str, Any]] = []
    for r in b_rows[1:]:
        act = s(r[1])
        if not act:
            continue
        places = matcher.find_all(act + " " + s(r[3]))
        timeline.append(
            {
                "time": s(r[0]),
                "activity": act,
                "transport_cost": s(r[2]),
                "note": s(r[3]),
                "places": places,
                "direction": None,
            }
        )
    # 為相鄰自駕景點加入自駕導航
    for idx in range(1, len(timeline)):
        prev_p = timeline[idx - 1]["places"][-1] if timeline[idx - 1]["places"] else None
        curr_p = timeline[idx]["places"][0] if timeline[idx]["places"] else None
        if prev_p and curr_p and prev_p["id"] != curr_p["id"]:
            timeline[idx]["direction"] = {
                "label": f"自駕導航：{prev_p['label']} → {curr_p['label']}",
                "url": maps_dir_url(prev_p["query"], curr_p["query"], "driving"),
                "mode": "driving",
            }

    # C 渡輪
    c_rows = section_rows("C｜")
    ferry = [{"item": s(r[0]), "detail": s(r[1])} for r in c_rows[1:] if s(r[0])]

    # D 費用
    d_rows = section_rows("D｜")
    costs = [
        {
            "item": s(r[0]),
            "jpy": round(num(r[1]) or 0),
            "note": s(r[2]),
            "is_total": "合計" in s(r[0]),
        }
        for r in d_rows[1:]
        if s(r[0])
    ]

    # E 景點
    e_rows = section_rows("E｜")
    spots = [
        {
            "name": s(r[0]),
            "highlight": s(r[1]),
            "open_fee": s(r[2]),
            "map_url": matcher.find_first_url(s(r[0])),
        }
        for r in e_rows[1:]
        if s(r[0])
    ]

    # F 黑豚豬排
    f_rows = section_rows("F｜")
    tonkatsu = [
        {
            "name": s(r[0]),
            "rating": f"{num(r[1]):.2f}" if num(r[1]) is not None else s(r[1]),
            "reviews": int(num(r[2]) or 0),
            "note": s(r[3]),
            "excluded": "排除" in s(r[0]),
            "map_url": matcher.find_first_url(s(r[0])),
        }
        for r in f_rows[1:]
        if s(r[0])
    ]

    # G 未確認清單
    g_rows = section_rows("G｜")
    checklist = [
        {
            "id": f"bk-chk-{idx}",
            "item": s(r[0]),
            "detail": s(r[1]),
            "timing": s(r[2]),
        }
        for idx, r in enumerate(g_rows[1:], 1)
        if s(r[0])
    ]

    # H 安全提醒
    h_rows = section_rows("H｜")
    safety = [s(r[0]).lstrip("・• ") for r in h_rows if s(r[0])]

    return {
        "title": title,
        "subtitle": subtitle,
        "decisions": decisions,
        "timeline": timeline,
        "ferry": ferry,
        "costs": costs,
        "spots": spots,
        "tonkatsu": tonkatsu,
        "checklist": checklist,
        "safety": safety,
    }


def parse_transport(
    rows: list[list[Any]],
    flights: list[dict[str, Any]],
    rentals: list[dict[str, Any]],
) -> dict[str, Any]:
    sum_idx = find_row(rows, lambda r: s(r[0]) == "方案摘要")
    if sum_idx == -1:
        raise ValueError("交通與寄物：找不到「方案摘要」")
    summary: list[dict[str, Any]] = []
    booking: list[dict[str, Any]] = []
    totals: dict[str, int] = {}

    for r in rows[sum_idx + 1 : sum_idx + 10]:
        k = s(r[0])
        if k:
            v = r[1]
            summary.append({"label": k, "value": v})
            if "全程單買" in k and num(v) is not None:
                totals["single_jpy"] = round(num(v))
            elif "採用方案（JPY）" in k and num(v) is not None:
                totals["adopted_jpy"] = round(num(v))
            elif "節省" in k and num(v) is not None:
                totals["saved_jpy"] = round(num(v))
            elif "採用方案（TWD）" in k and num(v) is not None:
                totals["adopted_twd"] = round(num(v))
        if len(r) >= 5 and s(r[3]):
            booking.append({"label": s(r[3]), "value": s(r[4])})

    if not totals.get("adopted_jpy") or not totals.get("single_jpy"):
        raise ValueError("交通與寄物：總計公式快取遺失")

    # JR車票與劃位總表
    jr_idx = find_row(rows, lambda r: s(r[0]) == "日期／路段")
    jr_tickets: list[dict[str, Any]] = []
    if jr_idx != -1:
        for r in rows[jr_idx + 1 :]:
            c0 = s(r[0])
            if not c0 or c0.startswith("JR PASS"):
                break
            dkey, _ = parse_date_key(c0)
            jr_tickets.append(
                {
                    "date_key": dkey,
                    "date_route": c0,
                    "train": s(r[1]),
                    "pass_pay": s(r[2]),
                    "seat": s(r[3]),
                    "timing": s(r[4]),
                    "quota": int(num(r[5]) or 0),
                    "luggage": s(r[6]),
                    "status": s(r[7]),
                    "source": s(r[8]) if len(r) > 8 else "",
                }
            )

    def parse_cost_row(r: list[Any]) -> dict[str, Any]:
        return {
            "item": s(r[0]).replace("\n", "｜"),
            "unit": round(num(r[1]) or 0),
            "qty": round(num(r[2]) or 0),
            "times": round(num(r[3]) or 0),
            "coverage": s(r[4]),
            "pay": s(r[4]),
            "single_jpy": round(num(r[5]) or 0),
            "adopted_jpy": round(num(r[6]) or 0),
            "note": sanitize_text(s(r[7])),
        }

    # JR PASS 涵蓋 & 附加費
    cov_idx = find_row(rows, lambda r: s(r[0]) == "日期／JR路線／項目")
    jr_pass_covered: list[dict[str, Any]] = []
    jr_pass_addons: list[dict[str, Any]] = []
    if cov_idx != -1:
        in_addon = False
        for r in rows[cov_idx + 1 :]:
            c0 = s(r[0])
            if c0 == "JR PASS 以外交通":
                break
            if c0 == "指定席預約與通票":
                in_addon = True
                continue
            if not c0:
                continue
            (jr_pass_addons if in_addon else jr_pass_covered).append(parse_cost_row(r))

    # JR PASS 以外交通（依日期分組）
    oth_idx = find_row(rows, lambda r: s(r[0]) == "JR PASS 以外交通")
    other_by_day: list[dict[str, Any]] = []
    if oth_idx != -1:
        curr_grp: dict[str, Any] | None = None
        for r in rows[oth_idx + 2 :]:
            c0 = s(r[0])
            if c0 == "行李寄放" or c0 == "全程合計":
                break
            if not c0:
                continue
            # 日期群組列（B..G皆空）
            if re.match(r"^\d{1,2}/\d{1,2}（[一二三四五六日]）$", c0):
                dkey, dlabel = parse_date_key(c0)
                curr_grp = {"date_key": dkey, "date_label": dlabel, "items": []}
                other_by_day.append(curr_grp)
            elif curr_grp is not None:
                curr_grp["items"].append(parse_cost_row(r))

    # 行李寄放
    lug_idx = find_row(rows, lambda r: s(r[0]) == "行李寄放")
    luggage_storage: list[dict[str, Any]] = []
    if lug_idx != -1:
        for r in rows[lug_idx + 2 :]:
            c0 = s(r[0])
            if not c0 or c0 == "全程合計":
                break
            luggage_storage.append(parse_cost_row(r))

    return {
        "summary": summary,
        "booking": booking,
        "flights": flights,
        "rentals": rentals,
        "jr_tickets": jr_tickets,
        "jr_pass_covered": jr_pass_covered,
        "jr_pass_addons": jr_pass_addons,
        "other_by_day": other_by_day,
        "luggage_storage": luggage_storage,
        "totals": totals,
    }


def extract_warnings(note: str) -> list[str]:
    warns: list[str] = []
    if "禁帶回台灣" in note or "禽肉" in note:
        warns.append("禽肉禁帶回台")
    if "計入6kg" in note:
        warns.append("計入6kg")
    if "託運" in note:
        warns.append("須託運")
    if "保冷" in note or "冷藏" in note or "冷凍" in note:
        warns.append("需保冷／冷藏")
    return warns


def parse_shopping(rows: list[list[Any]], matcher: PlaceMatcher) -> tuple[dict[str, Any], list[str]]:
    subtitle = s(rows[1][0]) if len(rows) > 1 else ""
    total_jpy = None
    total_twd = None
    for r in rows[:8]:
        if "日圓合計" in s(r[0]):
            total_jpy = num(r[2])
        elif "台幣估算" in s(r[0]):
            total_twd = num(r[2])
    if total_jpy is None or total_twd is None:
        raise ValueError("伴手禮與採買：合計公式快取遺失")

    hd_idx = find_row(rows, lambda r: s(r[0]) == "店家／品項")
    if hd_idx == -1:
        raise ValueError("伴手禮與採買：找不到「店家／品項」表頭")

    groups: list[dict[str, Any]] = []
    unmatched_shops: list[str] = []
    curr_group: dict[str, Any] | None = None
    item_seq = 0

    for r in rows[hd_idx + 1 :]:
        c0 = s(r[0])
        c1 = s(r[1]) if len(r) > 1 else ""
        c2 = num(r[2]) if len(r) > 2 else None
        c3 = sanitize_text(s(r[3]) if len(r) > 3 else "")
        if not c0:
            continue
        # 群組標題列（如 1/4（一）別府 或 超市採買...）
        if not c1 and c2 is None and not c3:
            is_super = "超市採買" in c0
            dkey, _ = parse_date_key(c0)
            curr_group = {
                "group_id": "supermarket" if is_super else (dkey or c0),
                "date_key": "supermarket" if is_super else dkey,
                "label": c0,
                "items": [],
            }
            groups.append(curr_group)
            continue

        if curr_group is None:
            continue
        item_seq += 1
        is_super = curr_group["date_key"] == "supermarket"
        map_url = None if is_super else matcher.find_first_url(c0 + " " + c3)
        if not is_super and not map_url:
            unmatched_shops.append(c0)
        curr_group["items"].append(
            {
                "id": f"shop-{item_seq}",
                "name": c0,
                "carry_type": c1,
                "is_carry": "帶回" in c1,
                "is_eat_now": "現吃" in c1,
                "is_supermarket": is_super,
                "jpy": round(c2) if c2 is not None else None,
                "note": c3,
                "warnings": extract_warnings(c3),
                "map_url": map_url,
            }
        )

    return (
        {
            "subtitle": subtitle,
            "total_jpy": round(total_jpy),
            "total_twd": round(total_twd),
            "groups": groups,
        },
        unmatched_shops,
    )


def parse_checklist_md(md_path: Path) -> dict[str, Any]:
    if not md_path.exists():
        return {"subtitle": "", "sections": [], "notes": []}
    subtitle = ""
    sections: list[dict[str, Any]] = []
    notes: list[str] = []
    curr_sec: dict[str, Any] | None = None
    curr_grp: dict[str, Any] | None = None
    seq = 0
    for raw in md_path.read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        if not line or line == "---" or line.startswith("# "):
            continue
        if line.startswith("> ") and not subtitle:
            subtitle = line[2:].strip()
            continue
        if line.startswith("## "):
            title = line[3:].strip()
            if "提醒" in title:
                curr_sec = None
                curr_grp = None
                continue
            curr_sec = {"title": title, "groups": []}
            sections.append(curr_sec)
            curr_grp = None
            continue
        if line.startswith("### ") and curr_sec is not None:
            curr_grp = {"title": line[4:].strip(), "items": []}
            curr_sec["groups"].append(curr_grp)
            continue
        m_chk = re.match(r"^-\s+\[([ xX])\]\s+(.*)$", line)
        if m_chk and curr_sec is not None:
            if curr_grp is None:
                curr_grp = {"title": "", "items": []}
                curr_sec["groups"].append(curr_grp)
            seq += 1
            curr_grp["items"].append({"id": f"prechk-{seq}", "text": m_chk.group(2).strip()})
            continue
        if line.startswith("- ") and curr_sec is None:
            notes.append(line[2:].strip())
    return {"subtitle": subtitle, "sections": sections, "notes": notes}


def privacy_gate(html: str) -> None:
    hits: list[tuple[str, str]] = []
    for term in FORBIDDEN_TERMS:
        idx = html.find(term)
        if idx != -1:
            snippet = html[max(0, idx - 30) : min(len(html), idx + 40)].replace("\n", " ")
            hits.append((term, snippet))
    if hits:
        details = "\n".join(f"  - 命中「{t}」：{snip}" for t, snip in hits)
        raise RuntimeError(f"隱私守門檢查失敗！偵測到敏感字詞：\n{details}")


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    if not EXCEL_PATH.exists():
        print(f"[錯誤] 找不到 Excel：{EXCEL_PATH}", file=sys.stderr)
        return 1
    if not PLACES_PATH.exists() or not TEMPLATE_PATH.exists():
        print("[錯誤] 找不到 work/places.json 或 work/web_template.html", file=sys.stderr)
        return 1

    places_cfg = json.loads(PLACES_PATH.read_text(encoding="utf-8"))
    matcher = PlaceMatcher(places_cfg)

    # 先複製至系統暫存目錄，避免 Windows 開著 Excel 時鎖檔
    tmp_dir = Path(tempfile.mkdtemp(prefix="nkyushu_build_"))
    tmp_xlsx = tmp_dir / EXCEL_PATH.name
    try:
        shutil.copy2(EXCEL_PATH, tmp_xlsx)
        wb = openpyxl.load_workbook(tmp_xlsx, data_only=True, read_only=True)
        try:
            overview_rows = read_sheet_rows(wb, "總覽確定支出")
            itinerary_rows = read_sheet_rows(wb, "詳細行程")
            transport_rows = read_sheet_rows(wb, "交通與寄物")
            budget_rows = read_sheet_rows(wb, "預算總覽")
            expense_rows = read_sheet_rows(wb, "支出")
            backup_rows = read_sheet_rows(wb, "1月6日櫻島備案")
            shopping_rows = read_sheet_rows(wb, "伴手禮與採買")
        finally:
            wb.close()
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

    budget_data, city_to_hotel, flights, rentals, redacted_count = parse_budget_and_overview(
        overview_rows, budget_rows, expense_rows, matcher
    )
    days_data = parse_itinerary(itinerary_rows, city_to_hotel, matcher)
    backup_data = parse_sakurajima_backup(backup_rows, matcher)
    transport_data = parse_transport(transport_rows, flights, rentals)
    shopping_data, unmatched_shops = parse_shopping(shopping_rows, matcher)
    checklist_data = parse_checklist_md(CHECKLIST_MD_PATH)

    trip_data = {
        "meta": {
            "title": "北九州 10天9夜",
            "subtitle": "2027/1/4–1/13｜4位成人｜行程手冊",
            "generated_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
            "jpy_rate": budget_data["jpy_rate"],
            "hkd_rate": budget_data["hkd_rate"],
            "list_url": matcher.list_url,
        },
        "dazaifu_desserts": matcher.dazaifu_desserts,
        "days": days_data,
        "sakurajima_backup": backup_data,
        "transport": transport_data,
        "shopping": shopping_data,
        "checklist": checklist_data,
        "budget": budget_data,
    }

    payload = json.dumps(trip_data, ensure_ascii=False).replace("</", "<\\/")
    template = TEMPLATE_PATH.read_text(encoding="utf-8")
    marker = "/*__TRIP_DATA_JSON__*/"
    if marker not in template:
        raise RuntimeError(f"樣板缺少資料注入點：{marker}")
    final_html = template.replace(marker, payload, 1)

    # 強制執行隱私守門檢查
    privacy_gate(final_html)

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    OUT_HTML.write_text(final_html, encoding="utf-8")
    OUT_NOJEKYLL.write_text("", encoding="utf-8")

    shop_count = sum(len(g["items"]) for g in shopping_data["groups"])
    chk_count = sum(len(g["items"]) for s in checklist_data["sections"] for g in s["groups"])
    print(f"[成功] 已產出：{OUT_HTML}（{len(final_html):,} bytes）")
    print(
        f"  - 行程：{len(days_data)} 天｜櫻島備案：{len(backup_data['timeline'])} 段｜"
        f"交通劃位：{len(transport_data['jr_tickets'])} 段｜飯店：{len(budget_data['hotels'])} 間｜"
        f"採買：{shop_count} 項｜行前與行李：{chk_count} 項"
    )
    print(f"  - 地圖地點總匹配次數：{matcher.matched_count}｜脫敏處理筆數：{redacted_count}")
    if unmatched_shops:
        print(f"  - [提示] 未對應特定店家地圖的採買項目（{len(unmatched_shops)}）：")
        for u in unmatched_shops:
            print(f"      * {u}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
