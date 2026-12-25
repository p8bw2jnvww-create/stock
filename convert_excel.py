#!/usr/bin/env python3
"""將每月台股 Excel (.xlsx) 轉換為 stock_yyyymm.json。

使用方式：
  python convert_excel.py 阿股股_202612.xlsx
  python convert_excel.py                   # 自動轉換目前目錄下所有 .xlsx
"""

from __future__ import annotations

import json
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def clean_num(val_str: str | float | int) -> int | float:
    v = round(float(val_str), 6)
    return int(v) if v == int(v) else v


def round_clean(val: float, digits: int = 3) -> int | float:
    v = round(val, digits)
    return int(v) if v == int(v) else v


def parse_optional_num(text: str | None) -> int | float | None:
    if text is None or text.strip() in ("", "-"):
        return None
    try:
        return clean_num(text.strip().replace(",", ""))
    except ValueError:
        return None


def parse_price_change(text: str | None) -> int | float | None:
    if text is None or text.strip() in ("", "-"):
        return None
    t = text.strip()
    if t == "--":
        return 0
    if t.startswith("▲"):
        return round_clean(float(t[1:].replace(",", "")), 2)
    if t.startswith("▼"):
        return round_clean(-float(t[1:].replace(",", "")), 2)
    try:
        return round_clean(float(t.replace(",", "")), 2)
    except ValueError:
        return None


def normalize_sheet_date(sheet_name: str) -> str | None:
    s = sheet_name.strip()
    m = re.match(r"^(\d{4})[-/]?(\d{2})[-/]?(\d{2})$", s)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    return None


def col_letters(cell_ref: str) -> str:
    return "".join(ch for ch in cell_ref if ch.isalpha())


def convert_xlsx_to_data(xlsx_path: Path) -> tuple[dict, str]:
    with zipfile.ZipFile(xlsx_path, "r") as z:
        sst: list[str] = []
        if "xl/sharedStrings.xml" in z.namelist():
            sst_xml = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in sst_xml.findall("m:si", NS):
                sst.append("".join(t.text or "" for t in si.findall(".//m:t", NS)))

        rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {r.attrib["Id"]: r.attrib["Target"] for r in rels_xml}
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))

        daily_snapshots = []
        stocks_map: dict[str, dict] = {}

        for sheet in wb_xml.findall(".//m:sheet", NS):
            sheet_name = sheet.attrib["name"]
            iso_date = normalize_sheet_date(sheet_name)
            if not iso_date:
                continue

            rid = sheet.attrib[REL_NS]
            target = ("xl/" + rid_to_target[rid].lstrip("/")).replace("xl/xl/", "xl/")
            s_xml = ET.fromstring(z.read(target))

            header_map: dict[str, str] = {}
            holdings = []
            reported_summary: dict[str, int | float] = {}

            for row in s_xml.findall(".//m:sheetData/m:row", NS):
                r_idx = int(row.attrib["r"])
                vals: dict[str, str] = {}
                for c in row.findall("m:c", NS):
                    col = col_letters(c.attrib["r"])
                    t = c.attrib.get("t", "")
                    v = c.find("m:v", NS)
                    is_el = c.find("m:is", NS)
                    val: str | None = None
                    if t == "s" and v is not None:
                        val = sst[int(v.text)]
                    elif t == "inlineStr" and is_el is not None:
                        val = "".join(x.text or "" for x in is_el.findall(".//m:t", NS))
                    elif v is not None and v.text is not None:
                        val = v.text
                    if val is not None:
                        vals[col] = val

                if not vals:
                    continue

                if r_idx == 1:
                    for col, title in vals.items():
                        header_map[title.strip()] = col
                    continue

                # Check summary rows (e.g., 總支出 / 總收益 / 投報率%)
                first_cell = vals.get("A", "")
                if any(k in first_cell for k in ("總支出", "總收益", "投報率")):
                    m = re.search(r"([-\d,\.]+)", first_cell)
                    if m:
                        num = clean_num(m.group(1).replace(",", ""))
                        if "總支出" in first_cell:
                            reported_summary["total_cost"] = num
                        elif "總收益" in first_cell:
                            reported_summary["total_profit"] = num
                        elif "投報率" in first_cell:
                            reported_summary["roi_pct"] = num
                    continue

                col_name = header_map.get("名稱", "A")
                col_code = header_map.get("股號") or header_map.get("代號") or "B"
                col_note = header_map.get("備註", "C")
                col_shares = header_map.get("成本股數", "D")
                col_cost_per = header_map.get("每股成本", "E")
                col_total_cost = header_map.get("總成本價", "F")
                col_close = header_map.get("收盤", "G")
                col_profit = header_map.get("收益", "H")
                col_ret = header_map.get("收益百分比", "I")
                col_foreign = header_map.get("外資(張)", "J")
                col_trust = header_map.get("投信(張)", "K")
                col_change = header_map.get("漲跌", "L")
                col_volume = header_map.get("成交量(張)", "M")
                col_turnover = header_map.get("成交值(億)", "N")

                code = str(vals.get(col_code, "")).strip()
                name = str(vals.get(col_name, "")).strip()
                if not code or not name or col_close not in vals:
                    continue

                raw_note = vals.get(col_note)
                note = None if raw_note in (None, "", "-") else raw_note.strip()
                shares = clean_num(vals[col_shares])
                cost_per_share = clean_num(vals[col_cost_per])
                total_cost = clean_num(vals[col_total_cost])
                close_price = clean_num(vals[col_close])
                market_value = round_clean(close_price * shares, 2)
                profit = clean_num(vals[col_profit])
                return_rate = round(float(vals[col_ret]), 6)
                return_pct = round_clean(return_rate * 100, 2)
                foreign_net = clean_num(vals[col_foreign])
                trust_net = clean_num(vals[col_trust])
                change_text = vals.get(col_change)
                price_change = parse_price_change(change_text)
                volume_lots = parse_optional_num(vals.get(col_volume))
                turnover_billion = parse_optional_num(vals.get(col_turnover))

                item = {
                    "rank": len(holdings) + 1,
                    "code": code,
                    "name": name,
                    "note": note,
                    "shares": shares,
                    "cost_per_share": cost_per_share,
                    "total_cost": total_cost,
                    "close_price": close_price,
                    "market_value": market_value,
                    "profit": profit,
                    "return_rate": return_rate,
                    "return_pct": return_pct,
                    "foreign_net_lots": foreign_net,
                    "trust_net_lots": trust_net,
                    "price_change": price_change,
                    "price_change_text": change_text,
                    "volume_lots": volume_lots,
                    "turnover_billion": turnover_billion,
                }
                holdings.append(item)

                if code not in stocks_map:
                    stocks_map[code] = {"code": code, "name": name, "history": []}
                stocks_map[code]["history"].append(
                    {
                        "date": iso_date,
                        "shares": shares,
                        "cost_per_share": cost_per_share,
                        "total_cost": total_cost,
                        "close_price": close_price,
                        "market_value": market_value,
                        "profit": profit,
                        "return_pct": return_pct,
                        "foreign_net_lots": foreign_net,
                        "trust_net_lots": trust_net,
                        "price_change": price_change,
                        "price_change_text": change_text,
                        "volume_lots": volume_lots,
                        "turnover_billion": turnover_billion,
                        "note": note,
                    }
                )

            if not holdings:
                continue

            total_cost = round_clean(sum(h["total_cost"] for h in holdings), 2)
            total_mv = round_clean(sum(h["market_value"] for h in holdings), 2)
            total_profit = round_clean(sum(h["profit"] for h in holdings), 2)
            roi_pct = round_clean((total_profit / total_cost * 100) if total_cost else 0, 2)
            vol_vals = [h["volume_lots"] for h in holdings if h["volume_lots"] is not None]
            to_vals = [h["turnover_billion"] for h in holdings if h["turnover_billion"] is not None]

            daily_snapshots.append(
                {
                    "date": iso_date,
                    "sheet_name": sheet_name,
                    "summary": {
                        "total_cost": total_cost,
                        "total_market_value": total_mv,
                        "total_profit": total_profit,
                        "roi_pct": roi_pct,
                        "profitable_count": sum(1 for h in holdings if h["profit"] > 0),
                        "loss_count": sum(1 for h in holdings if h["profit"] < 0),
                        "foreign_net_lots_sum": round_clean(sum(h["foreign_net_lots"] for h in holdings), 3),
                        "trust_net_lots_sum": round_clean(sum(h["trust_net_lots"] for h in holdings), 3),
                        "volume_lots_sum": round_clean(sum(vol_vals), 3) if vol_vals else None,
                        "turnover_billion_sum": round_clean(sum(to_vals), 3) if to_vals else None,
                    },
                    "holdings": holdings,
                }
            )

    if not daily_snapshots:
        raise ValueError(f"在 {xlsx_path.name} 中找不到有效的日期工作表與持股資料")

    daily_snapshots.sort(key=lambda d: d["date"])
    for info in stocks_map.values():
        info["history"].sort(key=lambda h: h["date"])

    # Determine yyyymm from first/latest trading date or filename
    first_date = daily_snapshots[0]["date"]
    yyyymm = first_date[:7].replace("-", "")
    m_fn = re.search(r"(20\d{2})(0[1-9]|1[0-2])", xlsx_path.stem)
    if m_fn and yyyymm != f"{m_fn.group(1)}{m_fn.group(2)}":
        # Prefer actual trading date month when available
        pass

    position_adjustments = []
    for code, info in stocks_map.items():
        hist = info["history"]
        adjustments = []
        for i in range(1, len(hist)):
            prev, curr = hist[i - 1], hist[i]
            if (prev["shares"], prev["cost_per_share"], prev["total_cost"]) != (
                curr["shares"],
                curr["cost_per_share"],
                curr["total_cost"],
            ):
                adj = {
                    "date": curr["date"],
                    "code": code,
                    "name": info["name"],
                    "action": "increase" if curr["shares"] > prev["shares"] else "decrease",
                    "shares_before": prev["shares"],
                    "shares_after": curr["shares"],
                    "shares_delta": curr["shares"] - prev["shares"],
                    "cost_per_share_before": prev["cost_per_share"],
                    "cost_per_share_after": curr["cost_per_share"],
                    "total_cost_before": prev["total_cost"],
                    "total_cost_after": curr["total_cost"],
                    "total_cost_delta": curr["total_cost"] - prev["total_cost"],
                }
                adjustments.append(adj)
                position_adjustments.append(adj)
        info["position_adjustments"] = adjustments

    position_adjustments.sort(key=lambda x: (x["date"], x["code"]))

    latest_snapshot = daily_snapshots[-1]
    first_snapshot = daily_snapshots[0]
    latest_total_cost = latest_snapshot["summary"]["total_cost"]

    for code, info in stocks_map.items():
        hist = info["history"]
        first, last = hist[0], hist[-1]
        closes = [h["close_price"] for h in hist]
        returns = [h["return_pct"] for h in hist]
        info["latest"] = {
            "date": last["date"],
            "shares": last["shares"],
            "cost_per_share": last["cost_per_share"],
            "total_cost": last["total_cost"],
            "cost_weight_pct": round_clean((last["total_cost"] / latest_total_cost * 100) if latest_total_cost else 0, 2),
            "close_price": last["close_price"],
            "market_value": last["market_value"],
            "profit": last["profit"],
            "return_pct": last["return_pct"],
            "note": last["note"],
        }
        info["period_stats"] = {
            "close_first": first["close_price"],
            "close_last": last["close_price"],
            "close_change": round_clean(last["close_price"] - first["close_price"], 2),
            "close_change_pct": round_clean(
                ((last["close_price"] - first["close_price"]) / first["close_price"] * 100) if first["close_price"] else 0, 2
            ),
            "close_min": min(closes),
            "close_max": max(closes),
            "return_pct_min": min(returns),
            "return_pct_max": max(returns),
            "cumulative_foreign_net_lots": round_clean(sum(h["foreign_net_lots"] for h in hist), 3),
            "cumulative_trust_net_lots": round_clean(sum(h["trust_net_lots"] for h in hist), 3),
        }

    best_day = max(daily_snapshots, key=lambda d: d["summary"]["roi_pct"])
    worst_day = min(daily_snapshots, key=lambda d: d["summary"]["roi_pct"])
    stocks_sorted_by_latest = sorted(stocks_map.values(), key=lambda s: s["latest"]["return_pct"], reverse=True)
    stocks_sorted_by_profit = sorted(stocks_map.values(), key=lambda s: s["latest"]["profit"], reverse=True)
    stocks_sorted_by_cost = sorted(stocks_map.values(), key=lambda s: s["latest"]["total_cost"], reverse=True)

    output = {
        "metadata": {
            "source_file": xlsx_path.name,
            "period": f"{yyyymm[:4]}-{yyyymm[4:6]}",
            "yyyymm": yyyymm,
            "output_file": f"stock_{yyyymm}.json",
            "trading_dates": [d["date"] for d in daily_snapshots],
            "total_trading_days": len(daily_snapshots),
            "total_stocks": len(stocks_map),
            "currency": "TWD",
            "notes": {
                "return_rate": "Decimal ratio (e.g. 0.1728 = 17.28%)",
                "return_pct": "Percentage value (e.g. 17.28 = 17.28%)",
                "foreign_net_lots": "外資買賣超（張）",
                "trust_net_lots": "投信買賣超（張）",
                "price_change": "Daily close price change; null on days where source has '-'",
                "volume_lots": "成交量（張）；來源為 '-' 時為 null",
                "turnover_billion": "成交值（億）；來源為 '-' 時為 null",
            },
        },
        "portfolio_summary": {
            "latest_date": latest_snapshot["date"],
            "latest": latest_snapshot["summary"],
            "first_date": first_snapshot["date"],
            "first": first_snapshot["summary"],
            "period_change": {
                "total_cost_delta": round_clean(latest_snapshot["summary"]["total_cost"] - first_snapshot["summary"]["total_cost"], 2),
                "total_market_value_delta": round_clean(
                    latest_snapshot["summary"]["total_market_value"] - first_snapshot["summary"]["total_market_value"], 2
                ),
                "total_profit_delta": round_clean(
                    latest_snapshot["summary"]["total_profit"] - first_snapshot["summary"]["total_profit"], 2
                ),
                "roi_pct_delta": round_clean(latest_snapshot["summary"]["roi_pct"] - first_snapshot["summary"]["roi_pct"], 2),
            },
            "best_day": {
                "date": best_day["date"],
                "total_profit": best_day["summary"]["total_profit"],
                "roi_pct": best_day["summary"]["roi_pct"],
            },
            "worst_day": {
                "date": worst_day["date"],
                "total_profit": worst_day["summary"]["total_profit"],
                "roi_pct": worst_day["summary"]["roi_pct"],
            },
            "cumulative_institutional_flow": {
                "foreign_net_lots": round_clean(sum(d["summary"]["foreign_net_lots_sum"] for d in daily_snapshots), 3),
                "trust_net_lots": round_clean(sum(d["summary"]["trust_net_lots_sum"] for d in daily_snapshots), 3),
            },
            "position_adjustments": position_adjustments,
            "rankings_latest": {
                "profitable_stocks": [
                    {"code": s["code"], "name": s["name"], "profit": s["latest"]["profit"], "return_pct": s["latest"]["return_pct"]}
                    for s in stocks_sorted_by_latest
                    if s["latest"]["profit"] > 0
                ],
                "top_losses_by_amount": [
                    {"code": s["code"], "name": s["name"], "profit": s["latest"]["profit"], "return_pct": s["latest"]["return_pct"]}
                    for s in reversed(stocks_sorted_by_profit[-5:])
                ],
                "worst_return_pct": [
                    {"code": s["code"], "name": s["name"], "profit": s["latest"]["profit"], "return_pct": s["latest"]["return_pct"]}
                    for s in reversed(stocks_sorted_by_latest[-5:])
                ],
                "largest_cost_weights": [
                    {"code": s["code"], "name": s["name"], "total_cost": s["latest"]["total_cost"], "cost_weight_pct": s["latest"]["cost_weight_pct"]}
                    for s in stocks_sorted_by_cost[:5]
                ],
            },
        },
        "daily_snapshots": daily_snapshots,
        "stocks": {s["code"]: s for s in sorted(stocks_map.values(), key=lambda x: x["code"])},
    }
    return output, f"stock_{yyyymm}.json"


def main() -> int:
    targets = [Path(arg) for arg in sys.argv[1:]] if len(sys.argv) > 1 else sorted(Path(".").glob("*.xlsx"))
    targets = [p for p in targets if not p.name.startswith("~$")]
    if not targets:
        print("找不到可轉換的 .xlsx 檔案。")
        return 1

    for xlsx_path in targets:
        data, out_name = convert_xlsx_to_data(xlsx_path)
        out_path = xlsx_path.parent / out_name
        out_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"已轉換：{xlsx_path.name} -> {out_path.name}（{data['metadata']['total_trading_days']} 天，{data['metadata']['total_stocks']} 檔）")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
