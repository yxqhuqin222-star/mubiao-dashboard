"""解析 27年经营标.xlsx -> data/dashboard_data.json + data/dashboard_data.js

只读取，不改 Excel。原始"XX 汇总""总计"行保留在数据里但标记 is_summary/is_total，
页面默认剔除并按当前筛选重算合计。
"""
import json
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "27年经营标.xlsx"
OUT = ROOT / "data" / "dashboard_data.json"
OUT_JS = ROOT / "data" / "dashboard_data.js"

BASE_FIELDS = [
    {"key": "例子量", "kind": "sum", "unit": "count", "dec": 0},
    {"key": "单例子LEC成本", "kind": "weighted", "weight": "例子量", "unit": "yuan", "dec": 0},
    {"key": "单例子LPC成本", "kind": "weighted", "weight": "例子量", "unit": "yuan", "dec": 0},
    {"key": "单例子CAC成本", "kind": "weighted", "weight": "例子量", "unit": "yuan", "dec": 0},
    {"key": "定档PV（含搭售）", "kind": "sum", "unit": "count", "dec": 0},
    {"key": "PV转化率", "kind": "ratio", "num": "定档PV（含搭售）", "den": "例子量", "unit": "pct", "dec": 2},
    {"key": "定档例产", "kind": "ratio", "num": "定档GMV", "den": "例子量", "unit": "yuan", "dec": 0},
    {"key": "定档GMV", "kind": "sum", "unit": "money", "dec": 0},
    {"key": "北极星A利润", "kind": "sum", "unit": "money_signed", "dec": 0},
    {"key": "北A", "kind": "weighted", "weight": "定档GMV", "unit": "ratio", "dec": 1},
]

DIMS = {
    "学部": {"order": ["小学", "初中", "高中"]},
    "渠道": {"order": ["常规", "LLM", "WB"]},
    "学季": {"order": ["寒", "春", "暑", "秋"]},
    "期次": {"order": None},
    "流量进量时间": {"date": True},
    "流量停量时间": {"date": True},
    "开课时间": {"date": True},
    "结课时间": {"date": True},
}


def ymd(v):
    if v in (None, ""):
        return None
    s = str(int(v))
    if len(s) != 8:
        return str(v)
    return f"{s[:4]}-{s[4:6]}-{s[6:]}"


def rows_of(ws):
    header = [str(c).strip() if c is not None else "" for c in
              next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        cells = [None if (isinstance(v, str) and v.strip() == "") else v for v in r]
        if all(v is None for v in cells):
            continue
        out.append(dict(zip(header, cells)))
    return header, out


def num(v):
    if v is None or v == "":
        return None
    return v


def main():
    wb = openpyxl.load_workbook(SRC, data_only=True)
    data = {"source": SRC.name, "sheets": {}}

    # --- 聚合 ---
    h, rows = rows_of(wb["27年经营标-聚合"])
    agg_rows = []
    for r in rows:
        bu = str(r["学部"]).strip()
        agg_rows.append({
            "学部": bu,
            "渠道": r["渠道"],
            "is_total": bu == "总计",
            "is_summary": bu.endswith("汇总"),
            **{f["key"]: num(r[f["key"]]) for f in BASE_FIELDS},
        })
    data["sheets"]["agg"] = {
        "title": "年度经营标",
        "subtitle": "聚合",
        "sheet": "27年经营标-聚合",
        "dims": ["学部", "渠道"],
        "fields": BASE_FIELDS,
        "default_dims": ["学部", "渠道"],
        "default_fields": ["学部", "渠道", "例子量", "单例子LEC成本", "单例子LPC成本", "定档例产", "北A"],
        "chart": {"x": "学部", "series": "渠道"},
        "rows": agg_rows,
    }

    # --- 季度 ---
    h, rows = rows_of(wb["27年经营标-季度"])
    q_rows = []
    for r in rows:
        q = str(r["学季"]).strip()
        q_rows.append({
            "学季": q,
            "学部": r["学部"],
            "渠道": r["渠道"],
            "is_total": q == "总计",
            "is_summary": False,
            **{f["key"]: num(r[f["key"]]) for f in BASE_FIELDS},
        })
    data["sheets"]["quarter"] = {
        "title": "年度经营标",
        "subtitle": "学季",
        "sheet": "27年经营标-季度",
        "dims": ["学季", "学部", "渠道"],
        "fields": BASE_FIELDS,
        "default_dims": ["学季", "学部", "渠道"],
        "default_fields": ["学季", "学部", "渠道", "例子量", "单例子LEC成本",
                           "单例子LPC成本", "定档例产", "北A"],
        "chart": {"x": "学季", "series": "学部"},
        "rows": q_rows,
    }

    # --- 例子量标 ---
    h, rows = rows_of(wb["27年经营标-例子量标"])
    v_fields = [
        {"key": "招生总量", "kind": "sum", "unit": "count", "dec": 0},
        {"key": "常规量级", "kind": "sum", "unit": "count", "dec": 0},
    ]
    v_rows = []
    for r in rows:
        if r.get("学部") is None:
            continue
        v_rows.append({
            "学部": r["学部"],
            "学季": r["学季"],
            "期次": r["期次"],
            "流量进量时间": ymd(r["流量进量时间"]),
            "流量停量时间": ymd(r["流量停量时间"]),
            "开课时间": ymd(r["开课时间"]),
            "结课时间": ymd(r["结课时间"]),
            "招生总量": num(r["招生总量"]),
            "常规量级": num(r["常规量级"]),
            "is_total": False,
            "is_summary": False,
        })
    data["sheets"]["volume"] = {
        "title": "年度经营标",
        "subtitle": "例子量标",
        "sheet": "27年经营标-例子量标",
        "dims": ["学部", "学季", "期次", "流量进量时间", "流量停量时间", "开课时间", "结课时间"],
        "groupable_dims": ["学部", "学季", "期次"],
        "fields": v_fields,
        "default_dims": ["学部", "学季", "期次"],
        "default_fields": ["学部", "学季", "期次", "流量进量时间", "流量停量时间",
                           "招生总量", "常规量级"],
        "chart": {"x": "开课时间", "series": "学部"},
        "rows": v_rows,
    }

    data["meta"] = {
        "dims": DIMS,
        "note": "汇总与总计行仅用于校验，页面按筛选结果重算合计。",
    }

    OUT.parent.mkdir(parents=True, exist_ok=True)
    payload = json.dumps(data, ensure_ascii=False, indent=1)
    OUT.write_text(payload, encoding="utf-8")
    OUT_JS.write_text("window.DASHBOARD_DATA = " + json.dumps(data, ensure_ascii=False) + ";\n",
                      encoding="utf-8")

    for k, v in data["sheets"].items():
        base = [r for r in v["rows"] if not r["is_total"] and not r["is_summary"]]
        vol = sum(r.get("例子量") or 0 for r in base)
        print(f"{k}: {len(v['rows'])} rows, base {len(base)} rows, 例子量合计 {vol}")
    print("->", OUT.relative_to(ROOT))
    print("->", OUT_JS.relative_to(ROOT))


if __name__ == "__main__":
    main()
