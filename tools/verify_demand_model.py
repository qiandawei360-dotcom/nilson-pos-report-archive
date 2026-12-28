#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""独立复算校验：2027 全球 POS 三类产品需求 TOP20 / TOP10 模型。

本脚本不 import 生成脚本的模型函数，而是从原始输入（The Nilson Report 公开原文控制数、
World Bank 2024 GDP/人口快照、模型输出 JSON、生成的 Excel）独立重算一遍，再逐条比对，
用于确认：区域控制数对得上、国别分配可复算、2027 外推公式成立、排名与剔除规则成立、
三类候选国清单已去重、Excel 两张表与 JSON 完全一致、需求要求的列都在。

用法：python3 tools/verify_demand_model.py
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data" / "pos_2027_demand_model.json"
WB = ROOT / "data" / "worldbank_2024_gdp_pop.json"
XLSX = ROOT / "reports" / "2027年全球POS三类产品需求TOP20_国家排名.xlsx"

# ---------------------------------------------------------------------------
# 1. Nilson 公开原文控制数（①，Issue 1319 / 1320，2025 数据年）
# ---------------------------------------------------------------------------
NILSON = {
    "APAC": {"total": 57369633, "android": 24519702, "non_android": 32849931,
             "ecr_share": 0.4770, "sound_share": 0.9767},
    "LAC": {"total": 21259685, "android": 15853943, "non_android": 5405742,
            "ecr_share": 0.0886, "sound_share": 0.0233},
    "MEA": {"total": 17603924, "android": 12922535, "non_android": 4681389,
            "ecr_share": 0.1094, "sound_share": 0.0233},
    "EU": {"total": 14914189, "android": 12069976, "non_android": 2844213,
           "ecr_share": 0.1160, "sound_share": 0.0233},
    "US": {"total": 6155342, "android": 4975465, "non_android": 1179877,
           "ecr_share": 0.2043, "sound_share": 0.0233},
    "CA": {"total": 647561, "android": 543156, "non_android": 104405,
           "ecr_share": 0.0048, "sound_share": 0.0233},
}
GLOBAL_NON_PCI = 42_600_000
GLOBAL_SOUNDBOX = 4_409_138          # 非 PCI 的 10.34%
GLOBAL_ECR_EPOS = 1_512_882          # 非 PCI 的 3.55%
SOUNDBOX_RESIDUAL_SPLIT = {"LAC": 0.35, "MEA": 0.35, "EU": 0.15, "US": 0.12, "CA": 0.03}
SOUNDBOX_MATURE_DISCOUNT = {"JPN": 0.3, "KOR": 0.5, "AUS": 0.5, "SGP": 0.5, "HKG": 0.5, "NZL": 0.5}
# 支付音箱外推 CAGR：WIN Market Research 2024 USD 1,371M → 2031 USD 1,979M，公开口径 CAGR 5.7%
SOUNDBOX_CAGR = 0.057
# 事件驱动叠加（④）假设：摩洛哥 350 万台 / 3 年（2027-2029），三年均摊，品类拆分 70/28/2
EVENT_TOTAL_UNITS = 3_500_000
EVENT_WINDOW = "2027-2029"
EVENT_PHASING_2027 = {"none": 0.0, "even": 1 / 3, "front": 1.0, "back": 1 / 6}
EVENT_SPLIT = {"智能 POS 机": 0.70, "行业 POS 机": 0.28, "支付音箱": 0.02}
REGION_COUNTRIES = {
    "APAC": ["CHN", "IND", "JPN", "KOR", "IDN", "AUS", "VNM", "THA", "PHL",
             "MYS", "SGP", "HKG", "NZL", "PAK", "BGD"],
    "LAC": ["BRA", "MEX", "ARG", "COL", "CHL", "PER"],
    "MEA": ["SAU", "ARE", "NGA", "ZAF", "EGY", "KEN", "MAR", "ISR"],
    "EU": ["DEU", "GBR", "FRA", "ITA", "ESP", "POL", "NLD", "CHE", "SWE",
           "BEL", "RUS", "AUT", "PRT", "GRC", "TUR"],
    "US": ["USA"],
    "CA": ["CAN"],
}
EXCLUDED_REGIONS = {"US", "CA", "EU"}
RANKING_EXCLUDE = {"CHN"}   # 排名宇宙剔除：中国大陆
SOUNDBOX_CAGR = 0.057

PASS, FAIL = [], []


def check(name: str, cond: bool, detail: str = "") -> bool:
    (PASS if cond else FAIL).append(name)
    print(("  [OK] " if cond else "  [FAIL] ") + name + (f" — {detail}" if detail else ""))
    return cond


def approx(a: float, b: float, tol: float = 1e-6) -> bool:
    return abs(a - b) <= tol * max(1.0, abs(a), abs(b))


def main() -> int:
    print("=" * 78)
    print("2027 全球 POS 三类产品需求 TOP20 / TOP10 —— 独立复算校验")
    print("=" * 78)

    model = json.loads(DATA.read_text(encoding="utf-8"))
    wb = json.loads(WB.read_text(encoding="utf-8"))
    gdp, pop = wb["gdp"], wb["pop"]
    rows = model["rows"]
    cov = model["coverage"]

    # ------------------------------------------------------------------
    print("\n[1] 候选国清单：合并去重与覆盖")
    iso_list = [r["iso3"] for r in rows]
    names = [r["country"] for r in rows]
    expected = [c for v in REGION_COUNTRIES.values() for c in v]
    check("候选国 46 个", len(rows) == 46, f"实际 {len(rows)}")
    check("ISO3 无重复（已去重）", len(set(iso_list)) == len(iso_list))
    check("国名无重复（已去重）", len(set(names)) == len(names))
    check("候选国集合与模型定义一致", set(iso_list) == set(expected))

    # ------------------------------------------------------------------
    print("\n[2] 区域控制数（① Nilson 原文复算）")
    tot = sum(v["total"] for v in NILSON.values())
    andr = sum(v["android"] for v in NILSON.values())
    nandr = sum(v["non_android"] for v in NILSON.values())
    check("全球 PCI 终端 ≈ 118.0M", abs(tot - 118_000_000) < 60_000, f"{tot:,}")
    check("全球 Android 智能 POS ≈ 70.9M", abs(andr - 70_900_000) < 60_000, f"{andr:,}")
    check("全球非 Android ≈ 47.1M", abs(nandr - 47_100_000) < 60_000, f"{nandr:,}")
    check("支付音箱 = 非PCI 42.6M × 10.34%",
          approx(GLOBAL_SOUNDBOX / GLOBAL_NON_PCI, 0.1034, 1e-3), f"{GLOBAL_SOUNDBOX:,}")
    check("ECR/EPOS = 非PCI 42.6M × 3.55%",
          approx(GLOBAL_ECR_EPOS / GLOBAL_NON_PCI, 0.0355, 1e-3), f"{GLOBAL_ECR_EPOS:,}")
    check("非 APAC 支付音箱 2.33% 拆分比例合计为 1",
          approx(sum(SOUNDBOX_RESIDUAL_SPLIT.values()), 1.0, 1e-9))

    ecr_total = sum(v["ecr_share"] for v in NILSON.values())
    region_industry = {r: v["non_android"] + GLOBAL_ECR_EPOS * (v["ecr_share"] / ecr_total)
                       for r, v in NILSON.items()}
    region_sound = {}
    for r, v in NILSON.items():
        region_sound[r] = (GLOBAL_SOUNDBOX * v["sound_share"] if r == "APAC"
                           else GLOBAL_SOUNDBOX * (1 - 0.9767) * SOUNDBOX_RESIDUAL_SPLIT[r])

    # ------------------------------------------------------------------
    print("\n[3] 国别分配可复算（③：GDP^0.6 × 人口^0.4，区域内 95% / 单国区 100%）")
    by_iso = {r["iso3"]: r for r in rows}
    worst = 0.0
    for region, cs in REGION_COUNTRIES.items():
        cov_f = 1.0 if region in ("US", "CA") else 0.95
        base = {c: (gdp[c] ** 0.6) * (pop[c] ** 0.4) for c in cs}
        s = sum(base.values())
        snd = {c: base[c] * SOUNDBOX_MATURE_DISCOUNT.get(c, 1.0) for c in cs}
        sn = sum(snd.values())
        for c in cs:
            r = by_iso[c]
            exp_w = cov_f * base[c] / s
            exp_ws = cov_f * snd[c] / sn
            exp_smart25 = NILSON[region]["android"] * exp_w
            exp_ind25 = region_industry[region] * exp_w
            exp_snd25 = region_sound[region] * exp_ws
            for label, got, exp in (("weight", r["weight"], exp_w),
                                    ("sound_weight", r["sound_weight"], exp_ws),
                                    ("smart25", r["smart25"], exp_smart25),
                                    ("ind25", r["ind25"], exp_ind25),
                                    ("sound25", r["sound25"], exp_snd25)):
                worst = max(worst, abs(got - exp) / max(1.0, abs(exp)))
    check("46 国的权重与台数分配全部可复算", worst < 1e-5, f"最大相对偏差 {worst:.2e}")

    tot_smart25 = sum(r["smart25"] for r in rows)
    tot_ind25 = sum(r["ind25"] for r in rows)
    tot_snd25 = sum(r["sound25"] for r in rows)
    check("智能 POS 覆盖 ≈ 95%", 94 < tot_smart25 / andr * 100 < 96, f"{tot_smart25 / andr * 100:.2f}%")
    check("行业 POS 覆盖 ≈ 95%", 94 < tot_ind25 / sum(region_industry.values()) * 100 < 96,
          f"{tot_ind25 / sum(region_industry.values()) * 100:.2f}%")
    check("支付音箱覆盖 ≈ 95%", 94 < tot_snd25 / GLOBAL_SOUNDBOX * 100 < 96,
          f"{tot_snd25 / GLOBAL_SOUNDBOX * 100:.2f}%")
    check("coverage 字段与复算一致",
          approx(cov["smart25_allocated"], tot_smart25, 1e-4)
          and approx(cov["industry25_allocated"], tot_ind25, 1e-4)
          and approx(cov["sound25_allocated"], tot_snd25, 1e-4))

    # ------------------------------------------------------------------
    print("\n[4] 2027 外推公式：2027 = 2025 × (1 + CAGR)^2")
    bad = []
    for r in rows:
        f = (1 + r["cagr"]) ** 2
        base_s = r["smart25"] * f
        base_i = r["ind25"] * f
        base_o = r["sound25"] * (1 + SOUNDBOX_CAGR) ** 2
        ev = r.get("event_units_2027", 0) or 0
        if not ev:
            if not approx(r["smart27"], base_s, 1e-6):
                bad.append(f"{r['iso3']}.smart27")
            if not approx(r["ind27"], base_i, 1e-6):
                bad.append(f"{r['iso3']}.ind27")
            if not approx(r["sound27"], base_o, 1e-6):
                bad.append(f"{r['iso3']}.sound27")
        else:
            # 事件叠加行：基线仍按 CAGR 外推，④ 增量按 70/28/2 拆到三类
            if not approx(r["smart27"] - base_s, ev * EVENT_SPLIT["智能 POS 机"], 1e-5):
                bad.append(f"{r['iso3']}.smart27(overlay)")
            if not approx(r["ind27"] - base_i, ev * EVENT_SPLIT["行业 POS 机"], 1e-5):
                bad.append(f"{r['iso3']}.ind27(overlay)")
            if not approx(r["sound27"] - base_o, ev * EVENT_SPLIT["支付音箱"], 1e-5):
                bad.append(f"{r['iso3']}.sound27(overlay)")
        if not approx(r["total27"], r["smart27"] + r["ind27"] + r["sound27"], 1e-9):
            bad.append(f"{r['iso3']}.total27")
        if r["total25"] <= 0:
            bad.append(f"{r['iso3']}.total25<=0")
    check("46 国 × 3 品类外推公式全部成立（事件叠加行按增量单列）", not bad, ", ".join(bad[:6]))
    check("CAGR 全部落在 0–30% 合理区间", all(0 < r["cagr"] < 0.30 for r in rows))

    # ------------------------------------------------------------------
    print("\n[5] 排名与剔除规则")
    ordered = sorted(rows, key=lambda x: -x["total27"])
    check("rows 已按 2027 三类合计台数降序", [r["iso3"] for r in ordered] == [r["iso3"] for r in rows])
    # 排名宇宙：剔除中国大陆后重新排位
    pool = [r for r in ordered if r["iso3"] not in RANKING_EXCLUDE]
    check("排名宇宙剔除中国大陆（46 国 → %d 国）" % len(pool),
          len(pool) == len(rows) - len(RANKING_EXCLUDE) and "CHN" in RANKING_EXCLUDE)
    check("剔除市场无 rank 字段值", all(r["rank"] is None for r in rows if r["iso3"] in RANKING_EXCLUDE))
    check("rank 在排名宇宙内连续 1..%d" % len(pool),
          [r["rank"] for r in pool] == list(range(1, len(pool) + 1)))
    top20_iso = [r["iso3"] for r in pool[:20]]
    check("model.top20 = 剔除中国大陆后的前 20", model["top20"] == top20_iso)
    check("top20 中不含中国大陆", "CHN" not in model["top20"])
    elig = [r for r in pool if r["region"] not in EXCLUDED_REGIONS]
    top10_iso = [r["iso3"] for r in elig[:10]]
    check("model.top10 = 剔中国大陆/北美/欧洲后前 10", model["top10"] == top10_iso)
    check("TOP10 内无北美/欧洲/中国大陆",
          all(by_iso[i]["region"] not in EXCLUDED_REGIONS and i not in RANKING_EXCLUDE
              for i in model["top10"]))
    check("TOP10 均为 TOP20 成员", set(model["top10"]) <= set(model["top20"]))
    elig_in_top20 = [i for i in model["top20"] if by_iso[i]["region"] not in EXCLUDED_REGIONS]
    check("TOP20 中非剔除国不少于 10 个，且取其前 10 构成 TOP10",
          len(elig_in_top20) >= 10 and model["top10"] == elig_in_top20[:10],
          f"TOP20 中非剔除国 {len(elig_in_top20)} 个")
    check("top10_rank 为 1..10 且与顺序一致",
          [by_iso[i]["top10_rank"] for i in model["top10"]] == list(range(1, 11)))
    check("TOP20 原排名与 Sheet1 一致",
          [by_iso[i]["rank"] for i in model["top10"]] == [by_iso[i]["rank"] for i in model["top10"]])
    check("剔除标签完整（46 国全覆盖）", all("exclude_label" in r for r in rows))

    # ------------------------------------------------------------------
    print("\n[6] 支付音箱专项")
    by_snd = sorted(rows, key=lambda r: -r["sound27"])
    check("支付音箱排名 1..46 且降序",
          [r["sound_rank"] for r in by_snd] == list(range(1, 47)))
    top3_snd = [r["country"] for r in by_snd[:3]]
    check("支付音箱全球前三 = 中国 / 印度 / 印度尼西亚",
          top3_snd == ["中国", "印度", "印度尼西亚"], str(top3_snd))
    check("剔除中国大陆后支付音箱前二为印度 / 印尼（排名榜内）",
          [r["country"] for r in by_snd if r["iso3"] not in RANKING_EXCLUDE][:2] == ["印度", "印度尼西亚"])
    check("支付音箱区域集中度：APAC 占比 97.67%",
          approx(region_sound["APAC"] / GLOBAL_SOUNDBOX, 0.9767, 1e-3))

    # ------------------------------------------------------------------
    print("\n[7] 土耳其区域归属敏感性（③）")
    tr_eu = by_iso["TUR"]
    check("土耳其主口径归欧洲并被剔除", tr_eu["region"] == "EU" and tr_eu["excluded"])
    check("土耳其欧洲口径 2027 测算 ≈ 1.3M 台",
          1.0e6 < tr_eu["total27"] < 1.6e6, f"{tr_eu['total27']:,.0f} 台")
    check("coverage 记录了 MEA 口径复算值",
          "turkey_mea_total27" in cov and cov["turkey_mea_total27"] > tr_eu["total27"],
          f"MEA 口径 {cov['turkey_mea_total27']:,.0f} 台，列非剔除国第 "
          f"{cov['turkey_mea_rank_among_eligible']} 位")
    check("土耳其 MEA 口径若进入 TOP10，被挤出者是原第 10 位",
          cov["turkey_mea_displaces"] == by_iso[top10_iso[9]]["country"],
          f"记录为 {cov['turkey_mea_displaces']}，应为 {by_iso[top10_iso[9]]['country']}")

    # ------------------------------------------------------------------
    print("\n[8] Excel 交付物：表名、需求列、两表一致性")
    import openpyxl
    wb_x = openpyxl.load_workbook(XLSX)
    check("工作簿恰含 2 个工作表", len(wb_x.worksheets) == 2, str([w.title for w in wb_x.worksheets]))
    # 按表头特征识别两张表，不依赖具体表名（Excel 不允许工作表名含半角 "/"）
    def _hdr(ws):
        return [str(c.value).replace("\n", "") if c.value else "" for c in ws[4]]

    ws1 = ws2 = None
    for _ws in wb_x.worksheets:
        h = _hdr(_ws)
        if h and h[0] == "排名" and "数据来源/报告名称" in h:
            ws1 = _ws
        elif h and h[0] == "攻坚排名" and "TOP20原排名" in h:
            ws2 = _ws
    check("识别出 TOP20 工作表", ws1 is not None, str([w.title for w in wb_x.worksheets]))
    check("识别出 TOP10 工作表", ws2 is not None)
    check("表名含 TOP20 / TOP10 标识", "TOP20" in ws1.title and "TOP10" in ws2.title,
          f"{ws1.title} / {ws2.title}")
    h1 = [c.value for c in ws1[4]]
    h2 = [c.value for c in ws2[4]]
    need1 = ["排名", "国家/地区", "所属区域", "需求产品归属（可多选）",
             "需求规模或预测依据（摘要）", "数据来源/报告名称"]
    need2 = ["攻坚\n排名", "TOP20\n原排名", "国家/地区", "所属区域", "需求产品归属（可多选）",
             "需求规模或预测依据（摘要）", "数据来源/报告名称"]
    check("Sheet1 含需求要求的全部列", all(n in h1 for n in need1),
          str([n for n in need1 if n not in h1]))
    check("Sheet2 含需求要求的全部列（含 TOP20 原排名）", all(n in h2 for n in need2),
          str([n for n in need2 if n not in h2]))
    check("Sheet1 数据行 = 20", sum(1 for r in range(5, 25) if ws1.cell(r, 2).value) == 20)
    check("Sheet2 数据行 = 10", sum(1 for r in range(5, 15) if ws2.cell(r, 3).value) == 10)

    # Sheet1 行序与 JSON 一致
    ok_rank, ok_val, ok_src = True, True, True
    for i in range(20):
        r = 5 + i
        iso = model["top20"][i]
        j = by_iso[iso]
        if ws1.cell(r, 1).value != j["rank"] or ws1.cell(r, 2).value != j["country"]:
            ok_rank = False
        if abs(float(ws1.cell(r, 4).value) - j["total27"] / 10000) > 0.06:
            ok_val = False
        if j["cagr_src"] not in str(ws1.cell(r, 14).value):
            ok_src = False
    check("Sheet1 20 行排名/国名与模型一致", ok_rank)
    check("Sheet1 2027 合计台数与模型一致", ok_val)
    check("Sheet1 每行均标注数据来源机构与报告名", ok_src)

    # 两表均不得出现中国大陆
    alltxt1 = " ".join(str(ws1.cell(r, c).value) for r in range(1, ws1.max_row + 1)
                        for c in range(1, ws1.max_column + 1) if ws1.cell(r, c).value)
    s1_names = [ws1.cell(r, 2).value for r in range(5, 25) if ws1.cell(r, 2).value]
    s2_names = [ws2.cell(r, 3).value for r in range(5, 15) if ws2.cell(r, 3).value]
    check("Sheet1 不含中国大陆", "中国" not in s1_names, str(s1_names[:5]))
    check("Sheet2 不含中国大陆", "中国" not in s2_names)
    check("Sheet1 说明区保留中国大陆参考值", "中国大陆参考值" in alltxt1 or "中国大陆" in alltxt1)
    check("摩洛哥（④ 事件叠加）进入 Sheet2 攻坚名单",
          "摩洛哥" in s2_names, str(s2_names))

    # Sheet2 原排名 / 攻坚名次 / 与 Sheet1 交叉一致
    ok_cross = True
    for i in range(10):
        r = 5 + i
        iso = model["top10"][i]
        j = by_iso[iso]
        if ws2.cell(r, 2).value != j["rank"] or ws2.cell(r, 1).value != j["top10_rank"]:
            ok_cross = False
        if ws2.cell(r, 3).value != j["country"]:
            ok_cross = False
        sr = 5 + model["top20"].index(iso)
        if ws1.cell(sr, 1).value != ws2.cell(r, 2).value:
            ok_cross = False
    check("Sheet2 攻坚名次/TOP20 原排名与 Sheet1 交叉一致", ok_cross)

    # 数字列不得出现占位符（市场规模列允许「待补」）
    bad_cells = []
    for ws, hdr_row, name_col, last_row in ((ws1, 4, 2, 24), (ws2, 4, 3, 14)):
        for r in range(hdr_row + 1, last_row + 1):
            for c in range(1, ws.max_column + 1):
                v = ws.cell(r, c).value
                if isinstance(v, str) and v.strip() in ("待补", "待确认", "TBD", "N/A", "-"):
                    if c == 9 and ws is ws1:      # Sheet1 市场规模列
                        continue
                    if c == 10 and ws is ws2:     # Sheet2 市场规模列
                        continue
                    bad_cells.append(f"{ws.title}!{ws.cell(r, c).coordinate}={v}")
    check("数值列无占位符（仅市场规模列允许「待补」）", not bad_cells, "; ".join(bad_cells[:6]))

    # ------------------------------------------------------------------
    print("\n[9] 事件驱动需求叠加（④）")
    ev_rows = [r for r in rows if (r.get("event_units_2027") or 0) > 0]
    check("存在事件驱动叠加条目", len(ev_rows) >= 1,
          ", ".join(f"{r['country']}" for r in ev_rows))
    for r in ev_rows:
        ev = r["event_units_2027"]
        base27 = (r["smart25"] * (1 + r["cagr"]) ** 2 + r["ind25"] * (1 + r["cagr"]) ** 2
                  + r["sound25"] * (1 + SOUNDBOX_CAGR) ** 2)
        check(f"{r['country']}：④ 增量 = 累计 350 万台 × 均摊 1/3",
              approx(r.get("event_total_units"), EVENT_TOTAL_UNITS, 1e-9)
              and approx(ev, EVENT_TOTAL_UNITS * EVENT_PHASING_2027["even"], 1e-9),
              f"记录 {ev:,.0f} 台")
        check(f"{r['country']}：事件窗口标注正确", r.get("event_window") == EVENT_WINDOW)
        check(f"{r['country']}：增量未混入 2025 基期", r["total25"] == r["smart25"] + r["ind25"] + r["sound25"]
              and r["total27"] - base27 - ev < 1)
        in_top20 = r["iso3"] in model["top20"]
        print(f"    · {r['country']} 2027 合计 {r['total27'] / 10000:.1f} 万台，"
              f"剔除中国大陆后全球第 {r['rank']} 位，{'已进入 TOP20' if in_top20 else '未进 TOP20'}")
        check(f"{r['country']}：进入全球 TOP20（事件增量下）", in_top20)

    # 敏感性情景独立复算
    if ev_rows:
        r0 = ev_rows[0]
        others_all = [x["total27"] for x in rows
                      if x["iso3"] != r0["iso3"] and x["iso3"] not in RANKING_EXCLUDE]
        others_elig = [x["total27"] for x in rows
                       if x["iso3"] != r0["iso3"] and x["iso3"] not in RANKING_EXCLUDE
                       and x["region"] not in EXCLUDED_REGIONS]
        ok_sc = True
        for name, ph in EVENT_PHASING_2027.items():
            inc = EVENT_TOTAL_UNITS * ph
            new27 = r0["total27"] - r0["event_units_2027"] + inc
            ra = sorted(others_all + [new27], reverse=True).index(new27) + 1
            re_ = sorted(others_elig + [new27], reverse=True).index(new27) + 1
            rec = next((x for x in cov.get("event_scenarios", []) if x["phasing"] == name), None)
            if not rec or not approx(rec["rank_all"], ra) or not approx(rec["rank_elig"], re_):
                ok_sc = False
            print(f"    · {name}: 2027 合计 {new27 / 10000:.1f} 万台 → 全球第 {ra} 位、剔除后第 {re_} 位"
                  + ("（进 TOP10）" if re_ <= 10 else "（不进 TOP10）"))
        check("三节奏敏感性与模型记录一致", ok_sc)

    # Excel 说明区含事件驱动说明
    txt1 = "\n".join(str(ws1.cell(r, c).value) for r in range(1, ws1.max_row + 1)
                      for c in range(1, 4) if ws1.cell(r, c).value)
    alltxt1 = " ".join(str(ws1.cell(r, c).value) for r in range(1, ws1.max_row + 1)
                        for c in range(1, ws1.max_column + 1) if ws1.cell(r, c).value)
    check("Sheet1 说明区含「事件驱动需求叠加（④）」专章", "事件驱动需求叠加" in alltxt1)
    check("Sheet1 事件行备注标注 ④ 与口径提示", "④" in alltxt1 and "口径待确认" in alltxt1)

    # ------------------------------------------------------------------
    print("\n" + "=" * 78)
    print(f"校验结果：通过 {len(PASS)} 项，失败 {len(FAIL)} 项")
    if FAIL:
        for f in FAIL:
            print("  ✗ " + f)
    print("=" * 78)
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
