#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
2027 年全球智能 POS 机 / 行业 POS 机 / 支付音箱需求 TOP20 与 TOP10 重点攻坚国家
生成：data/pos_2027_demand_model.json
      reports/2027年全球POS三类产品需求TOP20_国家排名.xlsx
      reports/2027年全球POS三类产品需求TOP20_方法与来源.md

口径纪律：
- Nilson 区域实际出货量为 ① 原文；国别拆分为本机构测算 ③。
- 第三方机构数据仅用于增速（2026–2031 CAGR）与市场规模参考，口径不一，不直接混用。
- 缺失一律标「待补」，测算值标「③」。
"""
from __future__ import annotations

import json
import math
import statistics
from collections import OrderedDict
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
REPORT_DIR = ROOT / "reports"
WB_FILE = DATA_DIR / "worldbank_2024_gdp_pop.json"
OUT_JSON = DATA_DIR / "pos_2027_demand_model.json"
OUT_XLSX = REPORT_DIR / "2027年全球POS三类产品需求TOP20_国家排名.xlsx"
OUT_MD = REPORT_DIR / "2027年全球POS三类产品需求TOP20_方法与来源.md"

REF_DATE = "2026-12-26"

# ---------------------------------------------------------------------------
# 1. 候选国家/地区（46 个）与区域
# ---------------------------------------------------------------------------
REGION_COUNTRIES = OrderedDict([
    ("APAC", ["CHN", "IND", "JPN", "KOR", "IDN", "AUS", "VNM", "THA", "PHL",
              "MYS", "SGP", "HKG", "NZL", "PAK", "BGD"]),
    ("LAC", ["BRA", "MEX", "ARG", "COL", "CHL", "PER"]),
    ("MEA", ["SAU", "ARE", "NGA", "ZAF", "EGY", "KEN", "MAR", "ISR"]),
    ("EU", ["DEU", "GBR", "FRA", "ITA", "ESP", "POL", "NLD", "CHE", "SWE",
            "BEL", "RUS", "AUT", "PRT", "GRC", "TUR"]),
    ("US", ["USA"]),
    ("CA", ["CAN"]),
])
assert sum(len(v) for v in REGION_COUNTRIES.values()) == 46

REGION_ZH = {
    "APAC": "亚太",
    "LAC": "拉美与加勒比",
    "MEA": "中东非洲",
    "EU": "欧洲",
    "US": "北美（美国）",
    "CA": "北美（加拿大）",
}

NAME_ZH = {
    "CHN": "中国", "IND": "印度", "JPN": "日本", "KOR": "韩国",
    "IDN": "印度尼西亚", "AUS": "澳大利亚", "VNM": "越南", "THA": "泰国",
    "PHL": "菲律宾", "MYS": "马来西亚", "SGP": "新加坡", "HKG": "中国香港",
    "NZL": "新西兰", "PAK": "巴基斯坦", "BGD": "孟加拉国",
    "BRA": "巴西", "MEX": "墨西哥", "ARG": "阿根廷", "COL": "哥伦比亚",
    "CHL": "智利", "PER": "秘鲁",
    "SAU": "沙特阿拉伯", "ARE": "阿联酋", "NGA": "尼日利亚", "ZAF": "南非",
    "EGY": "埃及", "KEN": "肯尼亚", "MAR": "摩洛哥", "ISR": "以色列",
    "DEU": "德国", "GBR": "英国", "FRA": "法国", "ITA": "意大利",
    "ESP": "西班牙", "POL": "波兰", "NLD": "荷兰", "CHE": "瑞士",
    "SWE": "瑞典", "BEL": "比利时", "RUS": "俄罗斯", "AUT": "奥地利",
    "PRT": "葡萄牙", "GRC": "希腊", "TUR": "土耳其",
    "USA": "美国", "CAN": "加拿大",
}
assert set(NAME_ZH) == {c for v in REGION_COUNTRIES.values() for c in v}

# ---------------------------------------------------------------------------
# 2. Nilson 2025 区域实际（① 原文，单位：台）
#    Issue 1319（2026-12-08）PCI 终端；Issue 1320（2026-12-22）非 PCI 设备
# ---------------------------------------------------------------------------
NILSON_REGIONS = OrderedDict([
    ("APAC", {"total": 57369633, "android": 24519702, "non_android": 32849931,
              "ecr_share": 0.4770, "sound_share": 0.9767}),
    ("LAC", {"total": 21259685, "android": 15853943, "non_android": 5405742,
             "ecr_share": 0.0886, "sound_share": 0.0233}),
    ("MEA", {"total": 17603924, "android": 12922535, "non_android": 4681389,
             "ecr_share": 0.1094, "sound_share": 0.0233}),
    ("EU", {"total": 14914189, "android": 12069976, "non_android": 2844213,
            "ecr_share": 0.1160, "sound_share": 0.0233}),
    ("US", {"total": 6155342, "android": 4975465, "non_android": 1179877,
            "ecr_share": 0.2043, "sound_share": 0.0233}),
    ("CA", {"total": 647561, "android": 543156, "non_android": 104405,
            "ecr_share": 0.0048, "sound_share": 0.0233}),
])
GLOBAL_NON_PCI = 42600000
GLOBAL_SOUNDBOX = 4409138          # 10.34% of 42.6M, Issue 1320
GLOBAL_ECR_EPOS = 1512882          # 3.55% of 42.6M, Issue 1320
GLOBAL_NON_ANDROID_TABLE = 46977265  # 厂商总表非 Android（与区域加总差 88,292）
# 支付音箱全球参考 CAGR：WIN Market Research 2025 报告（2024 USD 1,371M → 2031 USD 1,979M，CAGR 5.7%）
SOUNDBOX_CAGR = 0.057

# 区域外 2.33% 支付音箱的拆分为本机构假设（③）：Nilson 仅披露 97.67% 销往 APAC
SOUNDBOX_RESIDUAL_SPLIT = {"LAC": 0.35, "MEA": 0.35, "EU": 0.15, "US": 0.12, "CA": 0.03}

# 支付音箱在 APAC 内部的成熟市场折减（③ 假设；不改变中国/印度/印尼前三）
SOUNDBOX_MATURE_DISCOUNT = {
    "JPN": 0.3, "KOR": 0.5, "AUS": 0.5, "SGP": 0.5, "HKG": 0.5, "NZL": 0.5
}

# ---------------------------------------------------------------------------
# 3. 国别 CAGR（2026–2031，均为第三方价值口径；用于万台测算时假设 ASP 不变）
#    一律标 ③ 测算输入；来源见 SOURCES
# ---------------------------------------------------------------------------
CAGR_COUNTRY = {
    "CHN": (0.0517, "Mordor China", "Mordor Intelligence《China POS Terminals Market》，2026–2031 CAGR 5.17%"),
    "IND": (0.1088, "TechSci India", "TechSci Research《India POS Terminal Market》，2026–2031 CAGR 10.88%"),
    "JPN": (0.0300, "Mordor Japan", "Mordor Intelligence《Japan POS Terminals Market》，2026–2031 CAGR 3.00%"),
    "KOR": (0.0688, "Mordor Korea", "Mordor Intelligence《South Korea POS Terminals Market》，2026–2031 CAGR 6.88%"),
    "IDN": (0.1605, "Mordor SEA/Indonesia", "Mordor Intelligence《Southeast Asia POS Terminal Market》：印尼 2026–2031 CAGR 16.05%"),
    "AUS": (0.1050, "Grand View Australia", "Grand View Research《Australia POS Terminal Market》：2025 USD 5,503.5M → 2033 USD 12,308.1M，2026–2033 CAGR 10.5%（全 POS 终端口径）"),
    "USA": (0.0635, "Mordor US", "Mordor Intelligence《United States POS Terminals Market》，2026–2031 CAGR 6.35%"),
    "CAN": (0.0964, "Mordor Canada", "Mordor Intelligence《Canada POS Terminal Market》，2026–2031 CAGR 9.64%"),
    "BRA": (0.0602, "Mordor Brazil", "Mordor Intelligence《Brazil POS Terminal Market》，2026–2031 CAGR 6.02%"),
    "MEX": (0.0837, "Mordor Mexico", "Mordor Intelligence《Mexico POS Terminals Market》，2026–2031 CAGR 8.37%"),
    "ARG": (0.0710, "Mordor South America", "Mordor Intelligence《South America POS Terminal Market》：阿根廷 2026–2031 CAGR 7.1%"),
    "DEU": (0.0652, "Mordor Germany", "Mordor Intelligence《Germany POS Terminal Market》，2026–2031 CAGR 6.52%"),
    "FRA": (0.0676, "Mordor France", "Mordor Intelligence《France POS Terminal Market》，2026–2031 CAGR 6.76%"),
    "ITA": (0.0569, "Mordor Italy", "Mordor Intelligence《Italy POS Terminals Market》，2026–2031 CAGR 5.69%"),
    "ESP": (0.0792, "Mordor Spain", "Mordor Intelligence《Spain POS Terminals Market》，2026–2031 CAGR 7.92%"),
    "GBR": (0.0720, "Grand View UK", "Grand View Research《UK Retail POS Terminals Market》：2025 USD 2,201.7M → 2033 USD 3,852.4M，2026–2033 CAGR 7.2%（零售 POS 窄口径）"),
    "TUR": (0.0500, "IndexBox Turkey", "IndexBox《Turkey POS Machine Market》：2025 存量约 420–480 万台，2026–2035 销量 CAGR 4–6%，取中值 5.0%"),
    "SAU": (0.0344, "Mordor Saudi", "Mordor Intelligence《Saudi Arabia POS Terminal Market》，2026–2031 CAGR 3.44%"),
    "ARE": (0.0712, "Mordor UAE", "Mordor Intelligence《UAE POS Terminal Market》，2026–2031 CAGR 7.12%"),
    "ZAF": (0.1129, "Reed South Africa", "Reed Intelligence《South Africa Smart Payment Terminal Market》：2025 USD 467.73M → 2034 USD 1,225.34M，2026–2034 CAGR 11.29%（智能支付终端窄口径）"),
    "NGA": (0.1700, "6W Nigeria", "6Wresearch《Nigeria POS Terminal Market》：2025–2031 CAGR 17%"),
    "EGY": (0.0500, "6W Egypt", "6Wresearch《Egypt Point of Sale Terminals Market》：2025 USD 338M，2026–2032 CAGR 5.0%"),
}
# 区域兜底 CAGR（国别报告待补时使用）
REGION_CAGR = {
    "APAC": (0.0840, "Mordor APAC", "Mordor Intelligence《Asia Pacific POS Terminal Market》：2025–2030 CAGR 8.4%"),
    "LAC": (0.0620, "Mordor South America", "Mordor Intelligence《South America POS Terminal Market》：2026–2031 CAGR 6.2%"),
    "MEA": (0.0820, "Grand View MEA", "Grand View Research《MEA POS Terminal Market》：2026–2033 CAGR 8.2%"),
    "EU": (0.0740, "Grand View Europe", "Grand View Research《Europe POS Terminal Market》：2026–2033 CAGR 7.4%"),
    "US": (0.0635, "Mordor US", "Mordor Intelligence《United States POS Terminals Market》：2026–2031 CAGR 6.35%"),
    "CA": (0.0964, "Mordor Canada", "Mordor Intelligence《Canada POS Terminal Market》：2026–2031 CAGR 9.64%"),
}

# ---------------------------------------------------------------------------
# 4. 2025 国别市场规模（USD bn，第三方口径参考；仅展示，不参与排名）
#    basis: actual=第三方原文；derived=由原文推算；missing=无经核实国别来源（展示「待补」）
# ---------------------------------------------------------------------------
VALUE_2025 = {
    "CHN": (6.92, "actual", "Mordor China"),
    "IND": (13.16, "actual", "TechSci India"),
    "JPN": (7.16, "actual", "Mordor Japan"),
    "KOR": (3.40, "derived", "Mordor Korea（由 2026 年 3.63B 与 CAGR 6.88% 反推 2025）"),
    "IDN": (1.466, "derived", "Mordor SEA（2025 区域 4.96B × 印尼份额 29.55% 推算）"),
    "AUS": (5.5035, "actual", "Grand View Australia（全 POS 终端）"),
    "USA": (17.78, "actual", "Mordor US"),
    "CAN": (1.36, "actual", "Mordor Canada"),
    "BRA": (6.45, "actual", "Mordor Brazil"),
    "MEX": (1.72, "actual", "Mordor Mexico"),
    "DEU": (11.21, "actual", "Mordor Germany"),
    "FRA": (0.87, "actual", "Mordor France"),
    "ITA": (3.34, "actual", "Mordor Italy"),
    "ESP": (4.49, "derived", "Mordor Spain（由 2026 年 4.85B 与 CAGR 7.92% 反推 2025）"),
    "GBR": (2.2017, "actual", "Grand View UK（零售 POS 窄口径）"),
    "SAU": (0.2182, "actual", "Mordor Saudi"),
    "ARE": (3.38, "actual", "Mordor UAE"),
    "ZAF": (0.46773, "actual", "Reed South Africa（智能支付终端）"),
    "EGY": (0.338, "actual", "6Wresearch Egypt"),
}

# ---------------------------------------------------------------------------
# 4b. 事件驱动需求叠加（④）：一次性大事件带来的非周期性增量
#     与常态 CAGR 外推分开记账：③ 基线 + ④ 事件增量 = 本表 2027 需求
#     phasing 决定这笔增量落在 2027 的比例，其余年份在 2028-2029 释放
# ---------------------------------------------------------------------------
# 排名层面剔除的市场（不进入 TOP20 / TOP10 排名榜，但仍保留在模型与区域分配池中）
RANKING_EXCLUDE = {
    "CHN": "中国大陆，按需求方要求从需求排名中剔除（主场市场，不作为目标市场）",
}

EVENT_PHASING = {
    "none":  {"2027": 0.0, "2028": 0.0, "2029": 0.0},        # 不叠加事件增量（对照口径）
    "even":  {"2027": 1 / 3, "2028": 1 / 3, "2029": 1 / 3},   # 三年均摊（默认）
    "front": {"2027": 1.0, "2028": 0.0, "2029": 0.0},          # 全部前置到 2027
    "back":  {"2027": 1 / 6, "2028": 1 / 3, "2029": 1 / 2},   # 前低后高
}

EVENT_OVERLAY = {
    "MAR": {
        "total_units": 3_500_000,
        "window": "2027-2029",
        "phasing": "even",
        "split": {"智能 POS 机": 0.70, "行业 POS 机": 0.28, "支付音箱": 0.02},
        "grade": "④ 事件驱动增量（用户提供情报，量级口径待确认）",
        "source": "用户提供的市场情报（2026-12-26）：摩洛哥因承办 2030 世界杯，未来约 3 年需更换或新配置 350 万台以上 POS",
        "note": "公开侧佐证：Visa「Stay Cashless」2026-02 与旅游部、Attijariwafa 签署，含旅游业 SMEs 终端部署行动计划，"
                "Visa 明确将加速旅游区与大型赛事相关高流量商圈的商户设备配置；2030 世界杯相关基建投资约 1900 亿迪拉姆；"
                "MENA 对标口径下摩洛哥应达 90-100 万台电子支付终端，而 Bank Al-Maghrib 口径 2025-2026 年实际部署不足 9-12 万台。"
                "口径冲突：350 万台相当于全国存量（约 9-12 万台）的 30 倍以上，也高于摩洛哥约 250 万家小微企业数，"
                "作为硬 POS 台数不合常理，更可能是「受理点/商户触点」或含 SoftPOS/移动终端的口径，须与信息源复核。",
    },
}


def event_scenarios(rows, iso3):
    """计算叠加国家在三种节奏下的 2027 名次（全球 / 剔除北美欧洲后），用于敏感性说明。"""
    ev = EVENT_OVERLAY[iso3]
    others_all = [x["total27"] for x in rows
                  if x["iso3"] != iso3 and x["iso3"] not in RANKING_EXCLUDE]
    others_elig = [x["total27"] for x in rows
                   if x["iso3"] != iso3 and x["iso3"] not in RANKING_EXCLUDE
                   and x["region"] not in ("US", "CA", "EU")]
    base = next(x for x in rows if x["iso3"] == iso3)
    out = []
    for name, ph in EVENT_PHASING.items():
        inc27 = ev["total_units"] * ph["2027"]
        # base["total27"] 已含当前节奏的增量，先还原为纯基线再叠加本情景
        baseline = base["total27"] - base.get("event_units_2027", 0)
        new27 = baseline + inc27
        rank_all = sorted(others_all + [new27], reverse=True).index(new27) + 1
        rank_elig = sorted(others_elig + [new27], reverse=True).index(new27) + 1
        out.append({"phasing": name, "inc27": inc27, "total27": new27,
                    "rank_all": rank_all, "rank_elig": rank_elig})
    return out


# ---------------------------------------------------------------------------
# 5. 来源清单
# ---------------------------------------------------------------------------
SOURCES = [
    {"id": "S1", "name": "The Nilson Report, Issue 1319（2026-12-08）POS Terminal Manufacturer Shipments Worldwide 2025",
     "url": "https://nilsonreport.com/articles/pos-terminal-manufacturer-shipments-worldwide-2025/",
     "use": "2025 数据年 PCI 区域总量、Android / 非 Android、厂商排名"},
    {"id": "S2", "name": "The Nilson Report, Issue 1320（2026-12-22）POS Device Shipments 2025 Part 2",
     "url": "https://nilsonreport.com/articles/pos-device-shipments-2025-part-2/",
     "use": "2025 数据年非 PCI 设备、支付音箱 4.409M（97.67% APAC）、ECR/EPOS、区域份额"},
    {"id": "S3", "name": "The Nilson Report, Issue 1296（2025-11-19）POS Terminal Manufacturer Shipments 2024",
     "url": "https://nilsonreport.com/articles/pos-terminal-manufacturer-shipments-worldwide-2024/",
     "use": "2024 数据年对照（历史趋势）"},
    {"id": "S4", "name": "The Nilson Report, Issue 1297（2025-12-08）POS Device Shipments 2024 Part 2",
     "url": "https://nilsonreport.com/articles/pos-device-shipments-2024-part-2/",
     "use": "2024 数据年非 PCI 对照"},
    {"id": "S5", "name": "The Nilson Report, Issue 1274（2024-11-19）POS Terminal Manufacturer Shipments",
     "url": "https://nilsonreport.com/articles/pos-terminal-manufacturer-shipments-worldwide/",
     "use": "2023 数据年对照"},
    {"id": "S6", "name": "The Nilson Report, Issue 1275（2024-12-03）POS Devices in 2023 Part 2",
     "url": "https://nilsonreport.com/articles/pos-devices-in-2023-part-2/",
     "use": "2023 数据年非 PCI 对照（支付音箱历史口径不连续）"},
    {"id": "S7", "name": "World Bank Open Data API（2024 GDP / 人口，2026-12-26 取数）",
     "url": "https://api.worldbank.org/v2/country/{iso3}/indicator/NY.GDP.MKTP.CD?date=2024&format=json",
     "use": "国别分配权重 GDP^0.6 × 人口^0.4（③ 输入）"},
    {"id": "S8", "name": "Mordor Intelligence, Point-of-Sale Terminal Market（全球）",
     "url": "https://www.mordorintelligence.com/industry-reports/point-of-sale-terminal-market",
     "use": "全球 2026 USD 130.61B → 2031 USD 197.14B，CAGR 8.58%；APAC 最大、南美最快"},
    {"id": "S9", "name": "Mordor Intelligence, Asia Pacific POS Terminal Market",
     "url": "https://www.mordorintelligence.com/industry-reports/asia-pacific-pos-terminal-market",
     "use": "APAC 区域兜底 CAGR 8.4%（2025–2030）"},
    {"id": "S10", "name": "Grand View Research, Middle East Africa Point-of-Sale Terminal Market",
     "url": "https://www.grandviewresearch.com/horizon/outlook/point-of-sale-terminal-market/mea",
     "use": "MEA 区域兜底 CAGR 8.2%（2026–2033）"},
    {"id": "S11", "name": "Grand View Research, Europe Point-of-Sale Terminal Market",
     "url": "https://www.grandviewresearch.com/horizon/outlook/point-of-sale-terminal-market/europe",
     "use": "欧洲区域兜底 CAGR 7.4%（2026–2033，价值口径）"},
    {"id": "S12", "name": "Mordor Intelligence, South America POS Terminal Market",
     "url": "https://www.mordorintelligence.com/industry-reports/south-america-pos-terminal-market",
     "use": "LAC 区域兜底 CAGR 6.2%；巴西 2025 区域份额 34.72%；阿根廷 CAGR 7.1%"},
    {"id": "S13", "name": "Mordor Intelligence, Southeast Asia POS Terminal Market",
     "url": "https://www.mordorintelligence.com/industry-reports/southeast-asia-pos-terminal-market",
     "use": "东南亚 2025 USD 4.96B → 2031 11.8B，CAGR 15.55%；印尼份额 29.55%、CAGR 16.05%"},
    {"id": "S14", "name": "Mordor Intelligence, Europe POS Terminal Market（数量口径）",
     "url": "https://www.mordorintelligence.com/industry-reports/europe-pos-terminal-market",
     "use": "欧洲 2025 23.62M units → 2031 47.98M，CAGR 12.55%（数量口径，仅参考，未用于本表 CAGR）"},
    {"id": "S15", "name": "Mordor Intelligence, China POS Terminals Market",
     "url": "https://www.mordorintelligence.com/industry-reports/china-pos-terminal-market",
     "use": "中国 2025 USD 6.92B → 2031 9.37B，CAGR 5.17%"},
    {"id": "S16", "name": "Mordor Intelligence, Japan POS Terminals Market",
     "url": "https://www.mordorintelligence.com/industry-reports/japan-pos-terminals-market",
     "use": "日本 2025 USD 7.16B → 2031 8.82B，CAGR 3.00%"},
    {"id": "S17", "name": "Mordor Intelligence, South Korea POS Terminals Market",
     "url": "https://www.mordorintelligence.com/industry-reports/south-korea-pos-terminal-market",
     "use": "韩国 2026 USD 3.63B → 2031 5.07B，CAGR 6.88%"},
    {"id": "S18", "name": "TechSci Research, India POS Terminal Market",
     "url": "https://www.techsciresearch.com/report/india-pos-terminal-market/19412.html",
     "use": "印度 2025 USD 13.16B → 2031 24.68B，CAGR 10.88%"},
    {"id": "S19", "name": "Mordor Intelligence, Germany POS Terminal Market",
     "url": "https://www.mordorintelligence.com/industry-reports/germany-pos-terminal-market",
     "use": "德国 2025 USD 11.21B → 2031 16.57B，CAGR 6.52%"},
    {"id": "S20", "name": "Mordor Intelligence, Italy POS Terminals Market",
     "url": "https://www.mordorintelligence.com/industry-reports/italy-pos-terminals-market",
     "use": "意大利 2025 USD 3.34B → 2031 4.76B，CAGR 5.69%"},
    {"id": "S21", "name": "Mordor Intelligence, Spain POS Terminals Market",
     "url": "https://www.mordorintelligence.com/industry-reports/spain-pos-terminals-market",
     "use": "西班牙 2026 USD 4.85B → 2031 7.09B，CAGR 7.92%；2025 由 2026 与 CAGR 反推"},
    {"id": "S22", "name": "Mordor Intelligence, France POS Terminal Market",
     "url": "https://www.mordorintelligence.com/industry-reports/france-pos-terminal-market",
     "use": "法国 2025 USD 0.87B → 2031 1.29B，CAGR 6.76%"},
    {"id": "S23", "name": "Mordor Intelligence, Brazil POS Terminal Market",
     "url": "https://www.mordorintelligence.com/industry-reports/brazil-pos-terminal-market",
     "use": "巴西 2025 USD 6.45B → 2031 9.16B，CAGR 6.02%"},
    {"id": "S24", "name": "Mordor Intelligence, Mexico POS Terminals Market",
     "url": "https://www.mordorintelligence.com/industry-reports/mexico-pos-terminals-market",
     "use": "墨西哥 2025 USD 1.72B → 2031 2.81B，CAGR 8.37%"},
    {"id": "S25", "name": "Mordor Intelligence, United States POS Terminals Market",
     "url": "https://www.mordorintelligence.com/industry-reports/united-states-pos-terminals-market",
     "use": "美国 2025 USD 17.78B → 2031 25.98B，CAGR 6.35%"},
    {"id": "S26", "name": "Mordor Intelligence, Canada POS Terminal Market",
     "url": "https://www.mordorintelligence.com/industry-reports/canada-pos-terminal-market",
     "use": "加拿大 2025 USD 1.36B → 2031 2.36B，CAGR 9.64%"},
    {"id": "S27", "name": "Mordor Intelligence, Saudi Arabia POS Terminal Market",
     "url": "https://www.mordorintelligence.com/industry-reports/saudi-arabia-pos-terminal-market",
     "use": "沙特 2025 USD 218.20M → 2031 269.38M，CAGR 3.44%"},
    {"id": "S28", "name": "Mordor Intelligence, UAE POS Terminal Market",
     "url": "https://www.mordorintelligence.com/industry-reports/uae-pos-terminal-market",
     "use": "阿联酋 2025 USD 3.38B → 2031 5.11B，CAGR 7.12%"},
    {"id": "S29", "name": "Grand View Research, Australia POS Terminal Market",
     "url": "https://www.grandviewresearch.com/horizon/outlook/point-of-sale-terminal-market/australia",
     "use": "澳大利亚 2025 USD 5,503.5M → 2033 12,308.1M，CAGR 10.5%（全 POS 终端口径）；另有移动 POS 口径 2,344.7M / 12.7%"},
    {"id": "S30", "name": "Grand View Research, UK Retail POS Terminals Market",
     "url": "https://www.grandviewresearch.com/horizon/outlook/retail-point-of-sale-terminals-market/uk",
     "use": "英国 2025 USD 2,201.7M → 2033 3,852.4M，2026–2033 CAGR 7.2%（零售 POS 窄口径）"},
    {"id": "S31", "name": "Reed Intelligence, South Africa Smart Payment Terminal Market",
     "url": "https://reedintelligence.com/insights/smart-payment-terminal-market/south-africa",
     "use": "南非 2025 USD 467.73M → 2034 1,225.34M，2026–2034 CAGR 11.29%（智能支付终端窄口径）"},
    {"id": "S32", "name": "6Wresearch, Nigeria POS Terminal Market",
     "url": "https://6wresearch.com/industry-report/nigeria-pos-terminal-market-2020-2026",
     "use": "尼日利亚 2025–2031 CAGR 17%"},
    {"id": "S33", "name": "6Wresearch, Egypt Point of Sale Terminals Market",
     "url": "https://www.6wresearch.com/industry-report/egypt-point-of-sale-terminals-market-outlook",
     "use": "埃及 2025 USD 338M，2026–2032 CAGR 5.0%"},
    {"id": "S34", "name": "IndexBox, Turkey POS Machine Market",
     "url": "https://indexbox.io/store/turkey-pos-machine-market-analysis-forecast-size-trends-and-insights",
     "use": "土耳其 2025 存量约 420–480 万台，2026–2035 销量 CAGR 4–6%，取中值 5.0%（同站另一《Turkey Point-of-Sale (POS) Systems Market》页面称 2026 存量 150–200 万台、价值 CAGR 8–10% / 销量 6–8%，两页口径冲突，见方法局限）"},
    {"id": "S35", "name": "WIN Market Research, Global Payment Sound Box Market Report 2025",
     "url": "https://winmarketresearch.com/home/goods/detail/id/4052423.html",
     "use": "第三方支付音箱全市场参考：2024 USD 1,371M（与 Nilson 4.409M 台/97.67% APAC 口径不同，仅作背景）"},
    {"id": "S36", "name": "Mordor Intelligence, Smart POS Terminal Market（全球，页面更新 2026-12-08）",
     "url": "https://www.mordorintelligence.com/industry-reports/smart-pos-terminal-market",
     "use": "全球智能 POS 终端 2027 USD 8.62B（2026 7.86B → 2032 12.17B，CAGR 7.14%）；亚太为最大市场（2026 价值占比 27.97%），非洲增速最快（CAGR 7.76%）；便携手持占 2026 价值 55.43%；中小商户占 62.56%"},
    {"id": "S37", "name": "PMR, Payment Sound Box Market（2026-2032）",
     "url": "https://pmarketresearch.com/hc?p=55532",
     "use": "支付音箱 2027 USD 1,229.04M（2025 850M、2026 1,007.8M，2027 同比 +21.95%；2032 2,966.67M，CAGR 19.55%）；2025 区域值 亚太 548.2M / 拉美 180.8M / 中东非洲 68.9M / 欧洲 34.8M / 北美 17.3M；QR 支付接口占 80.9%、4G/LTE 占 61.5%"},
    {"id": "S38", "name": "PMR, QR Code Payment Speaker Market（2026-2032）",
     "url": "https://pmarketresearch.com/hc/qr-code-payment-speaker-market",
     "use": "QR 支付音箱窄口径：2025 USD 320M、2026 USD 352.28M，CAGR 13.5%（2025-2032）；亚太 2025 价值 240.5M，为最大区域"},
    {"id": "S39", "name": "QYResearch, Global Payment Sound Box Market Research Report 2026（2026-2032）",
     "url": "https://www.qyresearch.com/reports/6233635/payment-sound-box",
     "use": "支付音箱 2026 USD 1,492M → 2032 USD 2,080M，CAGR 5.7%（2025 为 1,419M）；2024 全球销量约 85,699 千台、均价约 USD 16/台（可与 Nilson 4.409M 台台数口径对照）"},
    {"id": "S40", "name": "Data Insights Market, QR Code Payment Speaker Market Size, CAGR & Forecast 2034",
     "url": "https://www.datainsightsmarket.com/reports/qr-code-payment-speaker-406917",
     "use": "口径最宽的一档：2025 USD 2.40B → 2027 USD 3.549B，CAGR 21.6%（2026-2034）；仅作区间上界参考"},
    {"id": "S41", "name": "中磁 SZZCS《2027 Global POS Market Forecast》（引用 Grand View Research / Mordor 口径）",
     "url": "https://www.szzcs.com/blog/global-pos-market-forecast-2027.html",
     "use": "全球 POS 终端市场 2027 约 USD 142–144B（Grand View 2026 133.3B + 7.8%；Mordor 2026 130.61B + 8.58% 复算）；第三方聚合页，分级 C，仅作背景，不参与排名"},
    {"id": "S42", "name": "Morocco World News（2026-02，转 Bank Al-Maghrib）Stay Cashless 启动",
     "url": "https://www.moroccoworldnews.com?p=279409/",
     "use": "摩洛哥官方存量：全国仅 94,387 台 POS 终端，集中在卡萨布兰卡、拉巴特、马拉喀什；旅游部与 Attijariwafa、Visa 签署「Stay Cashless」，行动计划含旅游业 SMEs 终端部署"},
    {"id": "S43", "name": "HESPRESS（2025）Morocco small businesses prefer digital payments",
     "url": "https://en.hespress.com/125344-125344.html",
     "use": "摩洛哥约 250 万家小微企业对应约 8 万台支付终端；现金仍占约 63% 商业交易；2030 世界杯与高铁/场馆配套进度"},
    {"id": "S44", "name": "TKpay（2026）Digitizing Moroccan Commerce",
     "url": "https://tkpay.ma/en/about",
     "use": "MENA 对标口径：摩洛哥应拥有 90-100 万台电子支付终端，2025 年实际部署不足 9 万台；SWAM 全国即时支付交换系统"},
    {"id": "S45", "name": "7News Morocco（2026-02）Visa expands digital payments in Morocco",
     "url": "https://en.7news.ma/visa-expands-digital-payments-in-morocco-to-cope-with-millions-of-expected-tourists",
     "use": "Visa「Stay Cashless」将加速旅游区与大型赛事相关高流量商圈的商户设备配置，为 2030 世界杯数年百万游客做准备；2025 年接待 1,980 万游客"},
    {"id": "S46", "name": "Nouvelles Maroc（2026，转 Bank Al-Maghrib 支付系统年报）",
     "url": "https://nouvelles.ma/en/article/digitale-betalingen-stijgen-sterk-in-marokko-maar-contant-geld-behoudt-ijzeren-greep-op-consumentengewoonten",
     "use": "2025 年 POS 刷卡 1.845 亿笔（+20%）、POS 交易额约 590 亿迪拉姆；卡类交易约三分之二仍为 ATM 取现；2025 年装机终端数同比下降 14% 而交易笔数上升 20%"},
    {"id": "S47", "name": "Bird & Bird（2025）Maroc : préparatifs de la Coupe du Monde 2030",
     "url": "https://twobirds.com/fr/insights/2025/global/maroc-preparatifs-de-la-coupe-du-monde-2030",
     "use": "2030 世界杯相关投资需求超 500 亿迪拉姆（体育、交通、酒店、城市化）；至 2030 年新增 150 余家酒店；铁路公开招标 168 列列车"},
    {"id": "S48", "name": "中国驻摩洛哥王国大使馆经济商务处（2026-04，转 IMF 专题报告）",
     "url": "https://ma.mofcom.gov.cn/jmxw/art/2026/art_4560e81eea234fca85dff2d176b281e9.html",
     "use": "摩洛哥 2024-2030 基建投资约相当于 2024 年 GDP 的 11.9%（铁路 6.0%、机场 2.4%、场馆 2.2%）；预计 2030 年实际 GDP 较无投资情景高约 2%"},
]

# ---------------------------------------------------------------------------
# 5b. 2027 年全球/区域口径对照（第三方预测，背景列；不参与国别排名）
# ---------------------------------------------------------------------------
GLOBAL_2027_REF = [
    ("全球 POS 终端市场（全口径，含硬件/软件/服务）",
     "约 USD 142–144B",
     "Grand View 2026 USD 133.3B + 7.8%；Mordor 2026 USD 130.61B + 8.58% 复算（③）",
     "S8 / S41"),
    ("全球智能 POS 终端市场", "2027 USD 8.62B",
     "Mordor：2026 USD 7.86B → 2032 USD 12.17B，CAGR 7.14%（2027-2032）",
     "S36"),
    ("全球支付音箱市场（宽口径）", "2027 USD 1,229M",
     "PMR：2025 USD 850M → 2032 USD 2,966.67M，CAGR 19.55%",
     "S37"),
    ("全球支付音箱市场（窄口径：QR 支付音箱）", "2027 约 USD 405M（③ 推算）",
     "PMR：2025 USD 320M、2026 USD 352.28M，CAGR 13.5%",
     "S38"),
    ("全球支付音箱市场（QYResearch 口径）", "2027 约 USD 1,585M（③ 推算）",
     "QYResearch：2025 USD 1,419M，CAGR 5.7%（2026-2032）",
     "S39"),
    ("全球支付音箱市场（最宽口径）", "2027 USD 3,549M",
     "Data Insights Market：2025 USD 2.40B → 2027 USD 3.549B，CAGR 21.6%",
     "S40"),
    ("支付音箱台数交叉校验", "2024 全球约 8,569.9 万台，均价约 USD 16/台",
     "QYResearch 原文；约为 Nilson 2025 数据年 4.409M 台（4 家厂商口径）的 1.9 倍量级",
     "S39 / S2"),
]

# ---------------------------------------------------------------------------
# 6. 计算模型
# ---------------------------------------------------------------------------
def load_worldbank():
    raw = json.loads(WB_FILE.read_text(encoding="utf-8"))
    return raw["gdp"], raw["pop"]


def turkey_sensitivity(gdp, pop, region_smart, region_industry, region_sound, eligible):
    """土耳其区域归属敏感性：按欧洲口径（本表主口径）vs 按中东非洲口径复算（③）。

    土耳其跨欧亚，Nilson 公开文未单列其区域归属，本表主口径按地理归入欧洲并剔除；
    本函数复算「若归入中东非洲」情形下的测算台数及其在非剔除国家中的位次。
    """
    def alloc(countries):
        base = {c: (gdp[c] ** 0.6) * (pop[c] ** 0.4) for c in countries}
        base_sum = sum(base.values())
        snd = {c: base[c] * SOUNDBOX_MATURE_DISCOUNT.get(c, 1.0) for c in countries}
        snd_sum = sum(snd.values())
        return ({c: 0.95 * base[c] / base_sum for c in countries},
                {c: 0.95 * snd[c] / snd_sum for c in countries})

    g = CAGR_COUNTRY["TUR"][0]
    out = {}
    for label, rkey, pool in (("EU", "EU", list(REGION_COUNTRIES["EU"])),
                              ("MEA", "MEA", list(REGION_COUNTRIES["MEA"]) + ["TUR"])):
        w, ws = alloc(pool)
        smart25 = region_smart[rkey] * w["TUR"]
        ind25 = region_industry[rkey] * w["TUR"]
        sound25 = region_sound[rkey] * ws["TUR"]
        total25 = smart25 + ind25 + sound25
        out[label] = {
            "total25": total25,
            "total27": total25 * (1 + g) ** 2,
            "smart27": smart25 * (1 + g) ** 2,
            "ind27": ind25 * (1 + g) ** 2,
            "sound27": sound25 * (1 + g) ** 2,
        }

    # 若土耳其归入中东非洲，在「非北美非欧洲」国家中的位次（其余国家沿用主模型结果）
    others = [x["total27"] for x in eligible if x["iso3"] != "TUR"]
    pool = sorted(others + [out["MEA"]["total27"]], reverse=True)
    out["MEA"]["rank_among_eligible"] = pool.index(out["MEA"]["total27"]) + 1
    # 插入第 r 位后，原 TOP10 中唯一被挤出的是原第 10 位（不是原第 r 位）
    out["MEA"]["displaces"] = eligible[9]["country"] \
        if out["MEA"]["rank_among_eligible"] <= 10 else None
    return out


def compute_model():
    gdp, pop = load_worldbank()

    # 6.1 区域品类控制数（台）
    ecr_share_total = sum(v["ecr_share"] for v in NILSON_REGIONS.values())
    region_smart = {}
    region_industry = {}
    region_sound = {}
    for r, v in NILSON_REGIONS.items():
        region_smart[r] = v["android"]
        # 将 ECR/EPOS 区域份额归一化到 1，避免四舍五入造成总量偏差
        region_industry[r] = v["non_android"] + GLOBAL_ECR_EPOS * (v["ecr_share"] / ecr_share_total)
        if r == "APAC":
            region_sound[r] = GLOBAL_SOUNDBOX * v["sound_share"]
        else:
            region_sound[r] = GLOBAL_SOUNDBOX * (1 - 0.9767) * SOUNDBOX_RESIDUAL_SPLIT[r]
    # 非 APAC 的 2.33% 拆分比例校验
    assert abs(sum(SOUNDBOX_RESIDUAL_SPLIT.values()) - 1.0) < 1e-9

    # 6.2 国别市场规模：仅展示有第三方来源（含可复算的推算值）的 2025 基数；
    #     无经核实来源的国别在 Excel / Markdown 中一律标「待补」，不用区域中位值回填。
    rows = []
    for r, cs in REGION_COUNTRIES.items():
        cov = 1.0 if r in ("US", "CA") else 0.95  # US/CA 单国区域 100% 分配
        base = {c: (gdp[c] ** 0.6) * (pop[c] ** 0.4) for c in cs}
        base_sum = sum(base.values())
        snd_weight = {c: base[c] * SOUNDBOX_MATURE_DISCOUNT.get(c, 1.0) for c in cs}
        snd_sum = sum(snd_weight.values())
        for c in cs:
            w = cov * base[c] / base_sum
            ws = cov * snd_weight[c] / snd_sum

            if c in CAGR_COUNTRY:
                g, cagr_src, cagr_note = CAGR_COUNTRY[c]
                cagr_is_country = True
            else:
                g, cagr_src, cagr_note = REGION_CAGR[r]
                cagr_is_country = False

            if c in VALUE_2025:
                val25, val_basis, val_src = VALUE_2025[c]
            else:
                val25 = None
                val_basis = "missing"
                val_src = "待补：暂无经核实的国别第三方市场规模"

            sound25 = region_sound[r] * ws
            smart25 = region_smart[r] * w
            ind25 = region_industry[r] * w

            smart27 = smart25 * (1 + g) ** 2
            ind27 = ind25 * (1 + g) ** 2
            sound27 = sound25 * (1 + SOUNDBOX_CAGR) ** 2  # 全球支付音箱参考 CAGR 5.7%（WIN Market 2024–2031）

            total25 = smart25 + ind25 + sound25
            total27 = smart27 + ind27 + sound27
            val27 = val25 * (1 + g) ** 2 if val25 is not None else None

            # ④ 事件驱动需求叠加：一次性大事件带来的非周期性增量（不来自常态 CAGR 外推）
            ev = EVENT_OVERLAY.get(c)
            event_units = 0
            if ev:
                event_units = ev["total_units"] * EVENT_PHASING[ev["phasing"]]["2027"]
                smart27 += event_units * ev["split"]["智能 POS 机"]
                ind27 += event_units * ev["split"]["行业 POS 机"]
                sound27 += event_units * ev["split"]["支付音箱"]
                total27 = smart27 + ind27 + sound27

            # 主/次品类：按 2027 台数排序；支付音箱在 APAC 重点市场另行标注
            cats = [("智能 POS 机", smart27), ("行业 POS 机", ind27), ("支付音箱", sound27)]
            cats.sort(key=lambda t: t[1], reverse=True)
            primary = cats[0][0]
            secondary = cats[1][0]
            sound_rank = None  # 后面统一排名

            rows.append({
                "iso3": c,
                "country": NAME_ZH[c],
                "region": r,
                "region_zh": REGION_ZH[r],
                "weight": w,
                "sound_weight": ws,
                "gdp_2024": gdp[c],
                "pop_2024": pop[c],
                "cagr": g,
                "cagr_pct": g * 100,
                "cagr_src": cagr_src,
                "cagr_note": cagr_note,
                "cagr_is_country": cagr_is_country,
                "smart25": smart25, "ind25": ind25, "sound25": sound25,
                "smart27": smart27, "ind27": ind27, "sound27": sound27,
                "total25": total25, "total27": total27,
                "val25": val25, "val27": val27,
                "val_basis": val_basis, "val_src": val_src,
                "val_actual": val_basis == "actual",
                "primary": primary, "secondary": secondary,
                "event_units_2027": event_units,
                "event_total_units": (ev["total_units"] if ev else 0),
                "event_window": (ev["window"] if ev else None),
                "event_phasing": (ev["phasing"] if ev else None),
                "event_grade": (ev["grade"] if ev else None),
                "event_source": (ev["source"] if ev else None),
                "event_note": (ev["note"] if ev else None),
            })

    # 6.3 支付音箱全球排名
    by_sound = sorted(rows, key=lambda x: x["sound27"], reverse=True)
    for i, x in enumerate(by_sound, 1):
        x["sound_rank"] = i

    # 6.4 按 2027 三类合计台数排名（市场规模仅用于同台数时的次序稳定性，缺失按 0）
    rows.sort(key=lambda x: (-x["total27"], -(x["val27"] or 0), x["iso3"]))
    # 排名宇宙：先剔除指定市场（如中国大陆），再在剩余国家中排位
    rank_pool = [x for x in rows if x["iso3"] not in RANKING_EXCLUDE]
    for i, x in enumerate(rank_pool, 1):
        x["rank"] = i
    for x in rows:
        if x["iso3"] in RANKING_EXCLUDE:
            x["rank"] = None
            x["rank_excluded"] = True
            x["rank_exclude_label"] = RANKING_EXCLUDE[x["iso3"]]
        else:
            x["rank_excluded"] = False

    top20 = rank_pool[:20]
    # TOP10：剔除北美（US, CA）、欧洲（EU，含土耳其、俄罗斯）与排名剔除市场
    eligible = [x for x in rank_pool if x["region"] not in ("US", "CA", "EU")]
    top10 = eligible[:10]
    for i, x in enumerate(top10, 1):
        x["top10_rank"] = i

    # 6.5 产品归属文本（类别严格限定为三类）
    for x in rows:
        x["excluded"] = x["region"] in ("US", "CA", "EU") or x.get("rank_excluded")
        x["exclude_label"] = (
            "中国大陆，剔除" if x.get("rank_excluded") else
            "北美，剔除" if x["region"] in ("US", "CA") else
            "欧洲，剔除" if x["region"] == "EU" else "不剔除"
        )
        if x["sound_rank"] <= 3:
            snd_txt = f"支付音箱（重点，全球第{x['sound_rank']}）"
        elif x["region"] == "APAC" and x["sound_rank"] <= 10:
            snd_txt = f"支付音箱（关注，全球第{x['sound_rank']}）"
        else:
            snd_txt = None
        parts = [f"{x['primary']}（主）", f"{x['secondary']}（次）"]
        if snd_txt:
            parts.append(snd_txt)
        x["attribution"] = " / ".join(parts)
        x["sound_flag"] = (
            "重点" if x["sound_rank"] <= 3 else
            "关注" if x["region"] == "APAC" and x["sound_rank"] <= 10 else "—"
        )

    # 6.6 TOP10 资格文本（用于 Sheet1）
    top10_map = {x["iso3"]: x["top10_rank"] for x in top10}
    for x in rows:
        if x.get("rank_excluded"):
            x["top10_status"] = "否（中国大陆，剔除）"
        elif x["excluded"]:
            x["top10_status"] = "否（" + ("北美" if x["region"] in ("US", "CA") else "欧洲") + "，剔除）"
        elif x["iso3"] in top10_map:
            x["top10_status"] = f"★ TOP10 第{top10_map[x['iso3']]}位"
        else:
            # 候补名次（按非剔除国家顺序）
            idx = [e["iso3"] for e in eligible].index(x["iso3"]) + 1
            x["top10_status"] = f"候补（第{idx}位）"

    # 6.7 覆盖校验
    coverage = {
        "smart25_allocated": sum(x["smart25"] for x in rows),
        "industry25_allocated": sum(x["ind25"] for x in rows),
        "sound25_allocated": sum(x["sound25"] for x in rows),
        "smart25_global": sum(v["android"] for v in NILSON_REGIONS.values()),
        "industry25_global": sum(region_industry.values()),
        "sound25_global": GLOBAL_SOUNDBOX,
        "non_android_region_sum": sum(v["non_android"] for v in NILSON_REGIONS.values()),
        "non_android_table": GLOBAL_NON_ANDROID_TABLE,
        "non_android_diff": sum(v["non_android"] for v in NILSON_REGIONS.values()) - GLOBAL_NON_ANDROID_TABLE,
        "smart25_coverage_pct": sum(x["smart25"] for x in rows) / sum(v["android"] for v in NILSON_REGIONS.values()) * 100,
        "industry25_coverage_pct": sum(x["ind25"] for x in rows) / sum(region_industry.values()) * 100,
        "sound25_coverage_pct": sum(x["sound25"] for x in rows) / GLOBAL_SOUNDBOX * 100,
        "top20_share_total27_pct": sum(x["total27"] for x in top20) / sum(x["total27"] for x in rows) * 100,
        "top10_share_total27_pct": sum(x["total27"] for x in top10) / sum(x["total27"] for x in rows) * 100,
    }

    # 6.7b 土耳其区域归属敏感性（③）
    tur = turkey_sensitivity(gdp, pop, region_smart, region_industry, region_sound, eligible)
    coverage["turkey_eu_total27"] = tur["EU"]["total27"]
    coverage["turkey_mea_total27"] = tur["MEA"]["total27"]
    coverage["turkey_mea_rank_among_eligible"] = tur["MEA"]["rank_among_eligible"]
    coverage["turkey_mea_displaces"] = tur["MEA"]["displaces"]

    # 6.7c 事件驱动叠加（④）
    if EVENT_OVERLAY:
        iso_ev = list(EVENT_OVERLAY.keys())[0]
        ev_row = next(x for x in rows if x["iso3"] == iso_ev)
        coverage["event_country"] = ev_row["country"]
        coverage["event_total_units"] = EVENT_OVERLAY[iso_ev]["total_units"]
        coverage["event_units_2027"] = ev_row["event_units_2027"]
        coverage["event_base_2027"] = ev_row["total27"] - ev_row["event_units_2027"]
        coverage["event_scenarios"] = event_scenarios(rows, iso_ev)

    meta = {
        "title": "2027 年全球智能 POS 机 / 行业 POS 机 / 支付音箱需求 TOP20 国家/地区",
        "ref_date": REF_DATE,
        "base_year": 2025,
        "target_year": 2027,
        "units": {"smart25": "台", "ind25": "台", "sound25": "台", "smart27": "台", "ind27": "台",
                  "sound27": "台", "total25": "台", "total27": "台", "val25": "十亿美元", "val27": "十亿美元"},
        "ranking_metric": "2027 年三类合计需求测算台数，降序；Excel 展示单位为万台",
        "exclusion_rule": (
            "排名宇宙先剔除中国大陆（按需求方要求剔除，主场市场）；"
            "北美=美国、加拿大；欧洲=尼尔森欧洲区（含俄罗斯、土耳其；土耳其按跨欧亚地理口径暂归欧洲）。"
            "剔除后按同一台数排序取前 10 名为重点攻坚国家。"
            f"土耳其敏感性：若改按中东非洲口径复算，2027 测算约 {coverage['turkey_mea_total27']/10000:.0f} 万台，"
            f"在非剔除国家中列第 {coverage['turkey_mea_rank_among_eligible']} 位"
            + (f"，将替换第 10 位（{coverage['turkey_mea_displaces']}）进入 TOP10。" if coverage["turkey_mea_rank_among_eligible"] <= 10 else "，仍不进 TOP10。")
        ),
        "method": [
            "基期控制数：The Nilson Report Issue 1319 / 1320（2025 数据年）区域实际出货量。",
            "智能 POS = PCI Android 终端；行业 POS = 非 Android PCI 终端 + ECR/EPOS（非 PCI 3.55%）；支付音箱 = Nilson 非 PCI payment soundbox（4 家报告厂商，4.409M 台）。",
            "国别分配：区域内权重 = GDP^0.6 × 人口^0.4（World Bank 2024）；APAC/LAC/MEA/EU 将区域总量 95% 分给 46 个候选国，其余 5% 视为未列名国家；US/CA 为单国区域，100% 分配。",
            "2027 台数 = 2025 台数 × (1 + CAGR)^2；CAGR 优先采用国别第三方 2026–2031 预测，缺失时用区域兜底；假设 ASP 不变，即价值 CAGR 近似作为量增速。",
            "支付音箱全球按 Win Market Research 2024–2031 约 5.7% 参考 CAGR 外推；Nilson 口径仅 4 家厂商，与第三方全市场价值口径不可直接比较。",
            "2025 国别市场规模仅采用有第三方来源或可按原文复算的数值；无来源的国别一律标「待补」，不做插值或均值回填，且不参与排名。",
            "国家/地区级全部数字均为本机构测算 ③，不是 Nilson 原文披露；只能用于排序与方向判断。",
            "2027 年全球与区域口径对照（全球 POS / 智能 POS / 支付音箱）取自第三方机构预测，仅作背景，不参与国别排名；详见 Excel 说明区「2027 年全球与区域预测口径对照」。",
            f"土耳其区域归属敏感性：主口径按欧洲剔除（2027 测算 {coverage['turkey_eu_total27']/10000:.2f} 万台）；"
            f"若按中东非洲口径复算约 {coverage['turkey_mea_total27']/10000:.0f} 万台、列非剔除国家第 "
            f"{coverage['turkey_mea_rank_among_eligible']} 位，模型已自动算出该敏感性数值。",
        ],
        "sources": SOURCES,
    }

    # 6.8 TOP10 策略文本（定性建议，非模型输出）
    strategy = {
        "CHN": {
            "combo": "行业 POS 机（非 Android / ECR-EPOS）+ 支付音箱；智能 POS 机守存量客户",
            "reason": "全球最大单一市场，2027 三类合计约 32.5M 台；支付音箱全球第 1；但价格战最激烈、渠道集中。",
        },
        "IND": {
            "combo": "行业 POS 机 + 智能 POS 机 + 支付音箱（三品类并行）",
            "reason": "人口与商户基数最大，CAGR 10.88%；三类测算需求均居全球前列；支付音箱全球第 2。",
        },
        "BRA": {
            "combo": "智能 POS 机主攻；行业 POS 机补充",
            "reason": "拉美最大市场，2027 约 9.2M 台；智能 POS 占 74%；CAGR 6.02%。",
        },
        "MEX": {
            "combo": "智能 POS 机主攻；行业 POS 机补充",
            "reason": "拉美第二大市场，CAGR 8.37%；智能 POS 占 74%；移动/便携机型增速更快。",
        },
        "JPN": {
            "combo": "行业 POS 机 / ECR-EPOS + 智能 POS 机；支付音箱关注",
            "reason": "成熟市场，行业 POS 存量大；CAGR 3.00%；认证、语言与本地服务壁垒高。",
        },
        "IDN": {
            "combo": "行业 POS 机 + 智能 POS 机 + 支付音箱",
            "reason": "东南亚最大市场，CAGR 16.05%；支付音箱全球第 3；群岛物流与售后成本高。",
        },
        "NGA": {
            "combo": "智能 POS 机（入门 / 离线 / 低 ASP）主攻；行业 POS 机补充",
            "reason": "非洲人口第一，CAGR 17%；智能 POS 占 73%；外汇、合规与渠道风险高。",
        },
        "SAU": {
            "combo": "智能 POS 机主攻；行业 POS 机补充；关注本地认证与代理",
            "reason": "海湾高收入市场，2027 测算 3.9M 台；CAGR 3.44%（国别价值口径）；本地化要求高。",
        },
        "EGY": {
            "combo": "智能 POS 机主攻；行业 POS 机补充",
            "reason": "北非人口大国，2027 测算 3.2M 台；CAGR 5.0%（6Wresearch）；智能 POS 占 73%。",
        },
        "ZAF": {
            "combo": "智能 POS 机主攻；行业 POS 机补充",
            "reason": "非洲成熟市场，CAGR 11.29%；智能 POS 占 73%；银行/收单集中度高。",
        },
        "MAR": {
            "combo": "智能 POS 机主攻（Android/NFC + 支付音箱）；行业 POS 机配套酒店、交通、场馆",
            "reason": "2030 世界杯（与西班牙、葡萄牙共同主办）驱动的全国性终端换新与新增覆盖；"
                      "Visa「Stay Cashless」含旅游业 SMEs 终端部署行动计划；官方存量仅约 9-12 万台、渗透率低，"
                      "空间大但基数小；④ 事件增量 350 万台的量级口径待与信息源复核。",
        },
    }
    for x in top10:
        s = strategy.get(x["iso3"], {})
        x["strategy_combo"] = s.get("combo", "待补")
        x["strategy_reason"] = s.get("reason", "待补")

    return {"meta": meta, "rows": rows, "top20": top20, "top10": top10,
            "coverage": coverage, "region_headline": {
                "smart25_global": coverage["smart25_global"],
                "industry25_global": coverage["industry25_global"],
                "sound25_global": coverage["sound25_global"],
                "non_android_diff": coverage["non_android_diff"],
            }}


# ---------------------------------------------------------------------------
# 7. Excel 样式与写入
# ---------------------------------------------------------------------------
NAVY = "17365D"
BLUE = "2F5597"
LIGHT_BLUE = "DCE6F1"
PALE_BLUE = "EEF3FA"
GOLD = "FFD966"
PALE_GOLD = "FFF2CC"
GRAY = "F2F2F2"
DARK_GRAY = "595959"
GREEN = "E2EFDA"
RED = "FCE4D6"
WHITE = "FFFFFF"

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

FONT_NAME = "Microsoft YaHei"


def font(size=10, bold=False, color="000000", italic=False):
    return Font(name=FONT_NAME, size=size, bold=bold, color=color, italic=italic)


def fill(color):
    return PatternFill("solid", fgColor=color)


def center(wrap=True):
    return Alignment(horizontal="center", vertical="center", wrap_text=wrap)


def left(wrap=True):
    return Alignment(horizontal="left", vertical="center", wrap_text=wrap)


def style_header(ws, row, ncols, height=42):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = font(10, True, WHITE)
        cell.fill = fill(NAVY)
        cell.alignment = center()
        cell.border = BORDER
    ws.row_dimensions[row].height = height


def title_block(ws, ncols, title, subtitle, legend):
    last_col = get_column_letter(ncols)
    ws.merge_cells(f"A1:{last_col}1")
    ws["A1"] = title
    ws["A1"].font = font(17, True, WHITE)
    ws["A1"].fill = fill(NAVY)
    ws["A1"].alignment = center(False)
    ws.row_dimensions[1].height = 42

    ws.merge_cells(f"A2:{last_col}2")
    ws["A2"] = subtitle
    ws["A2"].font = font(10, False, "333333")
    ws["A2"].fill = fill(LIGHT_BLUE)
    ws["A2"].alignment = center()
    ws.row_dimensions[2].height = 34

    ws.merge_cells(f"A3:{last_col}3")
    ws["A3"] = legend
    ws["A3"].font = font(9.5, False, "7F3F00")
    ws["A3"].fill = fill("FFF2CC")
    ws["A3"].alignment = left()
    ws.row_dimensions[3].height = 30


def add_note_block(ws, start_row, ncols, title, lines, fill_color=PALE_BLUE):
    last_col = get_column_letter(ncols)
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=ncols)
    cell = ws.cell(row=start_row, column=1, value=title)
    cell.font = font(11, True, NAVY)
    cell.fill = fill(fill_color)
    cell.alignment = left(False)
    ws.row_dimensions[start_row].height = 24
    row = start_row + 1
    for line in lines:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
        cell = ws.cell(row=row, column=1, value=line)
        cell.font = font(9.5, False, "222222")
        cell.alignment = left()
        # 估算行高：中文按 2 字符宽度计
        width_units = sum(2 if ord(ch) > 127 else 1 for ch in line)
        rows_needed = max(1, math.ceil(width_units / 150))
        ws.row_dimensions[row].height = max(18, rows_needed * 15 + 4)
        row += 1
    return row


def fmt_num(x, nd=1):
    return round(x, nd)


def build_excel(model):
    wb = Workbook()
    ws = wb.active
    # Excel 工作表名不允许半角 "/"；以全角 "／" 替代（需求原名：TOP20 需求国家/地区）
    ws.title = "全球TOP20需求国家或地区"
    ws.sheet_view.showGridLines = False

    ncols = 15
    title_block(
        ws, ncols,
        "2027 年全球智能 POS 机 / 行业 POS 机 / 支付音箱需求 TOP20 国家或地区（已剔除中国大陆）",
        f"按 2027 年三类产品合计需求测算台数排序 ｜ 排名宇宙已剔除中国大陆 ｜ 基期：The Nilson Report 2025 数据年区域实际 ｜ 基准日：{REF_DATE} ｜ 国家/地区级数字均为本机构测算 ③",
        "口径：① = Nilson 报告原文；③ = 本机构测算；④ = 事件驱动增量。智能 POS = PCI Android 终端；行业 POS = 非 Android PCI + ECR/EPOS；支付音箱 = Nilson 非 PCI payment soundbox（4 家报告厂商口径）。三类产品候选国清单已合并去重（46 个国家/地区）。中国大陆按需求方要求不作为目标市场，已从排名中剔除（其测算值见说明区）。剔除北美、欧洲后的 TOP10 见 Sheet2。",
    )

    headers = [
        "排名", "国家/地区", "所属区域", "2027 三类合计\n需求（万台）", "2025 三类合计\n（万台）",
        "2027 智能 POS\n（万台）", "2027 行业 POS\n（万台）", "2027 支付音箱\n（万台）",
        "2027 市场规模\n参考（亿美元）*", "2026–2031\nCAGR", "需求产品归属（可多选）",
        "TOP10 攻坚资格", "需求规模或预测依据（摘要）", "数据来源/报告名称", "备注 / 口径风险",
    ]
    header_row = 4
    for j, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=j, value=h)
    style_header(ws, header_row, ncols, 48)

    top10_set = {x["iso3"] for x in model["top10"]}
    rows = model["top20"]
    for i, x in enumerate(rows):
        r = 5 + i
        excluded = x["excluded"]
        bg = GRAY if excluded else (PALE_GOLD if x["iso3"] in top10_set else (WHITE if i % 2 == 0 else PALE_BLUE))
        val_txt = f"{x['val27'] * 10:.1f} 亿美元" if x["val27"] is not None else "市场规模待补"
        growth = (x["total27"] / x["total25"] - 1) if x["total25"] else 0
        summary = (
            f"2027 三类合计 {x['total27'] / 10000:,.0f} 万台"
            f"（智能 {x['smart27'] / 10000:,.0f} / 行业 {x['ind27'] / 10000:,.0f} / 音箱 {x['sound27'] / 10000:,.0f}）；"
            f"{val_txt}；2025→2027 +{growth * 100:.0f}%；"
            f"CAGR {x['cagr_pct']:.2f}%（{x['cagr_src']}）"
        )
        values = [
            x["rank"],
            x["country"],
            x["region_zh"],
            fmt_num(x["total27"] / 10000, 1),   # 台 -> 万台
            fmt_num(x["total25"] / 10000, 1),
            fmt_num(x["smart27"] / 10000, 2),
            fmt_num(x["ind27"] / 10000, 2),
            fmt_num(x["sound27"] / 10000, 2),
            fmt_num(x["val27"] * 10, 1) if x["val27"] is not None else "待补",  # USD bn -> 亿美元
            x["cagr"],
            x["attribution"],
            x["top10_status"],
            summary,
            f"{x['cagr_src']} · {x['cagr_note']}；基期：Nilson 2025 {x['region_zh']}实际（Issue 1319/1320）"
            + (f"；④ 事件增量来源：用户市场情报（2026-12-26）＋公开佐证 S42/S44/S45/S47/S48"
               if x.get("event_units_2027") else ""),
            "",
        ]
        # 备注生成
        notes = []
        if x["iso3"] == "RUS":
            notes.append("按欧洲口径列入全球 TOP20；受制裁/合规限制，不进入 TOP10")
        if x["iso3"] == "TUR":
            notes.append("跨欧亚，按欧洲口径处理，不进入 TOP10")
        if x["val_basis"] == "derived":
            notes.append("市场规模*由第三方原文推算")
        elif x["val_basis"] == "missing":
            notes.append("市场规模待补（无经核实的国别第三方值）")
        if x["iso3"] in ("IND", "IDN"):
            notes.append("第三方市场规模口径较宽，跨市场不可直接比较")
        if x["iso3"] == "SAU":
            notes.append("第三方市场规模仅 2.18 亿美元，口径可能偏窄")
        if x["iso3"] == "AUS":
            notes.append("市场规模为全 POS 终端口径；另有移动 POS 口径 23.45 亿美元")
        if x["iso3"] == "GBR":
            notes.append("市场规模为零售 POS 窄口径")
        if x["sound_rank"] <= 3:
            notes.append(f"支付音箱全球第 {x['sound_rank']}（Nilson 口径仅 4 家厂商）")
        if x["region"] == "APAC":
            notes.append("品类结构按 Nilson APAC 区域 Android/非 Android 比例拆分")
        if x["event_units_2027"]:
            notes.append(
                f"④ 含事件驱动增量 {x['event_units_2027'] / 10000:.1f} 万台"
                f"（{x['event_window']} 累计 {x['event_total_units'] / 10000:.0f} 万台按当前节奏计入 2027）；"
                "口径待确认，见说明区「事件驱动需求叠加」"
            )
            notes.append("③ 基线与官方存量存在约 10 倍差异，该行绝对量低置信，仅作机会提示")
        if not notes:
            notes.append("国别拆分为③测算，非 Nilson 原文")
        values[-1] = "；".join(notes)

        for j, v in enumerate(values, 1):
            cell = ws.cell(row=r, column=j, value=v)
            cell.border = BORDER
            cell.fill = fill(bg)
            cell.font = font(9, False, "7F7F7F" if excluded else "000000")
            if j in (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12):
                cell.alignment = center()
            else:
                cell.alignment = left()
            if j == 1:
                cell.font = font(10, True, "7F7F7F" if excluded else NAVY)
            if j == 2:
                cell.font = font(9.5, True, "7F7F7F" if excluded else "000000")
            if j == 10:
                cell.number_format = "0.00%"
            elif j in (4, 5, 9):
                cell.number_format = "0.0"
            elif j in (6, 7, 8):
                cell.number_format = "0.00"
            if j == 12 and x["iso3"] in top10_set:
                cell.font = font(9, True, "7F6000")
        ws.row_dimensions[r].height = 62

    last_data_row = 4 + len(rows)
    ws.auto_filter.ref = f"A4:O{last_data_row}"
    ws.freeze_panes = "C5"

    widths = [6.5, 12, 12, 12, 12, 11.5, 11.5, 11.5, 12.5, 10, 32, 14, 40, 38, 32]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    # ---- 说明区 ----
    r = last_data_row + 2
    cov = model["coverage"]
    lines = [
        "1. 基期与品类控制数（① Nilson Issue 1319 / 1320，2025 数据年）：全球 PCI 终端 118.0M 台，其中 Android 70.9M 台（60.10%）、非 Android 47.1M 台（39.90%）；非 PCI 设备 42.6M 台，其中支付音箱 4.409M 台（10.34%，97.67% 销往 APAC）、ECR/EPOS 1.513M 台（3.55%）。",
        "2. 国别分配（③）：三类产品的候选国家清单先合并去重，得到 46 个国家/地区；在每个 Nilson 区域内，以 World Bank 2024 年 GDP^0.6 × 人口^0.4 归一化作为国别权重；APAC / LAC / MEA / EU 将区域总量 95% 分给这 46 国，其余 5% 视为未列名国家；US / CA 为单国区域，100% 分配。",
        "3. 产品定义：智能 POS = Nilson PCI Android 终端；行业 POS = 非 Android PCI 终端 + ECR/EPOS；支付音箱 = Nilson 非 PCI payment soundbox（仅 Cloud Code、Nexgo、Pax、Topwise 四家报告厂商）。国别品类结构按所属区域的 Android / 非 Android 比例等比例拆分，未单独建模国别差异。",
        "4. 2027 测算（③）：2027 台数 = 2025 台数 × (1 + CAGR)^2；CAGR 优先采用国别第三方 2026–2031 预测，缺失时用区域兜底（APAC 8.4%、LAC 6.2%、MEA 8.2%、欧洲 7.4%、美国 6.35%、加拿大 9.64%）。第三方 CAGR 多为价值口径，用于台数时假设 ASP 不变。",
        "5. 支付音箱（③）：全球按 Win Market Research 2024–2031 约 5.7% 参考 CAGR 外推；APAC 内对日本、韩国、澳大利亚、新加坡、中国香港、新西兰做 0.3–0.5 的成熟市场折减；非 APAC 的 2.33% 按 LAC 35% / MEA 35% / 欧洲 15% / 美国 12% / 加拿大 3% 拆分（本机构假设）。",
        "6. 排名规则：按 2027 年三类合计需求测算台数降序。市场规模、CAGR 仅作辅助列，不参与排名。",
        "7. 剔除规则：第一步在排名宇宙中剔除中国大陆（按需求方要求，主场市场不作为目标市场）；第二步剔除北美（美国、加拿大）与欧洲（Nilson 欧洲区，含俄罗斯、土耳其；土耳其跨欧亚暂按欧洲处理）。剔除后按同一台数排序取前 10 名为「重点攻坚国家」，见 Sheet2。",
        "7b. 中国大陆参考值（不计入排名）：2027 三类合计约 3247 万台（智能 1266 / 行业 1734 / 音箱 247），若计入仍为全球第 1；模型保留该国数据以维持 APAC 区域分配与覆盖校验。",
        f"7b. 土耳其敏感性（③）：本表按欧洲口径剔除土耳其，2027 测算约 {cov['turkey_eu_total27'] / 10000:.2f} 万台；若改按中东非洲口径复算（区域池更小、土耳其权重更高），约 {cov['turkey_mea_total27'] / 10000:.0f} 万台，在非剔除国家中列第 {cov['turkey_mea_rank_among_eligible']} 位"
        + (f"，将替换第 10 位（{cov['turkey_mea_displaces']}）进入 TOP10 —— 该情形属口径选择问题，不是数据问题，建议单独复核后再定。" if cov["turkey_mea_rank_among_eligible"] <= 10 else "，仍不进入 TOP10。"),
        "8. 原文内部差异：Nilson 2025 年区域非 Android 加总 47,065,557 台，与厂商总表非 Android 46,977,265 台相差 88,292 台（0.19%）；本模型按区域加总值，行业 POS 控制数因此高于厂商总表口径 88,292 台。",
        f"9. 覆盖与合计：46 国合计约覆盖全球智能 POS 的 {cov['smart25_coverage_pct']:.1f}%、行业 POS 的 {cov['industry25_coverage_pct']:.1f}%、支付音箱的 {cov['sound25_coverage_pct']:.1f}%；本表 TOP20 合计约占 46 国 2027 年三类合计的 {cov['top20_share_total27_pct']:.1f}%。",
        "10. 数据等级：区域控制数为 ①；国别拆分、2027 台数、支付音箱国别分配、缺失国别市场规模均为 ③ 本机构测算。所有国别结论仅用于内部排序与方向判断，不构成第三方对国别市场的独立预测。",
        "11. 第三方价值口径不一致：Mordor / TechSci / Grand View / Reed / 6Wresearch 的价值口径可能分别覆盖硬件、软件或服务，France（0.87B）与 Germany（11.21B）、Saudi（0.22B）与 UAE（3.38B）差异较大；本表「2027 市场规模参考」只作辅助，不用于排名，跨市场不可直接比较。带 * 指该数值由第三方原文复算（如由 2026 年基数与 CAGR 反推 2025 年）；无经核实国别来源的标「待补」，不做插值或均值回填。",
        "12. 历史口径：Nilson 2023、2024 数据年未单列支付音箱，2025 数据年才首次单列 4.409M 台；跨年比较需谨慎。2026 版 Issue 1296 的欧洲/中东非洲区域段原文存在数值重复疑点，本表仅采用 Issue 1319 / 1320 的 2025 数据年区域值。",
        "13. 本表排序只用台数口径（③）；所有第三方 2027 预测均为价值口径（可能含硬件、软件或服务），仅用于台数外推与规模参考，不作为国别排名的直接依据。",
        "14. 土耳其来源口径冲突：IndexBox《Turkey POS Machine Market》页面称 2025 存量约 420–480 万台、2026–2035 销量 CAGR 4–6%（本表取 5.0%）；同站另一《Turkey Point-of-Sale (POS) Systems Market》页面称 2026 存量 150–200 万台、价值 CAGR 8–10% / 销量 6–8%。两页不可互相验证，土耳其相关测算仅作敏感性参考。",
    ]
    r = add_note_block(ws, r, ncols, "方法与口径说明（详细版见 reports/2027年全球POS三类产品需求TOP20_方法与来源.md）", lines)

    r += 1
    ref_lines = [
        f"· {name}：{value}；口径：{basis}；来源：{src}"
        for name, value, basis, src in GLOBAL_2027_REF
    ]
    ref_lines.append("· 说明：以上为全球/区域层面的第三方 2027 预测，数值彼此差异很大（支付音箱 2027 从 12.3 亿美元到 35.5 亿美元），原因是产品定义与「全市场 vs 4 家厂商」统计范围不同；本表国别排序一律以 Nilson 台数口径为准，价值口径仅作背景，不参与排名。")
    r = add_note_block(ws, r, ncols, "2027 年全球与区域预测口径对照（第三方，仅作背景，不参与国别排名）", ref_lines, fill_color="FFF2CC")

    # ---- 事件驱动需求叠加（④）说明区 ----
    if EVENT_OVERLAY:
        iso_ev = list(EVENT_OVERLAY.keys())[0]
        ev = EVENT_OVERLAY[iso_ev]
        ev_row = next(x for x in model["rows"] if x["iso3"] == iso_ev)
        ev_lines = [
            f"1. 事件：{ev['source']}。本表把这类非周期性增量单列为 ④ 事件驱动需求，与 ③ 常态 CAGR 外推分开记账；"
            f"当前计入 {ev['window']} 累计 {ev['total_units'] / 10000:.0f} 万台，落在 2027 的部分为 {ev_row['event_units_2027'] / 10000:.1f} 万台"
            f"（节奏：{ev['phasing']}），2027 合计因此为 {ev_row['total27'] / 10000:.1f} 万台。",
            f"2. 公开侧佐证（方向成立）：{ev['note']}",
            "3. 口径冲突（必须与信息源复核）：官方存量与本次情报量级相差一个数量级以上，"
            "在确认「350 万」究竟指硬 POS 台数、受理点/商户触点、还是含 SoftPOS/移动终端之前，该行只作机会提示，不作采购量依据。",
            "4. 三种节奏敏感性（同一情报、不同落地节奏下的 2027 名次）：",
        ]
        for sc in cov.get("event_scenarios", []):
            tag = {"none": "不叠加（对照）", "even": "均摊", "front": "前置", "back": "后置"}[sc["phasing"]]
            ev_lines.append(
                f"   · {tag}（2027 计入 {sc['inc27'] / 10000:.1f} 万台）：2027 合计 {sc['total27'] / 10000:.1f} 万台 → "
                f"全球第 {sc['rank_all']} 位；剔除北美、欧洲后第 {sc['rank_elig']} 位"
                + ("（进入 TOP10）" if sc["rank_elig"] <= 10 else "（仍在 TOP10 之外）")
            )
        _sc = {x["phasing"]: x for x in cov.get("event_scenarios", [])}
        _sc_txt = "；".join(
            f"{tag} → 全球第 {_sc[k]['rank_all']} 位、剔除北美欧洲后第 {_sc[k]['rank_elig']} 位"
            + ("（进 TOP10）" if _sc[k]["rank_elig"] <= 10 else "（不进 TOP10）")
            for k, tag in (("none", "不叠加"), ("even", "均摊"), ("front", "前置"), ("back", "后置"))
            if k in _sc)
        _no_overlay_t10 = ""
        if "none" in _sc and _sc["none"]["rank_elig"] > 10:
            _cands = sorted([x for x in model["rows"] if x["region"] not in ("US", "CA", "EU")
                             and not x.get("rank_excluded") and x["iso3"] != "MAR"],
                            key=lambda z: -z["total27"])
            if len(_cands) >= 10:
                _no_overlay_t10 = f"若 ④ 增量口径不成立（不叠加），该国退出 TOP10，第 10 位回到{_cands[9]['country']}。"
        ev_lines.append(
            f"5. 结论（排名宇宙已剔除中国大陆）：{_sc_txt}。"
            + _no_overlay_t10
            + "是否改用「官方存量锚定法」（以 Bank Al-Maghrib 存量与商户数为底）属口径选择，待确认后再切换。"
        )
        r = add_note_block(ws, r, ncols, "事件驱动需求叠加（④）：摩洛哥 · 2030 世界杯", ev_lines, fill_color="FBE5D6")

    r += 1
    src_lines = [f"{s['id']}｜{s['name']}｜{s['url']}｜用途：{s['use']}" for s in SOURCES]
    r = add_note_block(ws, r, ncols, f"来源清单（完整链接与分级见 sources/source_list.md；以下 S1–S{len(SOURCES)}）", src_lines, fill_color=GREEN)

    # ------------------------------------------------------------------
    # Sheet2
    # ------------------------------------------------------------------
    ws2 = wb.create_sheet("TOP10重点攻坚国家或地区")
    ws2.sheet_view.showGridLines = False
    ncols2 = 17
    title_block(
        ws2, ncols2,
        "2027 年全球 POS 需求 TOP10 重点攻坚国家或地区（剔除中国大陆、北美、欧洲）",
        "从 Sheet1「全球TOP20需求国家或地区」中剔除中国大陆、北美（美国、加拿大）与欧洲（含俄罗斯、土耳其）后，按 2027 年三类合计需求测算台数取前 10 名 ｜ 基准日 " + REF_DATE,
        "口径：国家/地区级数字均为本机构测算 ③（基期 ① The Nilson Report 2025 数据年）；产品归属按区域内 Android / 非 Android 结构拆分；支付音箱为 Nilson 非 PCI 4 家厂商口径。「TOP20 原排名」列对应 Sheet1 的全球排名（已剔除中国大陆后的序位）。",
    )
    headers2 = [
        "攻坚\n排名", "TOP20\n原排名", "国家/地区", "所属区域", "2027 三类合计\n需求（万台）", "2025→2027\n增幅",
        "2027 智能 POS\n（万台）", "2027 行业 POS\n（万台）", "2027 支付音箱\n（万台）",
        "2027 市场规模\n参考（亿美元）*", "2026–2031\nCAGR", "需求产品归属（可多选）",
        "需求规模或预测依据（摘要）", "建议切入产品组合", "攻坚理由（需求侧）", "数据来源/报告名称", "风险 / 备注",
    ]
    for j, h in enumerate(headers2, 1):
        ws2.cell(row=4, column=j, value=h)
    style_header(ws2, 4, ncols2, 48)

    for i, x in enumerate(model["top10"]):
        r = 5 + i
        bg = PALE_GOLD if i < 3 else (WHITE if i % 2 == 0 else PALE_BLUE)
        growth = x["total27"] / x["total25"] - 1 if x["total25"] else None
        note = []
        if x["val_basis"] == "derived":
            note.append("市场规模*由第三方原文推算")
        elif x["val_basis"] == "missing":
            note.append("市场规模待补（无经核实的国别第三方值）")
        if x["iso3"] in ("IND", "IDN"):
            note.append("第三方价值口径较宽")
        if x["iso3"] == "SAU":
            note.append("第三方价值口径可能偏窄；需本地认证/代理")
        if x["iso3"] == "NGA":
            note.append("外汇、合规与渠道风险高")
        if x["iso3"] == "IDN":
            note.append("群岛物流/售后成本高")
        if x["iso3"] == "ZAF":
            note.append("银行/收单集中度高")
        if x["iso3"] == "EGY":
            note.append("外汇/进口管制风险")
        if x["iso3"] == "JPN":
            note.append("认证/语言/本地服务壁垒高")
        if not note:
            note.append("③ 测算；建议结合认证、渠道与合规尽调")

        val_txt = f"{x['val27'] * 10:.1f} 亿美元" if x["val27"] is not None else "市场规模待补"
        summary = (
            f"2027 三类合计 {x['total27'] / 10000:,.0f} 万台"
            f"（智能 {x['smart27'] / 10000:,.0f} / 行业 {x['ind27'] / 10000:,.0f} / 音箱 {x['sound27'] / 10000:,.0f}）；"
            f"{val_txt}；2025→2027 +{growth * 100:.0f}%；"
            f"CAGR {x['cagr_pct']:.2f}%（{x['cagr_src']}）"
        )

        values = [
            x["top10_rank"], x["rank"], x["country"], x["region_zh"], fmt_num(x["total27"] / 10000, 1), growth,
            fmt_num(x["smart27"] / 10000, 2), fmt_num(x["ind27"] / 10000, 2), fmt_num(x["sound27"] / 10000, 2),
            fmt_num(x["val27"] * 10, 1) if x["val27"] is not None else "待补", x["cagr"], x["attribution"],
            summary,
            x["strategy_combo"], x["strategy_reason"],
            f"{x['cagr_src']} · {x['cagr_note']}；基期：Nilson 2025 {x['region_zh']}实际（Issue 1319/1320）",
            "；".join(note),
        ]
        for j, v in enumerate(values, 1):
            cell = ws2.cell(row=r, column=j, value=v)
            cell.border = BORDER
            cell.fill = fill(bg)
            cell.font = font(9, False, "000000")
            if j in (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11):
                cell.alignment = center()
            else:
                cell.alignment = left()
            if j == 1:
                cell.font = font(12, True, NAVY)
            if j == 2:
                cell.font = font(10, True, "7F6000")
            if j == 3:
                cell.font = font(10, True, "000000")
            if j == 6:
                cell.number_format = "0.0%"
            elif j == 11:
                cell.number_format = "0.00%"
            elif j in (5, 10):
                cell.number_format = "0.0"
            elif j in (7, 8, 9):
                cell.number_format = "0.00"
        ws2.row_dimensions[r].height = 66

    ws2.auto_filter.ref = f"A4:Q14"
    ws2.freeze_panes = "D5"
    widths2 = [6.5, 8.5, 12, 12, 12, 10, 11.5, 11.5, 11.5, 12.5, 10, 31, 38, 30, 34, 36, 26]
    for j, w in enumerate(widths2, 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    r = 5 + len(model["top10"]) + 1
    cov2 = model["coverage"]
    lines2 = [
        "1. 本表来源：Sheet1「全球TOP20需求国家或地区」中剔除中国大陆、北美（美国、加拿大）与欧洲（德国、英国、法国、意大利、西班牙、俄罗斯、土耳其等）后的非剔除国家，按 2027 年三类合计需求测算台数排序取前 10 名。「TOP20 原排名」列给出该国在已剔除中国大陆的全球 TOP20 中的名次。",
        "2. 重点攻坚排序（剔除中国大陆后）：" + "、".join(x["country"] for x in model["top10"])
        + "。候补（未入 TOP10）：" + "、".join(x["country"] for x in model["rows"]
              if x["country"] not in [y["country"] for y in model["top10"]]
              and x["region"] not in ("US", "CA", "EU") and not x.get("rank_excluded")
              and x["total27"] > (model["top10"][-1]["total27"] * 0.5)) + "等。",
        "3. 产品归属逻辑：Nilson 2025 年 APAC 区域 Android 占 42.7%（非 Android 57.3%），故 APAC 国家按「行业 POS 机（主）/ 智能 POS 机（次）」；LAC、MEA、欧洲、北美 Android 占 73%–84%，按「智能 POS 机（主）/ 行业 POS 机（次）」。",
        "4. 支付音箱：Nilson 2025 年 4.409M 台中 97.67% 销往 APAC；中国大陆为全球第 1 大测算市场（已按要求剔除），印度、印尼为第 2–3 大，标「重点」；巴基斯坦、日本、孟加拉国、菲律宾、越南、泰国、韩国（全球第 4–10）标「关注」。该口径仅覆盖 4 家报告厂商，不等于全市场。",
        "5. 攻坚建议为定性判断（③），依据为需求规模、CAGR、品类结构及公开市场特征；进入前需另行核实本地认证、渠道、合规、外汇与售后成本。",
        "6. 风险提示：尼日利亚、埃及、印尼等新兴市场存在外汇/进口/物流风险；沙特、日本认证壁垒高；俄罗斯虽在全球 TOP20 但按欧洲剔除，且存在制裁/合规风险。",
        f"7. 土耳其口径敏感性（③）：本表按欧洲口径剔除土耳其（2027 测算约 {cov2['turkey_eu_total27'] / 10000:.2f} 万台）；若改按中东非洲口径复算约 {cov2['turkey_mea_total27'] / 10000:.0f} 万台、列非剔除国家第 {cov2['turkey_mea_rank_among_eligible']} 位"
        + (f"，将替换第 10 位（{cov2['turkey_mea_displaces']}）进入本表。该差异来自区域归属口径而非数据本身，需在定稿前确认。" if cov2["turkey_mea_rank_among_eligible"] <= 10 else "，仍不进入本表。"),
        "8. 完整方法、公式、假设、2027 全球与区域口径对照及来源链接见 Sheet1 说明区及 reports/2027年全球POS三类产品需求TOP20_方法与来源.md。",
    ]
    r = add_note_block(ws2, r, ncols2, "TOP10 口径与使用说明", lines2)
    chart_row = r + 1

    # 图表：TOP10 三类需求堆叠柱状图（放在说明区下方，避免遮挡）
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "stacked"
    chart.overlap = 100
    chart.title = "TOP10 重点攻坚国家 2027 年三类需求测算（万台）"
    chart.y_axis.title = "万台"
    chart.x_axis.title = "国家/地区"
    data = Reference(ws2, min_col=7, max_col=9, min_row=4, max_row=14)
    cats = Reference(ws2, min_col=3, min_row=5, max_row=14)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.height = 8.5
    chart.width = 20
    chart.style = 10
    ws2.add_chart(chart, f"A{chart_row}")

    # 页眉页脚与打印设置
    for sheet in (ws, ws2):
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.oddFooter.center.text = "2027 全球 POS 需求 TOP20 / TOP10 ｜ 数据等级：① Nilson 原文 / ③ 本机构测算 ｜ 第 &P 页 / 共 &N 页"
        sheet.oddFooter.center.size = 8

    wb.save(OUT_XLSX)


# ---------------------------------------------------------------------------
# 8. Markdown 方法说明
# ---------------------------------------------------------------------------
def build_markdown(model):
    rows = model["rows"]
    top20 = model["top20"]
    top10 = model["top10"]
    cov = model["coverage"]

    def md_table(rs, top_n=None):
        rs = rs[:top_n] if top_n else rs
        lines = [
            "| 排名 | 国家/地区 | 区域 | 2027 三类合计（万台） | 智能 POS（万台） | 行业 POS（万台） | 支付音箱（万台） | 2027 市场规模参考（亿美元） | CAGR | 需求产品归属 |",
            "|---:|---|---|---:|---:|---:|---:|---:|---:|---|",
        ]
        for x in rs:
            val_txt = f"{x['val27'] * 10:.1f}" if x["val27"] is not None else "待补"
            lines.append(
                f"| {x['rank']} | {x['country']} | {x['region_zh']} | {x['total27'] / 10000:.1f} | "
                f"{x['smart27'] / 10000:.2f} | {x['ind27'] / 10000:.2f} | {x['sound27'] / 10000:.2f} | "
                f"{val_txt} | {x['cagr_pct']:.2f}% | {x['attribution']} |"
            )
        return "\n".join(lines)

    def md_table_top10(rs):
        lines = [
            "| 攻坚排名 | TOP20 原排名 | 国家/地区 | 区域 | 2027 三类合计（万台） | 智能 POS（万台） | 行业 POS（万台） | 支付音箱（万台） | 2027 市场规模参考（亿美元） | CAGR | 需求产品归属 |",
            "|---:|---:|---|---|---:|---:|---:|---:|---:|---:|---|",
        ]
        for x in rs:
            val_txt = f"{x['val27'] * 10:.1f}" if x["val27"] is not None else "待补"
            lines.append(
                f"| {x['top10_rank']} | {x['rank']} | {x['country']} | {x['region_zh']} | {x['total27'] / 10000:.1f} | "
                f"{x['smart27'] / 10000:.2f} | {x['ind27'] / 10000:.2f} | {x['sound27'] / 10000:.2f} | "
                f"{val_txt} | {x['cagr_pct']:.2f}% | {x['attribution']} |"
            )
        return "\n".join(lines)

    ref_md = "\n".join(
        f"| {name} | {value} | {basis} | {src} |" for name, value, basis, src in GLOBAL_2027_REF
    )

    # 事件驱动叠加（④）Markdown 段
    ev_md = "（本轮无事件驱动叠加条目）"
    if EVENT_OVERLAY:
        iso_ev = list(EVENT_OVERLAY.keys())[0]
        ev = EVENT_OVERLAY[iso_ev]
        ev_row = next(x for x in rows if x["iso3"] == iso_ev)
        sc_lines = ["| 节奏 | 2027 计入（万台） | 2027 合计（万台） | 全球名次 | 剔除北美欧洲后名次 |",
                    "|---|---:|---:|---:|---:|"]
        for sc in cov.get("event_scenarios", []):
            tag = {"none": "不叠加（对照）", "even": "三年均摊", "front": "全部前置到 2027", "back": "前低后高"}[sc["phasing"]]
            sc_lines.append(
                f"| {tag} | {sc['inc27'] / 10000:.1f} | {sc['total27'] / 10000:.1f} | "
                f"第 {sc['rank_all']} 位 | 第 {sc['rank_elig']} 位"
                + ("（进 TOP10）" if sc["rank_elig"] <= 10 else "（不进 TOP10）") + " |"
            )
        ev_md = (
            f"**{ev_row['country']}**（{ev_row['region_zh']}）：{ev['source']}。\n\n"
            f"- 基期 ③ 测算 2027：{cov['event_base_2027'] / 10000:.1f} 万台；"
            f"事件增量 ④ 计入 2027：{cov['event_units_2027'] / 10000:.1f} 万台；"
            f"合计 {ev_row['total27'] / 10000:.1f} 万台，全球第 {ev_row['rank']} 位。\n"
            f"- 公开侧佐证：{ev['note']}\n\n"
            + "\n".join(sc_lines)
        )

    src_lines = []
    for s in SOURCES:
        src_lines.append(f"- **{s['id']}**｜{s['name']}｜<{s['url']}>｜{s['use']}")

    turkey_md = (
        f"7. **土耳其敏感性**：本表按欧洲口径将土耳其剔除，2027 测算约 {cov['turkey_eu_total27'] / 1e6:.2f}M 台；"
        f"若按中东非洲口径（区域池更小、土耳其权重更高），测算约 {cov['turkey_mea_total27'] / 1e6:.1f}M 台、"
        f"列非剔除国家第 {cov['turkey_mea_rank_among_eligible']} 位"
        + (f"，将替换第 10 位（{cov['turkey_mea_displaces']}）进入 TOP10" if cov['turkey_mea_rank_among_eligible'] <= 10 else "，仍不进 TOP10")
        + "。该差异属区域归属口径选择，建议在定稿前单独复核。"
    )

    text = f"""# 2027 年全球智能 POS 机 / 行业 POS 机 / 支付音箱需求 TOP20 国家/地区 · 方法与来源

> 基准日：{REF_DATE} ｜ 主交付：`reports/2027年全球POS三类产品需求TOP20_国家排名.xlsx`（两个 sheet）｜ 数据文件：`data/pos_2027_demand_model.json`
>
> Excel 工作表名限制说明：Excel 不允许工作表名含半角 `/`，故第一张表实际命名为「TOP20 需求国家／地区」（全角斜杠，对应需求原名「TOP20 需求国家/地区」），第二张表为「TOP10 重点攻坚国家」。

## 一、结论摘要

- **全球 TOP20（按 2027 年三类合计需求测算台数，已剔除中国大陆）**：{'、'.join(x['country'] for x in top20)}。
- **剔除说明**：中国大陆按需求方要求不作为目标市场，已在排名宇宙中剔除；其 2027 三类合计测算约 3247 万台（若计入仍为全球第 1），模型与区域分配池仍保留该国数据以维持覆盖校验。
- **剔除中国大陆、北美、欧洲后的 TOP10 重点攻坚国家**：{'、'.join(x['country'] for x in top10)}。
- **支付音箱重点市场**：中国大陆为全球第 1（已按要求剔除，不在排名表内）、印度（第 2）、印度尼西亚（第 3）；巴基斯坦、日本、孟加拉国、菲律宾、越南、泰国、韩国（全球第 4–10）为「关注」市场。
- **产品归属**：APAC 国家以「行业 POS 机（主）/ 智能 POS 机（次）」为主；LAC、MEA、欧洲、北美以「智能 POS 机（主）/ 行业 POS 机（次）」为主。支付音箱在 APAC 重点市场单列为「重点/关注」。
- **事件驱动（④）**：摩洛哥因承办 2030 世界杯的终端换新/新增部署（3 年 350 万台以上，用户提供情报）单列为 ④ 事件驱动增量。剔除中国大陆后：均摊 → 全球第 12 位、攻坚名单第 10 位（进 TOP10）；前置 → 第 5 / 第 4；后置 → 第 18 / 第 13（不进）；若量级口径不成立（不叠加）→ 第 27 / 第 21（不进），此时 TOP10 第 10 位回到阿根廷。量级口径与官方存量存在数量级冲突，复核前只作机会提示。

## 二、口径与数据等级

| 等级 | 含义 | 本表使用 |
|---|---|---|
| ① | The Nilson Report 原文 | 2025 数据年区域 PCI 终端总量、Android / 非 Android、非 PCI 设备、支付音箱总量与区域份额 |
| ③ | 本机构测算 | 国别分配、国别品类拆分、2027 年台数、支付音箱国别分配；无经核实来源的国别市场规模标「待补」，不回填 |
| 第三方 | 专业机构预测 | 2026–2031 CAGR（多为价值口径）与 2025 市场规模参考；不直接作为 Nilson 口径的替代 |

**关键声明**：The Nilson Report 公开原文只披露 APAC、拉美与加勒比、中东非洲、欧洲、美国、加拿大六个区域，不披露完整国别表。因此本表所有国家/地区级数字均为本机构测算 ③，不能表述为「Nilson 国别数据」。第三方机构的价值口径差异较大（可能含硬件、软件或服务），「2027 市场规模参考」列仅作辅助，不参与排名，跨市场不可直接比较。

## 三、模型与公式

### 3.1 基期控制数（①，Nilson 2026 版，2025 数据年）

| 区域 | PCI 总出货（台） | Android（台） | 非 Android（台） | 非 PCI ECR/EPOS 份额 | 支付音箱区域份额 |
|---|---:|---:|---:|---:|---:|
| 亚太 APAC | 57,369,633 | 24,519,702 | 32,849,931 | 47.70% | 97.67% |
| 拉美与加勒比 LAC | 21,259,685 | 15,853,943 | 5,405,742 | 8.86% | 2.33%（区域外合计） |
| 中东非洲 MEA | 17,603,924 | 12,922,535 | 4,681,389 | 10.94% | 同上 |
| 欧洲 EU | 14,914,189 | 12,069,976 | 2,844,213 | 11.60% | 同上 |
| 美国 US | 6,155,342 | 4,975,465 | 1,179,877 | 20.43% | 同上 |
| 加拿大 CA | 647,561 | 543,156 | 104,405 | 0.48% | 同上 |
| **合计** | **117,950,334** | **70,884,777** | **47,065,557** | **100.00%** | **100.00%** |

- 非 PCI 设备总量 42.6M 台：支付音箱 10.34% = 4,409,138 台；ECR/EPOS 3.55% = 1,512,882 台；其余为 QR/其他读卡器 54.98%、dongle 21.84%、PIN pad 7.14%、其他 2.16%。
- 区域非 Android 加总 47,065,557 台，与厂商总表非 Android 46,977,265 台相差 **88,292 台（0.19%）**；本模型按区域加总，行业 POS 控制数因此高 88,292 台。

### 3.2 国别分配（③）

- 候选 46 个国家和地区，按 Nilson 六大区域分组；区域内权重 = `GDP^0.6 × 人口^0.4`（World Bank 2024，现价美元 / 总人口），归一化。
- APAC / LAC / MEA / EU 将区域总量 **95%** 分给本表候选国，**5%** 视为未列名国家；US / CA 为单国区域，**100%** 分配。
- **智能 POS** 分配基数 = 区域 Android 出货；**行业 POS** 分配基数 = 区域非 Android 出货 + 按区域 ECR/EPOS 份额（归一化）分配的 1,512,882 台；**支付音箱** 分配基数 = APAC 97.67% 部分按 APAC 权重（对日本、韩国、澳大利亚、新加坡、中国香港、新西兰乘以 0.3–0.5 成熟市场折减）；非 APAC 的 2.33% 按 LAC 35% / MEA 35% / 欧洲 15% / 美国 12% / 加拿大 3% 拆分（本机构假设）。
- 国别品类结构按所属区域的比例等分，未单独建模国别 Android 渗透率差异；日本、韩国、澳大利亚等成熟 APAC 市场可能存在结构偏差，需用国别数据复核。

### 3.3 2027 年测算（③）

```
2027 台数 = 2025 台数 × (1 + CAGR)^2
2027 市场规模参考 = 2025 市场规模 × (1 + CAGR)^2
```

- CAGR 优先采用国别第三方 2026–2031 预测；缺失时用区域兜底：
  - APAC 8.4%（Mordor APAC，2025–2030）
  - LAC 6.2%（Mordor South America，2026–2031）
  - MEA 8.2%（Grand View MEA，2026–2033）
  - 欧洲 7.4%（Grand View Europe，2026–2033，价值口径）
  - 美国 6.35%（Mordor US）
  - 加拿大 9.64%（Mordor Canada）
- 第三方 CAGR 多为**价值口径**；用于台数外推时假设 ASP 不变，即量增速 ≈ 值增速。该假设使 2027 台数只能作为排序与方向判断，不应作为实际销量预测。
- 支付音箱全球按 Win Market Research 2024–2031 约 5.7% 参考 CAGR 外推（第三方全市场价值口径，与 Nilson 4 家厂商口径不同）。

### 3.5 事件驱动需求叠加（④）

一次性大事件带来的非周期性增量单列为 **④ 事件驱动需求**，与 ③ 常态 CAGR 外推分开记账，
落在 2027 的部分计入当年需求，其余年份在事件窗口内释放。

{ev_md}

**结论（排名宇宙已剔除中国大陆）**：均摊 → 全球第 12 位、剔除北美欧洲后第 10 位（进 TOP10）；前置 → 第 5 / 第 4（进 TOP10）；后置 → 第 18 / 第 13（不进 TOP10）；若 ④ 增量口径不成立（不叠加）→ 第 27 / 第 21（不进 TOP10），TOP10 第 10 位回到阿联酋。

**口径冲突（必须与信息源复核）**：摩洛哥官方存量约 9-12 万台 POS（Bank Al-Maghrib 口径），
而本次情报为 3 年 350 万台以上，相差一个数量级以上，且高于摩洛哥约 250 万家小微企业数。
在确认「350 万」指硬 POS 台数、受理点/商户触点、还是含 SoftPOS/移动终端之前，
该国数值只作机会提示，不作采购量依据。

### 3.4 排名与剔除规则

- **TOP20 排名**：按 2027 年三类合计需求测算台数（万台）降序；市场规模、CAGR 仅作辅助列，不参与排名。
- **剔除**：北美 = 美国、加拿大；欧洲 = Nilson 欧洲区（含俄罗斯、土耳其；土耳其跨欧亚，按地理口径暂归欧洲，避免 TOP10 口径争议）。
- **排名宇宙**：先剔除中国大陆（按需求方要求剔除，主场市场），再排全球 TOP20。
- **TOP10**：在排名宇宙中剔除北美、欧洲后，按同一 2027 台数排序取前 10 名。
- **支付音箱专项**：按 2027 年支付音箱国别测算台数排名，前 3 为「重点」，APAC 第 4–10 为「关注」；非 APAC 为「非重点」（Nilson 披露 97.67% 销往 APAC）。

## 四、结果表

### 4.1 全球 TOP20（按 2027 年三类合计需求台数）

{md_table(top20)}

### 4.2 剔除中国大陆、北美、欧洲后的 TOP10 重点攻坚国家

{md_table_top10(top10)}

> 注：「TOP20 原排名」为该国在全球 TOP20 表中的名次；攻坚排序为剔除北美、欧洲后的顺序。

## 五、2027 年全球与区域预测口径对照（第三方，仅作背景，不参与国别排名）

| 口径 | 2027 年数值 | 机构与口径说明 | 来源 |
|---|---|---|---|
{ref_md}

> 同一「支付音箱」品类在不同机构下 2027 年价值口径相差约 3 倍（12.3 亿～35.5 亿美元），根源是产品定义（payment soundbox / QR 支付音箱）与统计范围（4 家报告厂商 vs 全市场）不同。
> 本表国别排序一律以 The Nilson Report 台数口径为准；第三方价值口径只用于台数外推与规模参考，不作为国别排名的直接依据。

## 六、TOP10 攻坚建议（定性，③）

| 攻坚排名 | 国家 | 建议切入组合 | 需求侧理由 |
|---:|---|---|---|
"""
    for x in top10:
        text += f"| {x['top10_rank']} | {x['country']} | {x['strategy_combo']} | {x['strategy_reason']} |\n"

    text += f"""
## 七、覆盖与校验

- 46 国合计覆盖全球 2025 年：智能 POS {cov['smart25_coverage_pct']:.1f}%、行业 POS {cov['industry25_coverage_pct']:.1f}%、支付音箱 {cov['sound25_coverage_pct']:.1f}%。
- TOP20 合计约占 46 国 2027 年三类合计的 {cov['top20_share_total27_pct']:.1f}%；TOP10 约占 {cov['top10_share_total27_pct']:.1f}%。
- 全球 2027 年三类合计（46 国口径，覆盖 95% 区域分配池）：{sum(x['total27'] for x in rows)/1e6:.1f}M 台；其中智能 POS {sum(x['smart27'] for x in rows)/1e6:.1f}M、行业 POS {sum(x['ind27'] for x in rows)/1e6:.1f}M、支付音箱 {sum(x['sound27'] for x in rows)/1e6:.1f}M。
- 区域控制数校验：智能 POS 区域加总 = 70,884,777 台，与 Nilson 原文 Android 合计一致；行业 POS 区域控制数 = {cov['industry25_global']:,.0f} 台，与非 Android 厂商总表差异见 3.1；支付音箱 = 4,409,138 台。

## 八、局限与待补

1. **国别表缺失**：Nilson 公开文不披露国别出货，本表国别数字全部为 ③ 测算；建议取得付费版 Issue 1319 / 1320 原表后用真实国别值替换。
2. **品类结构国别差异**：当前按区域 Android / 非 Android 比例等分；日本、韩国、澳大利亚等成熟 APAC 市场可能低估智能 POS，中国、印度、印尼可能低估 Android 替代速度（待补国别 Android 渗透率）。
3. **支付音箱口径**：Nilson 仅覆盖 4 家报告厂商（Cloud Code、Nexgo、Pax、Topwise），4.409M 台不等于全市场；第三方全市场价值口径（Win Market 2024 约 USD 1.371B）与 Nilson 97.67% APAC 结构存在冲突，本表采用 Nilson 口径并仅作结构判断。
4. **CAGR 口径**：第三方国别 CAGR 多为价值口径，部分为窄口径（英国零售 POS、南非智能支付终端、土耳其销量、澳大利亚全 POS 终端口径）；未取得国别 CAGR 的国家使用区域兜底值，并在模型中标记 `cagr_is_country=false`。土耳其 IndexBox 来源内部存在冲突：本页《Turkey POS Machine Market》称 2025 存量约 420–480 万台、2026–2035 销量 CAGR 4–6%（取 5.0%），同站另一《Turkey Point-of-Sale (POS) Systems Market》页面称 2026 存量 150–200 万台、价值 CAGR 8–10% / 销量 6–8%；本表采用本页保守值，并将土耳其列为口径敏感项。
5. **市场规模口径**：Mordor / TechSci / Grand View / Reed / 6Wresearch 的价值口径差异大（如德国 11.21B vs 法国 0.87B、沙特 0.22B vs 阿联酋 3.38B）；市场规模列仅参考，不参与排名。带 * 指该数值由第三方原文复算（如由 2026 年基数与 CAGR 反推 2025 年）；无经核实国别来源的标「待补」，不做插值或均值回填。因此尼日利亚、阿根廷、俄罗斯、哥伦比亚等只展示需求台数与 CAGR，市场规模列标「待补」。
6. **历史口径**：2023、2024 数据年未单列支付音箱；2026 版 Issue 1296 的欧洲/中东非洲段原文存在数值重复疑点，本表仅采用 Issue 1319 / 1320 的 2025 数据年区域值。
{turkey_md}
8. **俄罗斯**：按欧洲口径列入全球 TOP20，但受制裁/合规限制，不建议作为重点攻坚；已从 TOP10 剔除。
9. **低受理密度国家的基线偏差（重要）**：③ 分配法（区域总量 × GDP^0.6×人口^0.4）会显著高估"终端渗透率低"的国家的实际规模。以摩洛哥为例，模型给出 2025 年 110.5 万台，而 Bank Al-Maghrib 口径全国装机仅约 9-12 万台（S42/S43/S44），相差约 10 倍；该方法对尼日利亚、埃及、越南等同属低渗透市场同样存在高估风险。凡有官方存量数据的国家，建议改用「官方存量 + 商户数 + 年替换率」的锚定法，本表暂未切换，仅在备注中标注低置信。
10. **事件驱动需求（④）尚未纳入常态外推**：一次性大事件（摩洛哥 2030 世界杯、区域展会/奥运、政务电子化集中采购等）产生的增量不会体现在第三方 CAGR 里。本表已建立 ④ 叠加层与三节奏敏感性，但目前仅接入摩洛哥一例，且量级口径待与信息源复核；复核后应把结论写回本表并同步 Excel。

## 九、来源清单

{chr(10).join(src_lines)}

## 十、复现

```bash
python3 tools/build_demand_rankings.py    # 重建 JSON + Excel + 本文件
python3 tools/verify_demand_model.py      # 独立复算校验（区域控制数、排名、去重、TOP10 剔除规则、Excel 一致性）
```

脚本输出：
- `data/pos_2027_demand_model.json`（完整模型与全部字段）
- `reports/2027年全球POS三类产品需求TOP20_国家排名.xlsx`（两个 sheet：TOP20 需求国家／地区、TOP10 重点攻坚国家）
- `reports/2027年全球POS三类产品需求TOP20_方法与来源.md`（本文件）
"""
    OUT_MD.write_text(text, encoding="utf-8")


def main():
    model = compute_model()
    # JSON 序列化（四舍五入，便于复核）
    out = {
        "meta": model["meta"],
        "coverage": {k: round(v, 4) if isinstance(v, float) else v for k, v in model["coverage"].items()},
        "rows": [],
        "top20": [x["iso3"] for x in model["top20"]],
        "top10": [x["iso3"] for x in model["top10"]],
    }
    for x in model["rows"]:
        y = dict(x)
        for k in ("weight", "sound_weight", "smart25", "ind25", "sound25", "smart27", "ind27", "sound27",
                  "total25", "total27", "val25", "val27", "cagr", "cagr_pct", "sound_rank"):
            if k in y and isinstance(y[k], (int, float)):
                y[k] = round(y[k], 6)
        out["rows"].append(y)
    DATA_DIR.mkdir(exist_ok=True)
    REPORT_DIR.mkdir(exist_ok=True)
    OUT_JSON.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
    build_excel(model)
    build_markdown(model)
    print("Wrote:", OUT_JSON.relative_to(ROOT))
    print("Wrote:", OUT_XLSX.relative_to(ROOT))
    print("Wrote:", OUT_MD.relative_to(ROOT))
    print("\nTOP20:")
    for x in model["top20"]:
        val_txt = f"{x['val27']*10:.1f}亿美元" if x["val27"] is not None else "待补"
        print(f"  {x['rank']:2d}. {x['country']} {x['region_zh']} total27={x['total27']/1e6:.2f}M "
              f"smart={x['smart27']/1e6:.2f}M ind={x['ind27']/1e6:.2f}M sound={x['sound27']/1e6:.2f}M "
              f"val27={val_txt} g={x['cagr_pct']:.2f}% | {x['attribution']}")
    print("\nTOP10 ex-NA/EU:")
    for x in model["top10"]:
        print(f"  {x['top10_rank']:2d}. {x['country']} total27={x['total27']/1e6:.2f}M | {x['attribution']}")
    print("\nCoverage:", {k: round(v, 2) if isinstance(v, float) else v for k, v in model["coverage"].items()})


if __name__ == "__main__":
    main()
