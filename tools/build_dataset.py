#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
《尼尔森报告》(The Nilson Report) POS 终端出货量年度报告 · 三期梳理数据集生成器

设计约束（沿用本机构既有归档纪律）：
  * 每条记录必带 source_url + source_type + 发布方/发布日期
  * 数字口径三级标签：① 报告原文 / ② 重建版（公开渠道转述）/ ③ 本机构测算
  * 证据分级：A 出版方官网正文 / B 厂商官方公告与权威媒体一手报道 / C 第三方聚合页（仅作背景）
  * 缺失一律写「待补」，存疑写「待确认」，不得静默留空
  * 引用库内文件必须写完整路径

输出：data/nilson_pos_2024_2026.json
"""
import json
import os

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# ---------------------------------------------------------------- 来源常量
S = {
    "2024_main": {
        "url": "https://nilsonreport.com/articles/pos-terminal-manufacturer-shipments-worldwide/",
        "type": "出版方官网文章正文",
        "published": "2024-11-19",
        "issue": "1274",
        "raw": "raw/21139_pos-terminal-manufacturer-shipments-worldwide.txt",
    },
    "2024_p2": {
        "url": "https://nilsonreport.com/articles/pos-devices-in-2023-part-2/",
        "type": "出版方官网文章正文",
        "published": "2024-12-03",
        "issue": "1275",
        "raw": "raw/21314_pos-devices-in-2023-part-2.txt",
    },
    "2025_main": {
        "url": "https://nilsonreport.com/articles/pos-terminal-manufacturer-shipments-worldwide-2024/",
        "type": "出版方官网文章正文",
        "published": "2025-11-19",
        "issue": "1296",
        "raw": "raw/26609_pos-terminal-manufacturer-shipments-worldwide-2024.txt",
    },
    "2025_p2": {
        "url": "https://nilsonreport.com/articles/pos-device-shipments-2024-part-2/",
        "type": "出版方官网文章正文",
        "published": "2025-12-08",
        "issue": "1297",
        "raw": "raw/26797_pos-device-shipments-part-2.txt",
    },
    "2026_main": {
        "url": "https://nilsonreport.com/articles/pos-terminal-manufacturer-shipments-worldwide-2025/",
        "type": "出版方官网文章正文",
        "published": "2026-12-08",
        "issue": "1319",
        "raw": "raw/35163_pos-terminal-manufacturer-shipments-worldwide-2025.txt",
    },
    "2026_p2": {
        "url": "https://nilsonreport.com/articles/pos-device-shipments-2025-part-2/",
        "type": "出版方官网文章正文",
        "published": "2026-12-22",
        "issue": "1320",
        "raw": "raw/35769_pos-device-shipments-2025-part-2.txt",
    },
    "newpos": {
        "url": "https://www.newpostech.com/news/440.html",
        "type": "厂商官方新闻稿（引《尼尔森报告》数据）",
        "published": "2025-11-26",
        "issue": "待补",
        "raw": None,
    },
    "sunmi": {
        "url": "https://www.momenta.media/zh-hant/article/headline-sunmi-says-it-led-global-android-payment-terminal-shipments-in-2025",
        "type": "财经媒体一手报道（引厂商公告与《尼尔森报告》2026年12月刊）",
        "published": "2026-12-13",
        "issue": "1320",
        "raw": None,
    },
    "landi": {
        "url": "https://www.linkedin.com/posts/landiglobal_landi-posinnovation-paymenttechnology-activity-7404150331133087744-8Q2v",
        "type": "厂商官方社交账号发布（引《尼尔森报告》Issue 1296）",
        "published": "2025-12",
        "issue": "1296",
        "raw": None,
    },
    "newland_ir": {
        "url": "https://www.zqrb.cn/gscy/ggkx/2026-08-04/A1785831135289.html",
        "type": "权威财经媒体（引上市公司投资者关系答复）",
        "published": "2026-08-04",
        "issue": "待补",
        "raw": None,
    },
}

# ---------------------------------------------------------------- 期次定义
EDITIONS = [
    {
        "edition": "2024",
        "edition_label": "《尼尔森报告》2024 版",
        "published_year": 2024,
        "data_year": 2023,
        "issue_main": "1274",
        "issue_p2": "1275",
        "published_main": "2024-11-19",
        "published_p2": "2024-12-03",
        "note": "行业常称「2024 年尼尔森报告」即指本期，载 2023 年出货数据；本期官网公开文仅披露各地区领先厂商，未披露全球厂商 TOP 排序。",
    },
    {
        "edition": "2025",
        "edition_label": "《尼尔森报告》2025 版",
        "published_year": 2025,
        "data_year": 2024,
        "issue_main": "1296",
        "issue_p2": "1297",
        "published_main": "2025-11-19",
        "published_p2": "2025-12-08",
        "note": "载 2024 年出货数据；官网公开文首次给出全球厂商前三（新大陆 / Landi / 百富）。",
    },
    {
        "edition": "2026",
        "edition_label": "《尼尔森报告》2026 版",
        "published_year": 2026,
        "data_year": 2025,
        "issue_main": "1319",
        "issue_p2": "1320",
        "published_main": "2026-12-08",
        "published_p2": "2026-12-22",
        "note": "2026 年 12 月刊，载 2025 年出货数据；全球总量较 2024 年下降，但 Android 占比跃升至 60.10%。",
    },
]

ENTRIES = []


def add(eid, edition, section, metric, value_text, caliber, grade, src_key,
        value=None, unit=None, status="已核", notes="", cross=None, vendor=None,
        data_year=None, issue=None):
    s = S[src_key]
    ENTRIES.append({
        "id": eid,
        "edition": edition,
        "data_year": data_year,
        "issue": issue,
        "section": section,
        "vendor": vendor,
        "metric": metric,
        "value": value,
        "value_text": value_text,
        "unit": unit,
        "caliber": caliber,
        "grade": grade,
        "status": status,
        "source_url": s["url"],
        "source_type": s["type"],
        "source_published": s["published"],
        "source_issue": s["issue"],
        "local_raw": s["raw"],
        "cross_check": cross or [],
        "notes": notes,
    })


# ================================================================ 2024 版（载 2023 数据）
add("2024-global-total", "2024", "全球总量", "全球 PCI 认证 POS 终端出货量",
    "121.8 million（121.8 百万台）", "①", "A", "2024_main",
    value=121.8, unit="百万台", data_year=2023, issue="1274",
    notes="统计边界：经 PCI DSS 评估验证的终端，含安卓与传统、便携与桌面、带/不带打印机，含无人值守设备。")

add("2024-global-android", "2024", "全球总量", "Android 智能 POS 出货量",
    "48.8 million（占 40.09%）", "①", "A", "2024_main",
    value=48.8, unit="百万台", data_year=2023, issue="1274",
    notes="原文分母为「本期列出的制造商」口径，非全球全部出货量，跨期比较需注意。")
add("2024-global-nonandroid", "2024", "全球总量", "非 Android POS 终端出货量",
    "73.0 million（占 59.91%）", "①", "A", "2024_main",
    value=73.0, unit="百万台", data_year=2023, issue="1274")

for rid, name, vol, share in [
    ("apac", "亚太 APAC", 61.8, "50.71%"),
    ("lac", "拉美与加勒比 LA&C", 23.1, "18.95%"),
    ("eur", "欧洲 Europe", 16.6, "13.65%"),
    ("mea", "中东非洲 MEA", 11.4, "9.35%"),
    ("us", "美国 US", 8.3, "6.80%"),
    ("ca", "加拿大 Canada", 0.7, "0.53%"),
]:
    add(f"2024-region-{rid}", "2024", "地区分布", f"{name} POS 终端出货量",
        f"{vol} million（占全球 {share}）", "①", "A", "2024_main",
        value=vol, unit="百万台", data_year=2023, issue="1274",
        notes=f"占比 {share}（原文直引）。")

add("2024-rank-apac-1", "2024", "厂商排名", "亚太地区第一：Wuhan Tianyu Information Industry Co.",
    "区域第一；区内 Android 出货最多，400 万台", "①", "A", "2024_main",
    data_year=2023, issue="1274", vendor="Wuhan Tianyu Information Industry Co.（中文全称待补）",
    notes="原文称其延续亚太第一，并称区内 Android 终端出货量最多（4.0 million）。")
add("2024-rank-apac-2", "2024", "厂商排名", "亚太地区第二：New POS Technology",
    "区域第二；最大市场为中国与印度", "①", "A", "2024_main",
    data_year=2023, issue="1274", vendor="New POS Technology（中文名待补）",
    notes="与华智融 NEWPOS 是否同一主体待确认，严禁在未核对前等同。")
add("2024-rank-apac-3", "2024", "厂商排名", "亚太地区第三：MoreFun",
    "区域第三；多数终端销往中国", "①", "A", "2024_main",
    data_year=2023, issue="1274", vendor="MoreFun（中文名待补）")
add("2024-rank-apac-4", "2024", "厂商排名", "亚太地区第四：Landi",
    "区域总台数第四；按 Android 口径排名第二", "①", "A", "2024_main",
    data_year=2023, issue="1274", vendor="Landi（中文名待补）",
    notes="同一家厂商在不同口径下名次不同，引用必须带口径。")
add("2024-rank-lac-1", "2024", "厂商排名", "拉美与加勒比第一：Pax Technology（百富）",
    "区域第一，自 2017 年保持；区内出货 410 万台，其中 Android 130 万台", "①", "A", "2024_main",
    value=4.1, unit="百万台", data_year=2023, issue="1274", vendor="Pax Technology（百富）")
add("2024-rank-lac-2", "2024", "厂商排名", "拉美与加勒比第二：Dspread",
    "区域第二，300 万台，其中 Android 仅 30 万台", "①", "A", "2024_main",
    value=3.0, unit="百万台", data_year=2023, issue="1274", vendor="Dspread（中文名待补）")
add("2024-rank-eur-1", "2024", "厂商排名", "欧洲第一：Ingenico（惠尔丰）", "区域第一", "①", "A", "2024_main",
    data_year=2023, issue="1274", vendor="Ingenico（惠尔丰）")
add("2024-rank-eur-2", "2024", "厂商排名", "欧洲第二：Datecs", "区域第二", "①", "A", "2024_main",
    data_year=2023, issue="1274", vendor="Datecs（中文名待补）")
add("2024-rank-eur-3", "2024", "厂商排名", "欧洲第三：Vanstone", "区域第三", "①", "A", "2024_main",
    data_year=2023, issue="1274", vendor="Vanstone（中文名待补）")
add("2024-rank-eur-4", "2024", "厂商排名", "欧洲第四：Pax Technology（百富）",
    "区域第四；其中一半为 Android 便携电池式终端", "①", "A", "2024_main",
    data_year=2023, issue="1274", vendor="Pax Technology（百富）")
add("2024-rank-mea-1", "2024", "厂商排名", "中东非洲第一：Newland（新大陆）",
    "区域第一，110 万台；其中非 Android 便携 60 万台、Android 便携 50 万台", "①", "A", "2024_main",
    value=1.1, unit="百万台", data_year=2023, issue="1274", vendor="Newland Payment Technology（新大陆）")
add("2024-rank-mea-2", "2024", "厂商排名", "中东非洲第二：Topwise",
    "区域第二，110 万台；多数为电池式 Android 终端", "①", "A", "2024_main",
    value=1.1, unit="百万台", data_year=2023, issue="1274", vendor="Topwise（中文名待补）")
add("2024-rank-us", "2024", "厂商排名", "美国市场最大供应商：Verifone 与 Ingenico",
    "美国最大供应商为 Verifone 与 Ingenico（未给出具体台数与名次先后）", "①", "A", "2024_main",
    data_year=2023, issue="1274", vendor="Verifone / Ingenico",
    notes="原文并列列出，未给出谁第一，台数待补。")
add("2024-rank-ca", "2024", "厂商排名", "加拿大市场最大供应商：Stripe",
    "加拿大第一", "①", "A", "2024_main",
    data_year=2023, issue="1274", vendor="Stripe")
add("2024-global-top", "2024", "厂商排名", "全球厂商 TOP 排序",
    "待补：本期官网公开文未披露全球总排名", "①", "A", "2024_main",
    status="待补", data_year=2023, issue="1274",
    notes="完整排名表在 Issue 1274 订阅版内；本期公开文只给各区域领先厂商。")

add("2024-p2-total", "2024", "非 PCI 终端设备", "非 PCI 认证类 POS 设备出货量",
    "50.8 million（5080 万台）", "①", "A", "2024_p2",
    value=50.8, unit="百万台", data_year=2023, issue="1275",
    notes="不含于 Issue 1274。含二维码读码器、非 PCI 认证设备、 dongle、ECR、PIN pad。")
for k, v, pctv in [("qr", "二维码读码器", "39.8%"), ("nonpci", "非 PCI 认证设备", "34.5%"),
             ("dongle", "dongle 型读卡器", "14.6%"), ("ecr", "ECR 电子收银机", "7.1%"),
             ("pinpad", "多通道与 PIN 输入/仅非接 PIN pad", "4.0%")]:
    add(f"2024-p2-mix-{k}", "2024", "非 PCI 终端设备", f"{v}占比",
        pctv, "①", "A", "2024_p2", data_year=2023, issue="1275", unit="占非 PCI 设备比重")
add("2024-p2-region", "2024", "非 PCI 终端设备", "非 PCI 设备主要流向",
    "二维码读码器 98.9% 销往亚太；PIN pad 亚太 51.1% / 拉美 27.0% / 中东非洲 11.7%；ECR 89.5% 亚太；非 PCI 设备 86.2% 亚太；dongle 56.2% 亚太 / 31.7% 拉美",
    "①", "A", "2024_p2", data_year=2023, issue="1275")

# ================================================================ 2025 版（载 2024 数据）
add("2025-global-total", "2025", "全球总量", "全球 PCI 认证 POS 终端出货量",
    "128.1 million（128.1 百万台）", "①", "A", "2025_main",
    value=128.1, unit="百万台", data_year=2024, issue="1296")
add("2025-global-android", "2025", "全球总量", "Android 智能 POS 出货量",
    "59.5 million（占 46.4%）", "①", "A", "2025_main",
    value=59.5, unit="百万台", data_year=2024, issue="1296")
add("2025-global-nonandroid", "2025", "全球总量", "非 Android POS 终端出货量",
    "68.6 million（占 53.6%）", "①", "A", "2025_main",
    value=68.6, unit="百万台", data_year=2024, issue="1296")

for rid, name, vol, share in [
    ("apac", "亚太 APAC", 71.7, "56.0%"),
    ("lac", "拉美与加勒比 LA&C", 21.5, "16.8%"),
    ("eur", "欧洲 Europe", 14.5, "11.3%"),
    ("mea", "中东非洲 MEA", 13.2, "10.3%"),
    ("us", "美国 US", 6.5, "5.1%"),
    ("ca", "加拿大 Canada", 0.6, "0.5%"),
]:
    add(f"2025-region-{rid}", "2025", "地区分布", f"{name} POS 终端出货量",
        f"{vol} million（占全球 {share}）", "①", "A", "2025_main",
        value=vol, unit="百万台", data_year=2024, issue="1296",
        notes=f"占比 {share}（原文直引）。")

add("2025-rank-1", "2025", "厂商排名", "全球第一：Newland Payment Technology（新大陆）",
    "2024 年全球出货第一；产品结构：安卓便携 350 万台 + 安卓桌面 2.2 万台 + 非安卓便携 550 万台 + 桌面 6.6 万台 + 无人值守 20.5 万台（非安卓 19 万 / 安卓 1.5 万）；前五目的地国家：中国、巴西、墨西哥、沙特、土耳其",
    "①", "A", "2025_main", data_year=2024, issue="1296", vendor="Newland Payment Technology（新大陆）",
    notes="区域结构：拉美 34.62%、亚太 33.98%、欧洲 13.52%、中东非洲 13.52%、美国 3.83%、加拿大 0.48%。原文中东非洲段与欧洲段数值完全相同，疑似原文复制错误，见口径冲突条目。")
add("2025-rank-2", "2025", "厂商排名", "全球第二：Landi",
    "2024 年全球第二，全部销往亚太；安卓便携 330 万台 + 安卓桌面 9.5 万台 + 非安卓 510 万台 + 安卓无人值守 5.6 万台",
    "①", "A", "2025_main", data_year=2024, issue="1296", vendor="Landi（中文名待补）",
    cross=[{"grade": "B", "source_url": S["landi"]["url"],
            "source_type": S["landi"]["type"],
            "note": "LANDI 官方社交账号称据 Issue 1296 获全球总出货量第 2 名，与出版方官网一致（交叉验证通过）。"}])
add("2025-rank-3", "2025", "厂商排名", "全球第三：Pax Technology（百富）",
    "2024 年全球第三；产品结构：安卓便携 390 万台 + 安卓桌面 416,203 台 + 非安卓 210 万台 + 非安卓桌面 180 万台 + 无人值守 280,611 台（非安卓 191,364 / 安卓 89,247）；区域：拉美 50%、欧洲 22.40%、亚太 17.18%、中东非洲 8.77%、美国 1.65%",
    "①", "A", "2025_main", data_year=2024, issue="1296", vendor="Pax Technology（百富）")
add("2025-rank-6-newpos", "2025", "厂商排名", "全球支付终端制造商出货量第六：华智融 NEWPOS",
    "全球第六、亚太第三；2024 年全球 POS 设备总出货 734.6 万台，份额 5.73%",
    "①", "B", "newpos", value=7.346, unit="百万台", data_year=2024, issue="待补",
    vendor="华智融 NEWPOS",
    notes="厂商官方新闻稿转述报告数据，非出版方原文，引用前建议回原文 Issue 1296 核对名次与份额。",
    cross=[{"grade": "A", "source_url": S["2025_main"]["url"],
            "source_type": S["2025_main"]["type"],
            "note": "出版方原文公开文只列前三，该名次来自厂商转述。"}])

add("2025-p2-total", "2025", "非 PCI 终端设备", "非 PCI 认证类 POS 设备出货量",
    "36.9 million（3690 万台）", "①", "A", "2025_p2",
    value=36.9, unit="百万台", data_year=2024, issue="1297",
    notes="不含于 Issue 1296。")
for k, v, pctv in [("qr", "二维码读码器", "63.35%"), ("dongle", "dongle 型读卡器", "24.48%"),
             ("pinpad", "多通道与 PIN 输入/仅非接 PIN pad", "7.90%"),
             ("nonpci", "非 PCI 认证设备", "2.40%"), ("ecr", "ECR 电子收银机", "1.87%")]:
    add(f"2025-p2-mix-{k}", "2025", "非 PCI 终端设备", f"{v}占比",
        pctv, "①", "A", "2025_p2", data_year=2024, issue="1297", unit="占非 PCI 设备比重")
add("2025-p2-region", "2025", "非 PCI 终端设备", "非 PCI 设备主要流向",
    "二维码读码器 98.65% 销往亚太；dongle 亚太 46.90% / 拉美 44.09%；PIN pad 亚太 49.92% / 拉美 28.91% / 中东非洲 11.08%；非 PCI 设备 亚太 39.59% / 中东非洲 27.46% / 欧洲 17.85%；ECR 72.15% 亚太",
    "①", "A", "2025_p2", data_year=2024, issue="1297")

# ================================================================ 2026 版（载 2025 数据）
add("2026-global-total", "2026", "全球总量", "全球 PCI 认证 POS 终端出货量",
    "118.0 million（1.18 亿台）", "①", "A", "2026_main",
    value=118.0, unit="百万台", data_year=2025, issue="1319",
    cross=[{"grade": "B", "source_url": S["sunmi"]["url"], "source_type": S["sunmi"]["type"],
            "note": "商米公告与媒体转述同样称统计制造商合计出货 1.18 亿台（交叉验证通过）。"}])
add("2026-global-android", "2026", "全球总量", "Android 智能 POS 出货量",
    "70.9 million（占 60.10%）", "①", "A", "2026_main",
    value=70.9, unit="百万台", data_year=2025, issue="1319",
    cross=[{"grade": "B", "source_url": S["sunmi"]["url"], "source_type": S["sunmi"]["type"],
            "note": "商米公告称全球 1.18 亿台中 60.1% 为 Android（交叉验证通过）。"}])
add("2026-global-nonandroid", "2026", "全球总量", "非 Android POS 终端出货量",
    "47.1 million（占 39.90%）", "①", "A", "2026_main",
    value=47.1, unit="百万台", data_year=2025, issue="1319")

for rid, name, vol, share in [
    ("apac", "亚太 APAC", 57.4, "48.64%"),
    ("lac", "拉美与加勒比 LA&C", 21.3, "18.02%"),
    ("mea", "中东非洲 MEA", 17.6, "14.92%"),
    ("eur", "欧洲 Europe", 14.9, "12.64%"),
    ("us", "美国 US", 6.2, "5.22%"),
    ("ca", "加拿大 Canada", 0.6, "0.55%"),
]:
    add(f"2026-region-{rid}", "2026", "地区分布", f"{name} POS 终端出货量",
        f"{vol} million（占全球 {share}）", "①", "A", "2026_main",
        value=vol, unit="百万台", data_year=2025, issue="1319",
        notes=f"占比 {share}（原文直引）。")

add("2026-rank-1", "2026", "厂商排名", "全球第一：Newland Payment Technology（新大陆）",
    "2025 年全球出货第一；产品结构：安卓便携 550 万台 + 安卓桌面 3.2 万台 + 非安卓便携 500 万台 + 桌面 7.5 万台 + 无人值守 22.6 万台（非安卓 20.6 万 / 安卓 2 万）；前五目的地国家：中国、巴西、墨西哥、阿根廷、意大利",
    "①", "A", "2026_main", data_year=2025, issue="1319", vendor="Newland Payment Technology（新大陆）",
    notes="区域结构：拉美 37.18%、亚太 30.29%、中东非洲 14.01%、欧洲 13.95%、美国 4.08%、加拿大 0.49%。",
    cross=[{"grade": "B", "source_url": S["newland_ir"]["url"], "source_type": S["newland_ir"]["type"],
            "note": "新大陆投资者关系答复称据 2025 年尼尔森报告其 2024 年 POS 终端出货量位居全球第一（与本期口径一致）。"}])
add("2026-rank-2", "2026", "厂商排名", "全球第二：Sunmi Technology（商米）",
    "2025 年全球第二；全部为安卓设备；区域：亚太 36.73%、拉美 23.26%、欧洲 17.94%、中东非洲 15.27%、美国 5.89%、加拿大 0.91%",
    "①", "A", "2026_main", data_year=2025, issue="1319", vendor="Sunmi Technology（商米）",
    cross=[{"grade": "B", "source_url": S["sunmi"]["url"], "source_type": S["sunmi"]["type"],
            "note": "商米公告称含各类支付终端机市占 7.27%，全球第二；安卓出货占全球 12.1%，为安卓口径第一；欧洲市场第一（交叉验证通过）。"}])
add("2026-rank-3", "2026", "厂商排名", "全球第三：Centerm",
    "2025 年全球第三；产品结构：安卓便携 190 万台 + 安卓桌面 6 万台 + 非安卓便携 27 万台 + 安卓无人值守 620 万台；区域：亚太 65.36%、欧洲 11.90%、中东非洲 10.24%、拉美 5.83%、美国 5.24%、加拿大 1.43%",
    "①", "A", "2026_main", data_year=2025, issue="1319", vendor="Centerm（中文名待补）",
    status="待确认",
    notes="原文列出安卓无人值守终端 6.2 million 台，为其自身出货主体，与「支付终端」直觉差异大，疑为银行自助设备统计口径；引用前须回 Issue 1319 原表核对。")

add("2026-p2-total", "2026", "非 PCI 终端设备", "非 PCI 认证类 POS 设备出货量",
    "42.6 million（4260 万台）", "①", "A", "2026_p2",
    value=42.6, unit="百万台", data_year=2025, issue="1320")
for k, v, pctv in [("qr", "二维码及其他读卡器", "54.98%"), ("dongle", "dongle 型读卡器", "21.84%"),
             ("soundbox", "支付音箱 payment soundbox", "10.34%"),
             ("pinpad", "多通道与 PIN 输入/仅非接 PIN pad", "7.14%"),
             ("ecr", "ECR / EPOS 电子收银系统", "3.55%"),
             ("nonpci", "其他非 PCI 认证设备", "2.16%")]:
    add(f"2026-p2-mix-{k}", "2026", "非 PCI 终端设备", f"{v}占比",
        pctv, "①", "A", "2026_p2", data_year=2025, issue="1320", unit="占非 PCI 设备比重")
add("2026-p2-region", "2026", "非 PCI 终端设备", "非 PCI 设备主要流向",
    "二维码及其他读卡器 91.33% 销往亚太；dongle 拉美 51.56% / 亚太 32.72%；支付音箱 97.67% 亚太；PIN pad 亚太 39.27% / 拉美 24.38% / 中东非洲 18.98%；ECR 亚太 47.70%、美国 20.43%、欧洲 11.60%、中东非洲 10.94%、拉美 8.86%、加拿大 0.48%",
    "①", "A", "2026_p2", data_year=2025, issue="1320",
    notes="本期首次单列「支付音箱」品类。")

# ================================================================ ③ 本机构测算
def pct(a, b):
    return round((a - b) / b * 100, 2)

derived = [
    ("2025-global-yoy", "2025", "本机构测算", "全球出货量同比（2024 vs 2023）",
     f"{pct(128.1, 121.8):+.2f}%（128.1 vs 121.8 百万台）", "③", "A", "2025_main",
     2024, "1296", "由本期与上期官网原文数值计算。",
     "样本与统计基数可能随期变动，不可直接等同终端市场需求同比。"),
    ("2026-global-yoy", "2026", "本机构测算", "全球出货量同比（2025 vs 2024）",
     f"{pct(118.0, 128.1):+.2f}%（118.0 vs 128.1 百万台）", "③", "A", "2026_main",
     2025, "1319", "由本期与上期官网原文数值计算。",
     "同期安卓占比由 46.4% 升至 60.10%，下降与结构切换并存，不可单看总量下结论。"),
    ("2026-apac-yoy", "2026", "本机构测算", "亚太出货量同比（2025 vs 2024）",
     f"{pct(57.4, 71.7):+.2f}%（57.4 vs 71.7 百万台）", "③", "A", "2026_main",
     2025, "1319", "由两期官网原文数值计算。",
     "亚太占比 56.0% → 48.64%，需与厂商样本变化一并核查。"),
    ("2026-android-share-delta", "2026", "本机构测算", "安卓占比三年变化",
     "40.09% → 46.4% → 60.10%（2023 / 2024 / 2025 数据年）", "③", "A", "2026_main",
     2025, "1319", "三期官网原文占比直接连读。",
     "占比跃升主要来自非安卓机型退坡与统计样本变化，两种解释需分开验证。"),
    ("2026-total-both", "2026", "本机构测算", "含非 PCI 设备的终端设备合计",
     "160.6 million（118.0 PCI + 42.6 非 PCI）", "③", "A", "2026_main",
     2025, "1320", "两期原文数值相加。",
     "与只引用 PCI 口径的 118.0 百万台不可混用，引用时须写明是「仅 PCI」还是「含非 PCI」。"),
    ("2025-total-both", "2025", "本机构测算", "含非 PCI 设备的终端设备合计",
     "165.0 million（128.1 PCI + 36.9 非 PCI）", "③", "A", "2025_main",
     2024, "1297", "两期原文数值相加。", "引用时须写明是否含非 PCI 设备。"),
    ("2024-total-both", "2024", "本机构测算", "含非 PCI 设备的终端设备合计",
     "172.6 million（121.8 PCI + 50.8 非 PCI）", "③", "A", "2024_main",
     2023, "1275", "两期原文数值相加。", "引用时须写明是否含非 PCI 设备。"),
]
for eid, ed, sec, metric, vt, cal, gr, sk, dy, iss, note, nn in derived:
    add(eid, ed, sec, metric, vt, cal, gr, sk, data_year=dy, issue=iss, notes=note + " " + nn)

# ================================================================ 口径冲突与披露风险
CONFLICTS = [
    {
        "id": "risk-01",
        "level": "高",
        "topic": "「亚太占全球 35%」不是尼尔森口径",
        "detail": "市场研究机构对 POS 终端市场的收入型估算普遍给出「亚太约 35%」（2024 年，北美 26%、欧洲 25%、拉美 8%、中东非洲 6%）；而尼尔森出货量口径下亚太占比为 50.71%（2023）/ 56.0%（2024）/ 48.64%（2025）。两者一为收入口径、一为台数口径，混用会直接导致对外数据失真。",
        "action": "对外引用必须同时写明口径（台数/收入）、数据年与来源等级；禁止直接说「亚太占全球 35%」。",
        "related": ["2024-region-apac", "2025-region-apac", "2026-region-apac"],
    },
    {
        "id": "risk-02",
        "level": "高",
        "topic": "2025 版原文中东非洲区域数字疑似复制错误",
        "detail": "Issue 1296 原文描述新大陆区域结构时写：Europe 13.52%（含安卓 18.28%），Middle East–Africa 13.52%（含安卓 18.28%），两段数值完全一致，疑为出版方排版复制错误。",
        "action": "引用新大陆 2024 年区域结构时，中东非洲一段标注「原文存疑，待核 Issue 1296 原表」，或直接不引用该段。",
        "related": ["2025-rank-1"],
    },
    {
        "id": "risk-03",
        "level": "高",
        "topic": "同一厂商两个口径会得出两个名次",
        "detail": "商米 2025 年安卓支付终端出货量占全球 12.1%（安卓口径全球第一），若计入各类支付终端机则市占 7.27%（总口径全球第二）。新大陆总出货第一、安卓第一。引用时必须带口径标签，否则「谁第一」无法成立。",
        "action": "所有厂商名次条目必须同时给出指标口径（总出货 / 安卓出货 / 地区 / 产品形态）。",
        "related": ["2026-rank-1", "2026-rank-2"],
    },
    {
        "id": "risk-04",
        "level": "中",
        "topic": "总量下降不等于需求下降",
        "detail": "全球 PCI 终端出货量 121.8M（2023）→ 128.1M（2024）→ 118.0M（2025），2025 年同比 -7.89%；同期安卓占比由 40.09% 升至 60.10%，非安卓机型由 73.0M 降至 47.1M。总量下滑与非安卓机型退坡、统计样本变化高度相关。",
        "action": "对外不要讲「全球 POS 市场萎缩」，应讲「安卓化替代 + 统计口径调整」；同比结论须由本机构测算（③）标注。",
        "related": ["2026-global-yoy", "2026-android-share-delta"],
    },
    {
        "id": "risk-05",
        "level": "中",
        "topic": "非 PCI 设备被单列，合计口径易被重复计算",
        "detail": "二维码读码器、dongle、ECR、PIN pad、非 PCI 设备等在正文中被明确排除，需在 Part 2 期号（1275 / 1297 / 1320）单独看。2025 数据年非 PCI 设备 42.6M，若与 PCI 口径 118.0M 相加得 160.6M，本机构口径尚未验证是否与出版方「总终端市场」定义一致。",
        "action": "所有总量数字必须注明是「仅 PCI 认证终端」还是「含非 PCI 设备」。",
        "related": ["2026-total-both", "2026-p2-total"],
    },
    {
        "id": "risk-06",
        "level": "中",
        "topic": "第三方转述数字需回原文核对",
        "detail": "华智融 NEWPOS「全球第六、亚太第三、734.6 万台、份额 5.73%」来自厂商新闻稿转述，非出版方原文；出版方官网公开文仅披露全球前三。",
        "action": "该条目在对外材料中标注来源等级 B，引用前须回 Issue 1296 完整排名表核对。",
        "related": ["2025-rank-6-newpos"],
    },
    {
        "id": "risk-07",
        "level": "中",
        "topic": "无人值守终端统计口径影响厂商名次",
        "detail": "2025 数据年 Centerm 出货主体为安卓无人值守终端 6.2M 台（银行自助设备属性强），与「支付终端」直觉差异大，显著影响其第三名排名的含金量。",
        "action": "做厂商对标时应区分「支付受理终端」与「无人值守/自助设备」两类，不可直接横比。",
        "related": ["2026-rank-3"],
    },
    {
        "id": "risk-08",
        "level": "低",
        "topic": "报告名称易与 Nielsen / NielsenIQ 混淆",
        "detail": "中文行业通称《尼尔森报告》，英文原名 The Nilson Report（nilsonreport.com），是卡支付行业刊物，与零售研究机构 Nielsen / NielsenIQ 无关。公开渠道中大量同名结果为 UX 启发式或招聘作业，检索时须加限定词。",
        "action": "对外文件首次出现时标注英文原名与官网地址。",
        "related": [],
    },
]

# ================================================================ 同刊相邻栏目
COVERAGE = [
    {
        "edition": "2024",
        "issue_main": "1274",
        "issue_p2": "1275",
        "coverage": [
            {"article": "POS Terminal Manufacturer Shipments Worldwide（载 2023 数据）", "issue": "1274",
             "published": "2024-11-19", "url": S["2024_main"]["url"], "status": "公开"},
            {"article": "POS Devices in 2023 — Part 2（非 PCI 设备，载 2023 数据）", "issue": "1275",
             "published": "2024-12-03", "url": S["2024_p2"]["url"], "status": "公开"},
        ],
        "other_topics": "本期其余栏目（发卡、收单、卡产品等）官网公开文未逐条收录，待补；完整目录见 Issue 1274 订阅版。",
    },
    {
        "edition": "2025",
        "issue_main": "1296",
        "issue_p2": "1297",
        "coverage": [
            {"article": "POS Terminal Manufacturer Shipments Worldwide — 2024（载 2024 数据）", "issue": "1296",
             "published": "2025-11-19", "url": S["2025_main"]["url"], "status": "公开"},
            {"article": "POS Device Shipments — Part 2（载 2024 数据）", "issue": "1297",
             "published": "2025-12-08", "url": S["2025_p2"]["url"], "status": "公开"},
        ],
        "other_topics": "同刊相邻栏目（待补期号）：全球支付卡制造商出货 2024、Top 150 借记卡发卡行 2024、150 大信用卡组合 2024、国内单发卡市场第 7 年普查（72 家）、亚太 50 大发卡行 2024、加拿大卡组织与网络 2024。",
    },
    {
        "edition": "2026",
        "issue_main": "1319",
        "issue_p2": "1320",
        "coverage": [
            {"article": "POS Terminal Manufacturer Shipments Worldwide — 2025（载 2025 数据）", "issue": "1319",
             "published": "2026-12-08", "url": S["2026_main"]["url"], "status": "公开"},
            {"article": "POS Device Shipments 2025 — Part 2（载 2025 数据）", "issue": "1320",
             "published": "2026-12-22", "url": S["2026_p2"]["url"], "status": "公开"},
            {"article": "Top 150 Credit Card Issuers — 2025", "issue": "1317",
             "published": "2026-12（期号来自官网目录）", "url": "https://nilsonreport.com/articles-by-regions/asia-pacific",
             "status": "公开（摘要）"},
            {"article": "Payment Card Manufacturer Shipments — 2025（全球 37.1 亿张）", "issue": "待补",
             "published": "2026-12", "url": "https://nilsonreport.com/area-of-interest/payment-card-issuing/",
             "status": "公开（摘要）"},
            {"article": "Worldwide Card Acceptance Locations for Global Brands — 2026", "issue": "待补",
             "published": "2026-12-22", "url": "https://nilsonreport.com/articles/worldwide-card-acceptance-locations-for-global-brands-2026/",
             "status": "公开（摘要）"},
        ],
        "other_topics": "全球发卡行购买额 Top 150（2025）、150 大信用卡组合（2025）、亚太 50 大发卡行（2025）、支付卡欺诈损失（2025 全球购买额与现金额合计 53.341 万亿美元，同比 +2.7%）、美国消费者支付系统与 PCE 预测（2025）、加拿大卡组织与网络（2025，Issue 1303）。",
    },
]

# ================================================================ 汇总
META = {
    "title": "《尼尔森报告》POS 终端出货量年度报告 · 2024 / 2025 / 2026 三期梳理",
    "publisher": "The Nilson Report（nilsonreport.com）",
    "publisher_note": "中文支付行业通称《尼尔森报告》，英文原名为 The Nilson Report，与零售研究机构 Nielsen / NielsenIQ 无关。",
    "scope": "以该刊年度 POS 终端制造商出货量调查为主线（各期主文 + 非 PCI 设备 Part 2），并收录同刊相邻栏目的公开摘要。",
    "ref_date": "2026-12-25",
    "axis_definition": {
        "edition": "报告发布年（2024 / 2025 / 2026 三期）",
        "data_year": "该期正文所载的出货数据年份（依次为 2023 / 2024 / 2025）",
        "issue": "该期主文与 Part 2 在刊内的期号（1274/1275、1296/1297、1319/1320）",
    },
    "caliber_legend": {
        "①": "报告原文：数值直接出自尼尔森报告正文（含厂商公告转述的报告数值）",
        "②": "重建版：公开渠道转述或汇总，口径可能不自洽",
        "③": "本机构测算：由两期及以上原文数值计算得出",
    },
    "grade_legend": {
        "A": "出版方官网原文（nilsonreport.com）",
        "B": "厂商官方公告 / 权威财经媒体一手报道",
        "C": "第三方聚合页与百科词条，仅作背景线索，不作数据引用",
    },
    "limits": [
        "报告完整版与完整排名表位于付费墙内（Issue 1274 / 1296 / 1319 及 Part 2 期号），本库仅收录出版方官网免费公开文章正文。",
        "各期全球厂商完整 TOP 名单与份额表未公开，公开文最多给出前三与各区域领先厂商。",
        "2024 版（载 2023 数据）官网公开文未披露全球厂商排序，该项列为待补。",
        "厂商中文译名除有公开来源支撑者外一律标「待补」，禁止凭印象回填。",
    ],
    "counts": {},
}

data = {
    "meta": META,
    "editions": EDITIONS,
    "entries": ENTRIES,
    "conflicts": CONFLICTS,
    "coverage": COVERAGE,
}
META["counts"] = {
    "editions": len(EDITIONS),
    "entries": len(ENTRIES),
    "conflicts": len(CONFLICTS),
    "sources": len({e["source_url"] for e in ENTRIES}),
}

import csv
COLS = ["id", "edition", "data_year", "issue", "section", "vendor", "metric", "value_text",
        "unit", "caliber", "grade", "status", "source_type", "source_published",
        "source_url", "local_raw", "notes"]
csv_path = os.path.join(BASE, "data", "nilson_pos_2024_2026.csv")
with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
    w = csv.DictWriter(f, fieldnames=COLS, extrasaction="ignore", lineterminator="\n")
    w.writeheader()
    for e in ENTRIES:
        w.writerow(e)
print(f"written: {csv_path}")

out = os.path.join(BASE, "data", "nilson_pos_2024_2026.json")
with open(out, "w", encoding="utf-8") as f:
    json.dump(data, f, ensure_ascii=False, indent=1)

print(f"written: {out}")
print(f"editions={len(EDITIONS)} entries={len(ENTRIES)} conflicts={len(CONFLICTS)} sources={META['counts']['sources']}")
by_ed = {}
for e in ENTRIES:
    by_ed[e["edition"]] = by_ed.get(e["edition"], 0) + 1
print("entries per edition:", by_ed)
grades = {}
for e in ENTRIES:
    grades[e["grade"]] = grades.get(e["grade"], 0) + 1
print("grades:", grades)
cal = {}
for e in ENTRIES:
    cal[e["caliber"]] = cal.get(e["caliber"], 0) + 1
print("caliber:", cal)
