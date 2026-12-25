#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
生成缺口登记表 sources/gap_register.md。

原则（沿用本机构归档纪律）：
  * 缺失写「待补」，存疑写「待确认」，不得以推测值回填
  * 每条缺口写清：缺什么 / 卡在哪 / 补齐后怎么做
  * 表格从 data/nilson_pos_2024_2026.json 实时生成，不手工维护
"""
import json
import os

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
with open(os.path.join(BASE, "data", "nilson_pos_2024_2026.json"), encoding="utf-8") as f:
    D = json.load(f)

E = D["entries"]
L = []
L.append("# 缺口登记（截至基准日保持「待补」）\n")
L.append(f"基准日 REF = {D['meta']['ref_date']} ｜ 结论：用户确认**无订阅原件**，"
         "以下缺口按现状保持待补 / 待确认状态，不做推测性回填。\n")

# 1 条目级缺口
L.append("## 一、条目级缺口\n")
L.append("| 条目 ID | 期次 | 状态 | 缺什么 | 卡在哪 | 补齐后动作 |")
L.append("|---|---|---|---|---|---|")
FIX = {
    "2024-global-top": ("2023 年全球厂商完整排名与份额表",
                        "出版方 Issue 1274 完整版（付费墙内）",
                        "取得原表后回填名次与份额，`grade` 升 A，`local_raw` 指向本地存档"),
    "2026-rank-3": ("Centerm 出货结构中安卓无人值守终端 620 万台的口径确认",
                    "出版方 Issue 1319 原表未公开该分项统计口径",
                    "核对原表后在 `notes` 写明是否含银行自助设备，状态改「已核」或改判"),
}
for e in E:
    if e["status"] == "已核":
        continue
    lack, block, action = FIX.get(e["id"], ("待补", "待补", "待补"))
    L.append(f"| `{e['id']}` | {e['edition']} 版 | **{e['status']}** | {lack} | {block} | {action} |")
L.append("")

# 2 期号待补
L.append("## 二、期号待补\n")
L.append("| 位置 | 内容 | 说明 |")
L.append("|---|---|---|")
for e in E:
    if e["issue"] == "待补":
        L.append(f"| 条目 `{e['id']}` | {e['vendor']}（{e['source_type']}） | "
                 "该条为厂商新闻稿转述，出版方公开文未披露其名次，期号需回 Issue 1296 原表确认 |")
for c in D["coverage"]:
    for a in c["coverage"]:
        if a["issue"] == "待补":
            L.append(f"| {c['edition']} 版栏目 | {a['article']} | 官网公开摘要可得，"
                     "但该条目所属期号需回该刊当期目录页确认 |")
L.append("")

# 3 厂商中文译名待补
L.append("## 三、厂商中文译名待补\n")
vendors = {}
for e in E:
    if e["vendor"] and "待补" in e["vendor"]:
        vendors.setdefault(e["vendor"], []).append(e["id"])
L.append("出版方原文使用英文公司名，本库对无公开来源支撑的中文译名一律标「待补」，禁止凭印象回填。\n")
L.append("| 原文主体 | 涉及条目 | 补齐方式 |")
L.append("|---|---|---|")
for v, ids in sorted(vendors.items()):
    L.append(f"| {v} | {len(ids)} 条（{ids[0]} … {ids[-1]}） | "
             "以厂商官网/招股书/公开工商信息为准，回填后同步 `tools/build_dataset.py` |")
L.append("")

# 4 原文存疑
L.append("## 四、原文存疑（非缺口，但需在引用时规避）\n")
L.append("| 条目 | 存疑点 | 引用规则 |")
L.append("|---|---|---|")
L.append("| `2025-rank-1` | Issue 1296 描述新大陆区域结构时，中东非洲段（13.52% / 安卓 18.28%）"
         "与欧洲段完全相同，疑为出版方复制错误 | 对外不引用该段；若必须引用，标注"
         "「原文存疑，待核 Issue 1296 原表」 |")
L.append("")

# 5 覆盖边界
L.append("## 五、覆盖边界（结构性限制，非待办）\n")
for x in D["meta"]["limits"]:
    L.append(f"- {x}")
L.append("")

out = os.path.join(BASE, "sources", "gap_register.md")
with open(out, "w", encoding="utf-8") as f:
    f.write("\n".join(L))

gaps = sum(1 for e in E if e["status"] != "已核")
print(f"written: {out}  条目级缺口 {gaps} 条 | 译名待补主体 {len(vendors)} 个")
