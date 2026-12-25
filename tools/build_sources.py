#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""从数据集生成来源清单 sources/source_list.md（保证与 data JSON 同源，不手工漂移）。"""
import json
import os
from collections import OrderedDict

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
with open(os.path.join(BASE, "data", "nilson_pos_2024_2026.json"), encoding="utf-8") as f:
    D = json.load(f)

srcs = OrderedDict()
for e in D["entries"]:
    k = e["source_url"]
    if k not in srcs:
        srcs[k] = {
            "url": k, "type": e["source_type"], "published": e["source_published"],
            "issue": e["source_issue"], "raw": e["local_raw"], "grade": e["grade"],
            "caliber": e["caliber"], "editions": [], "ids": [], "cross": [],
        }
    s = srcs[k]
    if e["edition"] not in s["editions"]:
        s["editions"].append(e["edition"])
    s["ids"].append(e["id"])
    for x in e.get("cross_check", []):
        s["cross"].append(x)

lines = []
lines.append("# 来源清单\n")
cross_urls = {x["source_url"] for e in D["entries"] for x in e.get("cross_check", [])}
lines.append(f"基准日 REF = {D['meta']['ref_date']} ｜ 条目直接引用来源 {len(srcs)} 个 ｜ 交叉验证来源 {len(cross_urls)} 个 ｜ 合计 {len(set(srcs) | cross_urls)} 个 ｜ "
             f"条目 {len(D['entries'])} 条 ｜ 分级 A×"
             f"{sum(1 for e in D['entries'] if e['grade']=='A')} / B×"
             f"{sum(1 for e in D['entries'] if e['grade']=='B')} / C×"
             f"{sum(1 for e in D['entries'] if e['grade']=='C')}\n")
lines.append("## 分级与口径口径（与 README 一致）\n")
lines.append("| 级别 | 含义 |")
lines.append("|---|---|")
for k, v in D["meta"]["grade_legend"].items():
    lines.append(f"| {k} | {v} |")
lines.append("")
for k, v in D["meta"]["caliber_legend"].items():
    lines.append(f"- **{k}** {v}")
lines.append("")
lines.append("## 来源逐条\n")
for i, (url, s) in enumerate(srcs.items(), 1):
    ed = "、".join(f"{e} 版" for e in s["editions"])
    lines.append(f"### S{i}. {s['type']}\n")
    lines.append(f"- **URL**：<{url}>")
    lines.append(f"- **发布方**：The Nilson Report（nilsonreport.com）" if "nilsonreport" in url
                 else f"- **发布方**：{s['type'].split('（')[0]}")
    lines.append(f"- **发布日期**：{s['published']}")
    lines.append(f"- **期号**：{s['issue']}")
    lines.append(f"- **分级 / 口径**：{s['grade']} 级 · {s['caliber']}")
    lines.append(f"- **覆盖期次**：{ed}")
    lines.append(f"- **本地原文存档**：`{s['raw']}`" if s["raw"] else "- **本地原文存档**：待补（未存档）")
    lines.append(f"- **引用条目**：{len(s['ids'])} 条（{s['ids'][0]} … {s['ids'][-1]}）")
    if s["cross"]:
        lines.append("- **交叉验证**：")
        for x in s["cross"]:
            lines.append(f"  - {x['grade']} 级｜{x['source_type']}｜<{x['source_url']}>｜{x['note']}")
    lines.append("")

lines.append("## 交叉验证来源（不作为条目主来源）\n")
lines.append("| URL | 类型 | 用于验证 |")
lines.append("|---|---|---|")
seen_c = set()
for e in D["entries"]:
    for x in e.get("cross_check", []):
        if x["source_url"] in seen_c:
            continue
        seen_c.add(x["source_url"])
        lines.append(f"| <{x['source_url']}> | {x['source_type']} | {x['note']} |")
lines.append("")

lines.append("## 检索与抓取方式\n")
lines.append("- 出版方站点开放 WordPress REST API，无需鉴权即可取公开文章正文：")
lines.append("  `https://nilsonreport.com/wp-json/wp/v2/articles/<id>?_fields=id,date,title,link,content,excerpt`")
lines.append("- 文章全量索引：`https://nilsonreport.com/wp-json/wp/v2/articles?search=POS&per_page=100`")
lines.append("- 本期六篇原始响应已存档于 `raw/nr_article_<id>.json`，正文纯文本存档于 `raw/<id>_<slug>.txt`。")
lines.append("- 付费墙内的完整排名表与图表不公开获取；本清单不含任何绕过订阅的内容。")
lines.append("")

out = os.path.join(BASE, "sources", "source_list.md")
with open(out, "w", encoding="utf-8") as f:
    f.write("\n".join(lines))
print(f"written: {out}  sources={len(srcs)}")
