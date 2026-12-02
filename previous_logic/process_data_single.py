#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
process_data_single.py — 单期(无同比对比)数据处理脚本
==================================================
适用场景: 只有一期数据 (没有上一年同期数据可比), 但要求产出的
10 张 ADS 表结构与"双期对比版" process_data_compare.py 完全一致
(含 period_granularity / mom_growth_rate / yoy_growth_rate 等字段),
方便以后有了对比期数据时可以直接 UNION 合并进同一批表。

复用方式: 直接从 process_data_compare.py 里 import process_one_period()
(该函数本身与是否双期对比无关, 只处理"单一份 Excel -> 10张表"的核心逻辑,
包括这次新增的"省内客源市"指标, 也已经内置在这个函数里)

本次: 大金湖  只有 2026年上半年数据, 无 2025年同期数据
"""

import os
import json
from process_data_compare import process_one_period

# ========== 本次处理配置 ==========
INPUT_FILE = "lhs_2026.xlsx"
SCENIC_ID = "PFTSCA01011269"
SCENIC_NAME = "龙虎山旅游景区"
PERIOD_GRANULARITY = "2026H1"  # 标准化半年度标识 (实际统计区间: 2026年3月2日-8月31日)

OUTPUT_DIR = "single_csv_output"
os.makedirs(OUTPUT_DIR, exist_ok=True)


def main():
    # anchor_city_full=None -> 函数内部自动取本期占比最高的常驻城市作为本地锚点
    tables, payload = process_one_period(
        INPUT_FILE, SCENIC_ID, SCENIC_NAME,
        anchor_city_full=None,
        period_granularity=PERIOD_GRANULARITY,
    )

    # ---- 补充增长率字段, 保持表结构与"双期对比版"完全一致 ----
    # 单期没有更早数据可比, 统一记 0 (与对比版"较早一期"的处理惯例保持一致)
    KPI_TABLE = "ads_scenic_customer_insight_kpi_mo"
    tables[KPI_TABLE]["mom_growth_rate"] = 0.0

    SRC_TABLE = "ads_scenic_customer_insight_source_ranking_mo"
    tables[SRC_TABLE]["yoy_growth_rate"] = 0.0

    PREF_TABLE = "ads_scenic_customer_insight_visit_preference_mo"
    tables[PREF_TABLE]["yoy_growth_rate"] = 0.0

    for tbl, df in tables.items():
        df.to_csv(f"{OUTPUT_DIR}/{tbl}.csv", index=False, encoding="utf-8-sig")

    with open(f"{OUTPUT_DIR}/dashboard.json", "w", encoding="utf-8") as fp:
        json.dump(payload, fp, ensure_ascii=False, indent=2)

    print(f"✅ 单期处理完成: {SCENIC_NAME} ({SCENIC_ID}, {PERIOD_GRANULARITY})")
    print(f"   已输出 {len(tables)} 张 ADS 表到 ./{OUTPUT_DIR}/")
    print(f"   本地锚点城市: {payload['anchor_city']}")


if __name__ == "__main__":
    main()
