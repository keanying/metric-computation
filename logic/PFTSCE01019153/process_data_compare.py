#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
黔灵山 (PFTSCE01019153) 客群数据加工 — 同比对比版
==================================================
输入: src_data/PFTSCE01019153/  (2025-1-1至6-30, 2026-1-1至6-30 两份 Excel)
输出: sink_data/PFTSCE01019153/ (10 张 ADS 表 CSV + dashboard_compare.json + dashboard.html)
      加 --to-mysql 时, 同时把 10 张表写入远程 MySQL (连接配置见 common/db_config.py)

运行 (在仓库根目录):
    python3 logic/PFTSCE01019153/process_data_compare.py                 # 只产出 CSV
    python3 logic/PFTSCE01019153/process_data_compare.py --to-mysql      # CSV + 写远程库
    python3 logic/PFTSCE01019153/process_data_compare.py --to-mysql --create-tables  # 远程表不存在时自动建表

以 previous_logic/process_data_compare.py 为基础, 10 张 ADS 表字段保持完全一致,
两期数据 UNION 进同一套表, 用 period_granularity (2025H1 / 2026H1) 区分。

针对本景区数据特点所做的调整 (与历史逻辑的差异):
  1. 出游季节 KPI 不再写死 "4月峰值 / 10月次峰":
     黔灵山客群出游月份覆盖度第一、二名是 02月(春节) 和 05月(五一),
     这里改为从锚定期(2026H1)动态取 Top2 月份, 两期都按同样的月份取值,
     保证 metric_name 一致、同比可比。
  2. 常驻城市V2 中有一批数值为 "-" 的城市 (台湾省各市、新疆双河市等, 平台脱敏/样本过少),
     历史逻辑会把它们按 0 计入客源省份/城市排名, 产生 0% 的尾部噪声行,
     这里在客源排名 (source_ranking / source_distribution) 中剔除。
  3. "XX省-其他" 这类城市, 城市名展示为 "XX省其他", 避免多个省份的 "其他" 重名。
  4. 新增次级 KPI "寺庙道观偏好": 黔灵山景区内有弘福寺, 该偏好 TGI 显著高于大盘 (约 2-3 倍),
     作为本景区特色指标补充 (只是 KPI 表多一行, 不改表结构)。
"""

import argparse
import json
import re
import sys
from pathlib import Path

import pandas as pd

# ========== 本次处理配置 ==========
SCENIC_ID = "PFTSCE01019153"
SCENIC_NAME = "黔灵山"

REPO_ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO_ROOT))  # 便于 import common.mysql_client
SRC_DIR = REPO_ROOT / "src_data" / SCENIC_ID
OUTPUT_DIR = REPO_ROOT / "sink_data" / SCENIC_ID
DASHBOARD_TEMPLATE = REPO_ROOT / "previous_logic" / "dashboard.html"

PERIODS = [
    {"file": "黔灵山2025-1-1至6-30_568658.xlsx", "suffix": "2025H1", "label": "2025年1月1日-6月30日"},
    {"file": "黔灵山2026-1-1至6-30_568657.xlsx", "suffix": "2026H1", "label": "2026年1月1日-6月30日"},
]
ANCHOR_PERIOD_INDEX = 1  # 用较新一期 (2026H1) 确定本地锚点城市 & 出游峰值月份


# ========== 工具函数 ==========
def pct_to_float(x):
    if pd.isna(x):
        return 0.0
    s = str(x).strip().replace("%", "")
    if s in ("", "-"):
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def is_masked(x):
    """数值为 '-' (平台脱敏 / 样本过少), 区别于真实的 0"""
    return pd.isna(x) or str(x).strip() in ("", "-")


def safe_int(x, default=0):
    try:
        return int(x)
    except (TypeError, ValueError):
        return default


# ========== 配置块 (业务口径, 与历史逻辑一致) ==========
HIGH_CONSUME_BUCKETS = ["次高", "高"]
BACHELOR_PLUS_BUCKETS = ["本科", "硕士", "博士"]
HIGH_FOOD_BUCKETS = ["101-150元", "151-200元", "201-300元", "301-500元", "500元以上"]
MID_HIGH_HOTEL_BUCKETS = ["451-600元", "601-800元", "801-1000元"]
LUXURY_HOTEL_BUCKETS = ["1001-1500元", "1501-2000元", "2000元以上"]
MID_HIGH_PHONE_BUCKETS = ["4001-5000", "5001-6000", "6001-7000",
                          "7001-8000", "8001-9000", "9001-10000", ">10000"]
MID_AGE_RAW_BUCKETS = ["31-35", "36-40", "41-45", "46-60"]
YOUNG_AGE_RAW_BUCKETS = ["18-24", "25-30"]

NEW_AGE_ORDER = ["00-17", "18-30", "31-45", "46-60", "60以上"]
AGE_REMAP = {
    "0-17": "00-17",
    "18-24": "18-30", "25-30": "18-30",
    "31-35": "31-45", "36-40": "31-45", "41-45": "31-45",
    "46-60": "46-60",
    "61以上": "60以上",
}

edu_order = ["小学", "初高中", "大专", "本科", "硕士及以上"]
EDU_REMAP = {
    "初中": "初高中", "高中": "初高中",
    "硕士": "硕士及以上", "博士": "硕士及以上",
}

stage_order = ["中学生", "大学生", "上班族", "自由职业", "退休"]
consume_order = ["低", "次低", "中", "次高", "高"]
food_order = ["50元以内", "51-100元", "101-150元", "151-200元", "201-300元", "301-500元", "500元以上"]
hotel_order = ["150元以内", "151-300元", "301-450元", "451-600元", "601-800元",
               "801-1000元", "1001-1500元", "1501-2000元", "2000元以上"]
phone_order = ["0-1000", "1001-2000", "2001-3000", "3001-4000", "4001-5000",
               "5001-6000", "6001-7000", "7001-8000", "8001-9000", "9001-10000", ">10000"]
month_order = [f"{i:02d}月" for i in range(1, 13)]
dist_order = ["无出游", "近途", "中途", "长途"]

# 出游月份 -> 季节/节假日解读 (用于动态峰值月 KPI)
MONTH_SEASON = {
    "01月": "冬季/寒假", "02月": "春节假期", "03月": "早春踏青",
    "04月": "春游季", "05月": "五一小长假", "06月": "初夏/端午",
    "07月": "暑期", "08月": "暑期", "09月": "初秋",
    "10月": "国庆秋游季", "11月": "深秋", "12月": "冬季/元旦",
}


def safe_sum(df_sub, keys, kpi_label=""):
    total = 0.0
    missing = []
    for k in keys:
        row = df_sub[df_sub["标签值"] == k]
        if len(row) == 0:
            missing.append(k)
        else:
            total += float(row["数值_num"].iloc[0])
    if missing:
        print(f"⚠️  [{kpi_label}] 缺失档位: {missing}, 已按 0 计算")
    return total


def tgi_qualifier(tgi):
    if tgi == 100:
        return "持平大盘"
    if tgi >= 150:
        return "大幅高于大盘"
    if tgi >= 120:
        return "高于大盘"
    if tgi >= 105:
        return "略高于大盘"
    if tgi >= 95:
        return "接近大盘"
    if tgi >= 80:
        return "略低于大盘"
    return "低于大盘"


def insight_for(df_sub, key, base_text):
    row = df_sub[df_sub["标签值"] == key]
    if len(row) == 0:
        return base_text
    tgi = int(row["TGI"].iloc[0])
    if tgi == 0:
        return base_text
    return f"{base_text} {tgi_qualifier(tgi)}"


def rebucket_generic(df_sub, mapping, order):
    temp = df_sub.copy()
    temp["_bucket"] = temp["标签值"].map(lambda v: mapping.get(v, v))
    grouped = temp.groupby("_bucket").agg(
        数值_num=("数值_num", "sum"),
        对照_num=("对照_num", "sum"),
    ).reindex(order).reset_index()
    grouped.columns = ["标签值", "数值_num", "对照_num"]
    grouped["TGI"] = grouped.apply(
        lambda r: round(r["数值_num"] / r["对照_num"] * 100) if r["对照_num"] > 0 else 0,
        axis=1
    )
    return grouped[["标签值", "数值_num", "TGI", "对照_num"]]


def with_scenic(df, scenic_id, scenic_name, period_granularity="N"):
    df = df.copy()
    df.insert(0, "scenic_id", scenic_id)
    df.insert(1, "scenic_name", scenic_name)
    df.insert(2, "period_granularity", period_granularity)
    return df


def build_long(df, level_name):
    out = df[["标签值", "数值_num", "TGI", "对照_num"]].copy()
    out.columns = ["tag_value", "proportion", "tgi", "national_baseline"]
    out["metric_level"] = level_name
    return out


def sorted_by_order(df, order_list):
    df = df.copy()
    df["_k"] = df["标签值"].apply(lambda v: order_list.index(v) if v in order_list else 99)
    return df.sort_values("_k")


def city_display_name(full_name):
    """'贵州省-贵阳市' -> '贵阳市';  'XX省-其他' -> 'XX省其他' (避免重名)"""
    prov, _, city = full_name.partition("-")
    city = city or prov
    return f"{prov}其他" if city == "其他" else city


def load_tag_sheet(input_file):
    df_tag = pd.read_excel(input_file, sheet_name="A10-人群画像分析")
    df_tag["数值_num"] = df_tag["数值"].apply(pct_to_float)
    df_tag["对照_num"] = df_tag["对照地区数值"].apply(pct_to_float)
    df_tag["TGI"] = df_tag["TGI"].apply(safe_int)
    return df_tag


def detect_anchor(input_file):
    """从锚定期取: 本地锚点城市 (常驻城市占比 Top1) + 出游峰值/次峰月份 (出游月份覆盖度 Top2)"""
    df_tag = load_tag_sheet(input_file)
    city = df_tag[df_tag["标签名称"] == "常驻城市V2"]
    anchor_city_full = city.nlargest(1, "数值_num").iloc[0]["标签值"]
    month = df_tag[(df_tag["标签大类"] == "旅行偏好") & (df_tag["标签名称"] == "出游月份")]
    peak_months = month.nlargest(2, "数值_num")["标签值"].tolist()
    return anchor_city_full, peak_months


# ========================================================
# 核心处理函数: 处理单一周期, 返回 10 张表 (DataFrame) + payload (dict)
# ========================================================
def process_one_period(input_file, scenic_id, scenic_name, anchor_city_full, peak_months,
                       period_granularity="N"):
    sheets = pd.read_excel(input_file, sheet_name=None)
    df_loc = sheets["F61-职住地分析"].copy()
    df_poi = sheets["F120-热门到访地点分析"].copy()
    df_tag = load_tag_sheet(input_file)

    df_loc["占比_num"] = df_loc["占比"].apply(pct_to_float)

    def pick(cat, name):
        return df_tag[(df_tag["标签大类"] == cat) & (df_tag["标签名称"] == name)].copy()

    def get(df, key, col="数值_num"):
        row = df[df["标签值"] == key]
        return row[col].iloc[0] if len(row) else 0

    gender = pick("基础属性", "性别")
    age_raw = pick("基础属性", "年龄")
    edu = pick("基础属性", "学历")
    stage = pick("基础属性", "人生阶段")
    city = pick("基础属性", "常驻城市V2")
    biz = pick("基础属性", "活跃商圈v2")

    commute = pick("财富属性", "通勤方式")
    hotel_cost = pick("财富属性", "酒店消费水平")
    food_cost = pick("财富属性", "餐饮消费水平")
    nat_consume = pick("财富属性", "全国消费水平v2")
    has_car = pick("财富属性", "是否有车v2")
    income = pick("财富属性", "收入水平等级")

    travel_dist = pick("旅行偏好", "旅游距离")
    travel_month = pick("旅行偏好", "出游月份")

    pref_food = pick("到访偏好", "美食")
    pref_shop = pick("到访偏好", "购物")
    pref_hotel = pick("到访偏好", "酒店宾馆")
    pref_scene = pick("到访偏好", "旅游景点")

    phone = pick("设备偏好", "手机价格（分段）v2")
    kid = pick("精选人群", "有孩一族")

    # [本景区调整] 剔除数值为 "-" 的脱敏城市, 不参与客源排名
    masked_city = city["数值"].apply(is_masked)
    if masked_city.any():
        print(f"   ℹ️  {period_granularity}: 剔除 {int(masked_city.sum())} 个数值为 '-' 的常驻城市: "
              f"{city.loc[masked_city, '标签值'].tolist()}")
    city_valid = city[~masked_city].copy()

    anchor_city_name = city_display_name(anchor_city_full)
    local_ratio = get(city, anchor_city_full)

    age_5 = rebucket_generic(age_raw, AGE_REMAP, NEW_AGE_ORDER)
    edu_agg = rebucket_generic(edu, EDU_REMAP, edu_order)

    # [本景区调整] 出游季节 KPI 按锚定期 Top2 月份动态生成
    peak_m, sub_peak_m = peak_months
    peak_label = f"{int(peak_m[:2])}月出游峰值"
    sub_peak_label = f"{int(sub_peak_m[:2])}月出游次峰"

    # ---- KPI ----
    KPI_ROWS = [
        ("核心", "客源构成", "本地客群占比", round(local_ratio, 2), "%", 100,
            f"{anchor_city_name}常驻人口 {tgi_qualifier(100)}"),
        ("核心", "客源构成", "长途游客占比", round(get(travel_dist, "长途"), 2), "%",
            int(get(travel_dist, "长途", "TGI")), insight_for(travel_dist, "长途", "远途客群")),
        ("核心", "人群属性", "上班族占比", round(get(stage, "上班族"), 2), "%",
            int(get(stage, "上班族", "TGI")), insight_for(stage, "上班族", "主力消费人群")),
        ("核心", "人群属性", "有孩家庭占比", round(get(kid, "是"), 2), "%",
            int(get(kid, "是", "TGI")), insight_for(kid, "是", "亲子家庭客群")),
        ("核心", "学历构成", "本科及以上学历", round(safe_sum(edu, BACHELOR_PLUS_BUCKETS, "本科及以上"), 2), "%", 0, "高学历客群占比"),
        ("核心", "消费水平", "中高消费人群", round(safe_sum(nat_consume, HIGH_CONSUME_BUCKETS, "中高消费"), 2), "%", 0, "次高+高消费合计"),
        ("核心", "消费水平", "星级酒店偏好", round(get(pref_hotel, "星级酒店"), 2), "%",
            int(get(pref_hotel, "星级酒店", "TGI")), insight_for(pref_hotel, "星级酒店", "高端住宿")),
        ("核心", "景区粘性", "国家级景点偏好", round(get(pref_scene, "国家级景点"), 2), "%",
            int(get(pref_scene, "国家级景点", "TGI")), insight_for(pref_scene, "国家级景点", "文化深度游")),

        ("次级", "年龄构成", "31-60岁中坚", round(safe_sum(age_raw, MID_AGE_RAW_BUCKETS, "31-60岁中坚"), 2), "%", 0, "家庭/休闲度假主力"),
        ("次级", "年龄构成", "18-30岁青年", round(safe_sum(age_raw, YOUNG_AGE_RAW_BUCKETS, "18-30岁青年"), 2), "%", 0, "年轻打卡客群"),
        ("次级", "年龄构成", "61岁以上银发", round(get(age_raw, "61以上"), 2), "%",
            int(get(age_raw, "61以上", "TGI")), insight_for(age_raw, "61以上", "银发客群")),
        ("次级", "性别构成", "女性占比", round(get(gender, "女"), 2), "%",
            int(get(gender, "女", "TGI")), insight_for(gender, "女", "女性客群")),
        ("次级", "出行方式", "有车家庭占比", round(get(has_car, "是"), 2), "%",
            int(get(has_car, "是", "TGI")), insight_for(has_car, "是", "出行自由度")),
        ("次级", "出行方式", "公交通勤", round(get(commute, "公交"), 2), "%",
            int(get(commute, "公交", "TGI")), insight_for(commute, "公交", "本地公共交通")),
        ("次级", "出行方式", "地铁通勤", round(get(commute, "地铁"), 2), "%",
            int(get(commute, "地铁", "TGI")), insight_for(commute, "地铁", "城市化指标")),
        ("次级", "餐饮消费", "餐饮51-100元", round(get(food_cost, "51-100元"), 2), "%",
            int(get(food_cost, "51-100元", "TGI")), insight_for(food_cost, "51-100元", "主流餐饮档位")),
        ("次级", "餐饮消费", "餐饮100+元", round(safe_sum(food_cost, HIGH_FOOD_BUCKETS, "高客单餐饮"), 2), "%", 0, "高客单餐饮"),
        ("次级", "酒店消费", "酒店451-1000元", round(safe_sum(hotel_cost, MID_HIGH_HOTEL_BUCKETS, "中高端酒店"), 2), "%", 0, "中高端住宿"),
        ("次级", "酒店消费", "酒店1000+元", round(safe_sum(hotel_cost, LUXURY_HOTEL_BUCKETS, "豪华酒店"), 2), "%", 0, "豪华型住宿"),
        ("次级", "设备消费", "手机4000+元", round(safe_sum(phone, MID_HIGH_PHONE_BUCKETS, "中高端手机"), 2), "%", 0, "中高端机型用户"),
        ("次级", "出游季节", peak_label, round(get(travel_month, peak_m), 2), "%",
            int(get(travel_month, peak_m, "TGI")), insight_for(travel_month, peak_m, MONTH_SEASON[peak_m])),
        ("次级", "出游季节", sub_peak_label, round(get(travel_month, sub_peak_m), 2), "%",
            int(get(travel_month, sub_peak_m, "TGI")), insight_for(travel_month, sub_peak_m, MONTH_SEASON[sub_peak_m])),
        ("次级", "购物偏好", "综合商场偏好", round(get(pref_shop, "综合商场"), 2), "%",
            int(get(pref_shop, "综合商场", "TGI")), insight_for(pref_shop, "综合商场", "购物中心型")),
        ("次级", "景点粘性", "风景名胜偏好", round(get(pref_scene, "风景名胜"), 2), "%",
            int(get(pref_scene, "风景名胜", "TGI")), insight_for(pref_scene, "风景名胜", "自然风光客群")),
        ("次级", "景点粘性", "公园偏好", round(get(pref_scene, "公园"), 2), "%",
            int(get(pref_scene, "公园", "TGI")), insight_for(pref_scene, "公园", "休闲型客群")),
        # [本景区新增] 黔灵山内有弘福寺, 寺庙道观偏好 TGI 显著高于大盘
        ("次级", "景点粘性", "寺庙道观偏好", round(get(pref_scene, "寺庙道观"), 2), "%",
            int(get(pref_scene, "寺庙道观", "TGI")), insight_for(pref_scene, "寺庙道观", "宗教文化客群")),
        ("次级", "人生阶段", "大学生占比", round(get(stage, "大学生"), 2), "%",
            int(get(stage, "大学生", "TGI")), insight_for(stage, "大学生", "学生群体")),
        ("次级", "人生阶段", "退休游客占比", round(get(stage, "退休"), 2), "%",
            int(get(stage, "退休", "TGI")), insight_for(stage, "退休", "银发市场")),
    ]
    df_kpi = pd.DataFrame(KPI_ROWS, columns=[
        "metric_level", "metric_category", "metric_name", "metric_value", "metric_unit", "tgi", "insight_interpretation"
    ])

    # ---- 基础人群画像 (年龄 5 档, 学历 5 档) ----
    df_profile = pd.concat([
        build_long(gender, "性别"),
        build_long(age_5, "年龄"),
        build_long(edu_agg, "学历"),
        build_long(stage, "人生阶段"),
        build_long(kid, "有孩一族"),
    ], ignore_index=True)

    def profile_sort(row):
        if row["metric_level"] == "年龄":
            return NEW_AGE_ORDER.index(row["tag_value"]) if row["tag_value"] in NEW_AGE_ORDER else 99
        if row["metric_level"] == "学历":
            return edu_order.index(row["tag_value"]) if row["tag_value"] in edu_order else 99
        if row["metric_level"] == "人生阶段":
            return stage_order.index(row["tag_value"]) if row["tag_value"] in stage_order else 99
        return 99

    df_profile["ranking"] = df_profile.apply(profile_sort, axis=1)
    mask = df_profile["ranking"] == 99
    df_profile.loc[mask, "ranking"] = df_profile.loc[mask].groupby("metric_level")["proportion"].rank(ascending=False, method="first").astype(int) - 1
    df_profile = df_profile.sort_values(["metric_level", "ranking"]).reset_index(drop=True)
    df_profile = df_profile[["metric_level", "tag_value", "proportion", "tgi", "national_baseline", "ranking"]]

    # ---- 财富消费 ----
    df_wealth = pd.concat([
        build_long(nat_consume, "全国消费水平"),
        build_long(income, "收入水平"),
        build_long(food_cost, "餐饮消费水平"),
        build_long(hotel_cost, "酒店消费水平"),
        build_long(phone, "手机价格"),
        build_long(commute, "通勤方式"),
        build_long(has_car, "是否有车"),
    ], ignore_index=True)

    def wealth_sort(row):
        d, v = row["metric_level"], row["tag_value"]
        if d in ("全国消费水平", "收入水平") and v in consume_order:
            return consume_order.index(v)
        if d == "餐饮消费水平" and v in food_order:
            return food_order.index(v)
        if d == "酒店消费水平" and v in hotel_order:
            return hotel_order.index(v)
        if d == "手机价格" and v in phone_order:
            return phone_order.index(v)
        return 99

    df_wealth["ranking"] = df_wealth.apply(wealth_sort, axis=1)
    mask = df_wealth["ranking"] == 99
    df_wealth.loc[mask, "ranking"] = df_wealth.loc[mask].groupby("metric_level")["proportion"].rank(ascending=False, method="first").astype(int) - 1
    df_wealth = df_wealth.sort_values(["metric_level", "ranking"]).reset_index(drop=True)
    df_wealth = df_wealth[["metric_level", "tag_value", "proportion", "tgi", "national_baseline", "ranking"]]

    # ---- 旅行行为 ----
    df_travel = pd.concat([build_long(travel_dist, "旅游距离"), build_long(travel_month, "出游月份")], ignore_index=True)

    def travel_sort(row):
        d, v = row["metric_level"], row["tag_value"]
        if d == "出游月份" and v in month_order:
            return month_order.index(v)
        if d == "旅游距离" and v in dist_order:
            return dist_order.index(v)
        return 99

    df_travel["ranking"] = df_travel.apply(travel_sort, axis=1)
    df_travel = df_travel.sort_values(["metric_level", "ranking"]).reset_index(drop=True)
    df_travel = df_travel[["metric_level", "tag_value", "proportion", "tgi", "national_baseline", "ranking"]]

    # ---- 到访偏好 ----
    df_pref = pd.concat([
        build_long(pref_food, "美食偏好"), build_long(pref_shop, "购物偏好"),
        build_long(pref_hotel, "酒店偏好"), build_long(pref_scene, "景点偏好"),
    ], ignore_index=True)
    df_pref.rename(columns={"tag_value": "preference_object"}, inplace=True)
    df_pref["ranking"] = df_pref.groupby("metric_level")["proportion"].rank(ascending=False, method="first").astype(int)
    df_pref = df_pref.sort_values(["metric_level", "ranking"]).reset_index(drop=True)
    df_pref = df_pref[["metric_level", "preference_object", "proportion", "tgi", "national_baseline", "ranking"]]

    # ---- 客源分布 (常驻城市 Top30 / 活跃商圈 Top30) ----
    src_city = city_valid[["标签值", "数值_num"]].copy()
    src_city.columns = ["name", "proportion"]
    src_city["metric_level"] = "常驻城市"
    src_city["ranking"] = src_city["proportion"].rank(ascending=False, method="first").astype(int)
    src_city = src_city.sort_values("ranking").head(30)

    src_biz = biz[["标签值", "数值_num"]].copy()
    src_biz.columns = ["name", "proportion"]
    src_biz["metric_level"] = "活跃商圈"
    src_biz["ranking"] = src_biz["proportion"].rank(ascending=False, method="first").astype(int)
    src_biz = src_biz.sort_values("ranking").head(30)

    df_src = pd.concat([src_city, src_biz], ignore_index=True)
    df_src = df_src[["metric_level", "ranking", "name", "proportion"]]

    # ---- 职住地 (工作地/居住地 各 Top30) ----
    df_wl = df_loc[df_loc["排名"] <= 30][["地点类型", "排名", "名称", "占比_num", "经度", "纬度"]].copy()
    df_wl.columns = ["metric_level", "ranking", "name", "proportion", "longitude", "latitude"]

    # ---- 热门POI明细 (每类 Top10) ----
    df_hot = (df_poi.sort_values(["POI类别", "排名"])
                    .groupby("POI类别")
                    .head(10)[["POI类别", "排名", "POI名称", "城市", "地址", "类别明细",
                               "热度", "扩展信息", "经度", "纬度"]].copy())
    df_hot.columns = ["metric_level", "ranking", "poi_name", "city", "address",
                      "category_detail", "popularity", "ext_info", "longitude", "latitude"]

    # ---- 客源省/市 ----
    city_split = city_valid.copy()
    city_split["省份"] = city_split["标签值"].str.split("-").str[0]
    city_split["城市"] = city_split["标签值"].apply(city_display_name)

    prov_src = city_split.groupby("省份")["数值_num"].sum().sort_values(ascending=False).reset_index()
    prov_src.columns = ["name", "proportion"]
    prov_src["metric_level"] = "客源省份"
    prov_src["ranking"] = prov_src.index + 1
    prov_src["remark"] = "占游客总数比例"
    prov_src["proportion"] = prov_src["proportion"].round(2)

    city_src_clean = city_split.sort_values("数值_num", ascending=False).reset_index(drop=True)[["城市", "数值_num"]]
    city_src_clean.columns = ["name", "proportion"]
    city_src_clean["metric_level"] = "客源城市"
    city_src_clean["ranking"] = city_src_clean.index + 1
    city_src_clean["remark"] = "占游客总数比例"
    city_src_clean["proportion"] = city_src_clean["proportion"].round(2)

    anchor_province = anchor_city_full.split("-")[0]
    intra_src = (city_split[city_split["省份"] == anchor_province]
                 .sort_values("数值_num", ascending=False)
                 .reset_index(drop=True)[["城市", "数值_num"]])
    intra_src.columns = ["name", "proportion"]
    intra_src["metric_level"] = "省内客源市"
    intra_src["ranking"] = intra_src.index + 1
    intra_src["remark"] = f"{anchor_province}内客源城市占比"
    intra_src["proportion"] = intra_src["proportion"].round(2)

    rank_cols = ["metric_level", "ranking", "name", "proportion", "remark"]
    df_src_rank = pd.concat([prov_src[rank_cols], city_src_clean[rank_cols], intra_src[rank_cols]], ignore_index=True)

    # ---- 热门到访 (POI类别 tab) ----
    df_poi_tab = (df_poi.sort_values(["POI类别", "排名"])
                        .groupby("POI类别")
                        .head(10)[["POI类别", "排名", "POI名称", "城市", "热度", "地址"]].copy())
    df_poi_tab.columns = ["metric_level", "ranking", "poi_name", "city", "popularity", "address"]

    def ws(df):
        return with_scenic(df, scenic_id, scenic_name, period_granularity)

    tables = {
        "ads_scenic_customer_insight_kpi_mo": ws(df_kpi),
        "ads_scenic_customer_insight_basic_profile_mo": ws(df_profile),
        "ads_scenic_customer_insight_wealth_consume_mo": ws(df_wealth),
        "ads_scenic_customer_insight_travel_behavior_mo": ws(df_travel),
        "ads_scenic_customer_insight_visit_preference_mo": ws(df_pref),
        "ads_scenic_customer_insight_source_distribution_mo": ws(df_src),
        "ads_scenic_customer_insight_work_live_mo": ws(df_wl),
        "ads_scenic_customer_insight_hot_poi_mo": ws(df_hot),
        "ads_scenic_customer_insight_source_ranking_mo": ws(df_src_rank),
        "ads_scenic_customer_insight_hot_visits_mo": ws(df_poi_tab),
    }

    # ---- payload (给对比大屏用) ----
    def to_list(df_part):
        return [{"name": r["标签值"], "value": round(r["数值_num"], 2), "tgi": int(r["TGI"])}
                for _, r in df_part.iterrows()]

    def kpi_dict(r):
        return {"分类": r[1], "名称": r[2], "数值": r[3], "单位": r[4], "tgi": r[5], "解读": r[6]}

    def rank_list(df_part):
        return [{"rank": int(r["ranking"]), "name": r["name"], "value": float(r["proportion"])}
                for _, r in df_part.head(10).iterrows()]

    payload = {
        "scenic_id": scenic_id,
        "scenic_name": scenic_name,
        "period_granularity": period_granularity,
        "anchor_city": anchor_city_full,
        "core_kpi": [kpi_dict(r) for r in KPI_ROWS if r[0] == "核心"],
        "sub_kpi": [kpi_dict(r) for r in KPI_ROWS if r[0] == "次级"],
        "gender": to_list(gender),
        "age": to_list(sorted_by_order(age_5, NEW_AGE_ORDER)),
        "education": to_list(sorted_by_order(edu_agg, edu_order)),
        "lifestage": to_list(sorted_by_order(stage, stage_order)),
        "consume_level": to_list(sorted_by_order(nat_consume, consume_order)),
        "travel_dist": to_list(travel_dist),
        "travel_month": to_list(sorted_by_order(travel_month, month_order)),
        "pref_scene": to_list(pref_scene.sort_values("数值_num", ascending=False).head(8)),
        "source_province": rank_list(prov_src),
        "source_city_ranked": rank_list(city_src_clean),
        "source_intra_province": rank_list(intra_src),
        "poi_by_category": {
            cat: [{"rank": int(r["ranking"]), "name": r["poi_name"], "city": r["city"], "heat": int(r["popularity"])}
                  for _, r in grp.head(6).iterrows()]
            for cat, grp in df_poi_tab.groupby("metric_level")
        },
    }

    return tables, payload


# ========================================================
# 同比字段: 百分点差值(pp) = 较新期 - 较早期; 较早期统一记 0
# ========================================================
def add_growth(df_old, df_new, key_cols, value_col, out_col):
    base = {tuple(r[k] for k in key_cols): r[value_col] for _, r in df_old.iterrows()}
    df_new = df_new.copy()
    df_old = df_old.copy()
    df_new[out_col] = df_new.apply(
        lambda r: round(r[value_col] - base.get(tuple(r[k] for k in key_cols), 0), 6), axis=1)
    df_old[out_col] = 0.0
    return df_old, df_new


GROWTH_SPECS = [
    ("ads_scenic_customer_insight_kpi_mo", ["metric_name"], "metric_value", "mom_growth_rate"),
    ("ads_scenic_customer_insight_source_ranking_mo", ["metric_level", "name"], "proportion", "yoy_growth_rate"),
    ("ads_scenic_customer_insight_visit_preference_mo", ["metric_level", "preference_object"], "proportion", "yoy_growth_rate"),
]


def write_dashboard_html(compare_payload, out_path):
    """复用 previous_logic/dashboard.html 模板, 只替换其中内嵌的 DATA 对象"""
    if not DASHBOARD_TEMPLATE.exists():
        print("⚠️  未找到 dashboard.html 模板, 跳过 HTML 生成")
        return
    html = DASHBOARD_TEMPLATE.read_text(encoding="utf-8")
    data_js = "const DATA = " + json.dumps(compare_payload, ensure_ascii=False, indent=2) + ";\n"
    new_html, n = re.subn(r"const DATA = \{.*?\n\};\n", lambda _: data_js, html, count=1, flags=re.S)
    if n != 1:
        print("⚠️  dashboard.html 模板中未找到 DATA 块, 跳过 HTML 生成")
        return
    # 模板 KPI 卡片用 label.slice(-4) 做期别角标, 两期同为 "...6月30日" 时会显示成一样的 "月30日",
    # 这里改为显示 2025H1 / 2026H1
    for p in ("period_a", "period_b"):
        new_html = new_html.replace(f"DATA.{p}.label.slice(-4)", f"DATA.{p}.suffix")
    out_path.write_text(new_html, encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description=f"{SCENIC_NAME}({SCENIC_ID}) 客群同比加工")
    ap.add_argument("--to-mysql", action="store_true", help="同时把 10 张 ADS 表写入远程 MySQL")
    ap.add_argument("--create-tables", action="store_true", help="远程表不存在时按 CSV 结构自动建表")
    args = ap.parse_args()

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    anchor_city_full, peak_months = detect_anchor(SRC_DIR / PERIODS[ANCHOR_PERIOD_INDEX]["file"])
    print(f"📍 锚点城市 (取自 {PERIODS[ANCHOR_PERIOD_INDEX]['label']}): {anchor_city_full}")
    print(f"📅 出游峰值/次峰月份 (取自同一期): {peak_months}")

    all_tables, all_payloads = {}, {}
    for p in PERIODS:
        tables, payload = process_one_period(
            SRC_DIR / p["file"], SCENIC_ID, SCENIC_NAME, anchor_city_full, peak_months,
            period_granularity=p["suffix"],
        )
        all_tables[p["suffix"]] = tables
        all_payloads[p["suffix"]] = payload
        print(f"✅ {p['label']} 处理完成 (period_granularity={p['suffix']})")

    sa, sb = PERIODS[0]["suffix"], PERIODS[1]["suffix"]
    for tbl, keys, val_col, out_col in GROWTH_SPECS:
        all_tables[sa][tbl], all_tables[sb][tbl] = add_growth(
            all_tables[sa][tbl], all_tables[sb][tbl], keys, val_col, out_col)

    merged_tables = {}
    for tbl in all_tables[sa]:
        merged = pd.concat([all_tables[p["suffix"]][tbl] for p in PERIODS], ignore_index=True)
        merged.to_csv(OUTPUT_DIR / f"{tbl}.csv", index=False, encoding="utf-8-sig")
        merged_tables[tbl] = merged
    print(f"\n✅ 已合并输出 {len(all_tables[sa])} 张 ADS 表到 {OUTPUT_DIR.relative_to(REPO_ROOT)}/ (两期 UNION)")

    # ---- 对比大屏 JSON / HTML ----
    kpi_a = {k["名称"]: k for k in all_payloads[sa]["core_kpi"]}
    kpi_b = {k["名称"]: k for k in all_payloads[sb]["core_kpi"]}
    kpi_compare = [{
        "分类": kpi_a[n]["分类"], "名称": n,
        "value_a": kpi_a[n]["数值"], "value_b": kpi_b[n]["数值"], "unit": kpi_a[n]["单位"],
        "growth": round(kpi_b[n]["数值"] - kpi_a[n]["数值"], 1),
        "tgi_a": kpi_a[n]["tgi"], "tgi_b": kpi_b[n]["tgi"],
    } for n in kpi_a]

    compare_payload = {
        "scenic_base_name": SCENIC_NAME,
        "period_a": {"suffix": sa, "label": PERIODS[0]["label"], "scenic_id": SCENIC_ID},
        "period_b": {"suffix": sb, "label": PERIODS[1]["label"], "scenic_id": SCENIC_ID},
        "kpi_compare": kpi_compare,
        "data_a": all_payloads[sa],
        "data_b": all_payloads[sb],
    }
    with open(OUTPUT_DIR / "dashboard_compare.json", "w", encoding="utf-8") as fp:
        json.dump(compare_payload, fp, ensure_ascii=False, indent=2)
    write_dashboard_html(compare_payload, OUTPUT_DIR / "dashboard.html")
    print("✅ 已生成 dashboard_compare.json / dashboard.html")

    if args.to_mysql:
        from common.mysql_client import write_tables
        print("\n📤 写入远程 MySQL ...")
        write_tables(merged_tables, create_if_missing=args.create_tables)
        print("✅ 远程库写入完成")


if __name__ == "__main__":
    main()
