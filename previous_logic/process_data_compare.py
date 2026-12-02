#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
景区客群数据加工脚本 v5 (同比对比版)
==================================================
用途: 同一景区、不同统计周期的数据对比 (YoY / 同比)
本次: 泰宁九龙潭景区  2025年上半年 vs 2026年上半年

设计要点:
  1. ADS 表结构完全不变 (10 张表字段与单期版一致)
  2. 用 scenic_id / scenic_name 携带周期后缀来区分两期数据, 例如:
        PFT_S_452746_2025H1  /  泰宁九龙潭景区(2025年上半年)
        PFT_S_452746_2026H1  /  泰宁九龙潭景区(2026年上半年)
     两期数据 UNION 进同一套 10 张表, 可直接用 scenic_id 过滤对比
  3. 年龄分档调整为 5 档: 00-17 / 18-30 / 31-45 / 46-60 / 60以上
     (原始数据是 8 档, 这里做二次汇总, TGI 按 占比之和/对照值之和 重新计算)
  4. 本地客群锚点城市: 用较新周期(2026H1)常驻城市占比最高的城市作为锚点,
     两期都按这个城市计算"本地客群占比", 保证同比口径一致
     (避免两期各自取 top1 时因城市排名互换导致口径不一致)
"""

import os
import json
import pandas as pd

OUTPUT_DIR = "compare_csv_output"
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ========== 本次对比配置 ==========
PERIODS = [
    {"file": "sy_2025.xlsx", "suffix": "2025H1", "label": "2025年6月1日-8月31日"},
    {"file": "sy_2026.xlsx", "suffix": "2026H1", "label": "2026年6月1日-8月31日"},
]
BASE_SCENIC_ID = "PFTSCD01019994"
BASE_SCENIC_NAME = "大连圣亚海洋世界"
ANCHOR_PERIOD_INDEX = 1  # 用第几期(0-based)确定本地锚点城市, 这里用较新一期 2026H1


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


def safe_int(x, default=0):
    try:
        return int(x)
    except (TypeError, ValueError):
        return default


# ========== 配置块 (业务口径) ==========
HIGH_CONSUME_BUCKETS = ["次高", "高"]
BACHELOR_PLUS_BUCKETS = ["本科", "硕士", "博士"]
HIGH_FOOD_BUCKETS = ["101-150元", "151-200元", "201-300元", "301-500元", "500元以上"]
MID_HIGH_HOTEL_BUCKETS = ["451-600元", "601-800元", "801-1000元"]
LUXURY_HOTEL_BUCKETS = ["1001-1500元", "1501-2000元", "2000元以上"]
MID_HIGH_PHONE_BUCKETS = ["4001-5000", "5001-6000", "6001-7000",
                          "7001-8000", "8001-9000", "9001-10000", ">10000"]
MID_AGE_RAW_BUCKETS = ["31-35", "36-40", "41-45", "46-60"]     # 原始8档口径, 用于KPI计算
YOUNG_AGE_RAW_BUCKETS = ["18-24", "25-30"]

# 新的 5 档年龄体系 (本次需求)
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
NEW_EDU_ORDER = edu_order

stage_order = ["中学生", "大学生", "上班族", "自由职业", "退休"]
consume_order = ["低", "次低", "中", "次高", "高"]
food_order = ["50元以内", "51-100元", "101-150元", "151-200元", "201-300元", "301-500元", "500元以上"]
hotel_order = ["150元以内", "151-300元", "301-450元", "451-600元", "601-800元",
               "801-1000元", "1001-1500元", "1501-2000元", "2000元以上"]
phone_order = ["0-1000", "1001-2000", "2001-3000", "3001-4000", "4001-5000",
               "5001-6000", "6001-7000", "7001-8000", "8001-9000", "9001-10000", ">10000"]
month_order = [f"{i:02d}月" for i in range(1, 13)]
dist_order = ["无出游", "近途", "中途", "长途"]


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
    """把 TGI 数值转成简短定性描述, 不直接暴露数字本身 (数字已单独存在 tgi 列)
    分档规则 (以全国大盘 TGI=100 为基准):
        = 100            -> 持平大盘
        105 <= tgi < 120 -> 略高于大盘
        120 <= tgi < 150 -> 高于大盘
        tgi >= 150       -> 大幅高于大盘
        95  <= tgi < 105 (且非100) -> 接近大盘
        80  <= tgi < 95  -> 略低于大盘
        tgi < 80         -> 低于大盘
    """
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
    """指标解读: 业务含义 + 简短的大盘对比判断, 融合成一句自然短语
    例: "主力消费人群" + TGI=138 -> "主力消费人群，高于大盘" """
    row = df_sub[df_sub["标签值"] == key]
    if len(row) == 0:
        return base_text
    tgi = int(row["TGI"].iloc[0])
    if tgi == 0:
        return base_text
    return f"{base_text} {tgi_qualifier(tgi)}"


def rebucket_generic(df_sub, mapping, order):
    """通用重分档: 按 mapping 把细档合并成粗档, TGI 用 占比和/对照值和 重新计算
    mapping 里没写到的标签值保留原名 (如 学历里的"小学"/"大专"/"本科" 不变)"""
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


def rebucket_age(age_df):
    """年龄 8 档 -> 5 档 (专用包装, 内部调用通用函数)"""
    return rebucket_generic(age_df, AGE_REMAP, NEW_AGE_ORDER)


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


# ========================================================
# 核心处理函数: 处理单一周期, 返回 10 张表 (DataFrame) + payload (dict)
# ========================================================
def process_one_period(input_file, scenic_id, scenic_name, anchor_city_full=None, period_granularity="N"):
    sheets = pd.read_excel(input_file, sheet_name=None)
    df_loc = sheets["F61-职住地分析"].copy()
    df_poi = sheets["F120-热门到访地点分析"].copy()
    df_tag = sheets["A10-人群画像分析"].copy()

    df_loc["占比_num"] = df_loc["占比"].apply(pct_to_float)
    df_tag["数值_num"] = df_tag["数值"].apply(pct_to_float)
    df_tag["对照_num"] = df_tag["对照地区数值"].apply(pct_to_float)
    df_tag["TGI"] = df_tag["TGI"].apply(safe_int)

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

    # 本地锚点城市 (若未指定, 用本期占比最高的城市)
    if anchor_city_full is None:
        anchor_city_full = city.nlargest(1, "数值_num").iloc[0]["标签值"]
    anchor_city_name = anchor_city_full.split("-")[-1]
    local_ratio = get(city, anchor_city_full)

    # 年龄 5 档重新汇总
    age_5 = rebucket_age(age_raw)
    # 学历重分档: 初中+高中 -> 初高中, 硕士+博士 -> 硕士及以上
    edu_agg = rebucket_generic(edu, EDU_REMAP, NEW_EDU_ORDER)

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
        ("次级", "出游季节", "4月出游峰值", round(get(travel_month, "04月"), 2), "%",
            int(get(travel_month, "04月", "TGI")), insight_for(travel_month, "04月", "春游季")),
        ("次级", "出游季节", "10月出游次峰", round(get(travel_month, "10月"), 2), "%",
            int(get(travel_month, "10月", "TGI")), insight_for(travel_month, "10月", "秋游季")),
        ("次级", "购物偏好", "综合商场偏好", round(get(pref_shop, "综合商场"), 2), "%",
            int(get(pref_shop, "综合商场", "TGI")), insight_for(pref_shop, "综合商场", "购物中心型")),
        ("次级", "景点粘性", "风景名胜偏好", round(get(pref_scene, "风景名胜"), 2), "%",
            int(get(pref_scene, "风景名胜", "TGI")), insight_for(pref_scene, "风景名胜", "自然风光客群")),
        ("次级", "景点粘性", "公园偏好", round(get(pref_scene, "公园"), 2), "%",
            int(get(pref_scene, "公园", "TGI")), insight_for(pref_scene, "公园", "休闲型客群")),
        ("次级", "人生阶段", "大学生占比", round(get(stage, "大学生"), 2), "%",
            int(get(stage, "大学生", "TGI")), insight_for(stage, "大学生", "学生群体")),
        ("次级", "人生阶段", "退休游客占比", round(get(stage, "退休"), 2), "%",
            int(get(stage, "退休", "TGI")), insight_for(stage, "退休", "银发市场")),
    ]
    df_kpi = pd.DataFrame(KPI_ROWS, columns=[
        "metric_level", "metric_category", "metric_name", "metric_value", "metric_unit", "tgi", "insight_interpretation"
    ])

    # ---- 基础人群画像 (年龄用新 5 档) ----
    profile_parts = [
        build_long(gender, "性别"),
        build_long(age_5, "年龄"),
        build_long(edu_agg, "学历"),
        build_long(stage, "人生阶段"),
        build_long(kid, "有孩一族"),
    ]
    df_profile = pd.concat(profile_parts, ignore_index=True)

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
    wealth_parts = [
        build_long(nat_consume, "全国消费水平"),
        build_long(income, "收入水平"),
        build_long(food_cost, "餐饮消费水平"),
        build_long(hotel_cost, "酒店消费水平"),
        build_long(phone, "手机价格"),
        build_long(commute, "通勤方式"),
        build_long(has_car, "是否有车"),
    ]
    df_wealth = pd.concat(wealth_parts, ignore_index=True)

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
    travel_parts = [build_long(travel_dist, "旅游距离"), build_long(travel_month, "出游月份")]
    df_travel = pd.concat(travel_parts, ignore_index=True)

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
    pref_parts = [
        build_long(pref_food, "美食偏好"), build_long(pref_shop, "购物偏好"),
        build_long(pref_hotel, "酒店偏好"), build_long(pref_scene, "景点偏好"),
    ]
    df_pref = pd.concat(pref_parts, ignore_index=True)
    df_pref.rename(columns={"tag_value": "preference_object"}, inplace=True)
    df_pref["ranking"] = df_pref.groupby("metric_level")["proportion"].rank(ascending=False, method="first").astype(int)
    df_pref = df_pref.sort_values(["metric_level", "ranking"]).reset_index(drop=True)
    df_pref = df_pref[["metric_level", "preference_object", "proportion", "tgi", "national_baseline", "ranking"]]

    # ---- 客源分布 ----
    src_city = city[["标签值", "数值_num"]].copy()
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

    # ---- 职住地 ----
    df_wl = df_loc[df_loc["排名"] <= 30][["地点类型", "排名", "名称", "占比_num", "经度", "纬度"]].copy()
    df_wl.columns = ["metric_level", "ranking", "name", "proportion", "longitude", "latitude"]

    # ---- 热门POI明细 ----
    df_hot = (df_poi.sort_values(["POI类别", "排名"])
                    .groupby("POI类别")
                    .head(10)[["POI类别", "排名", "POI名称", "城市", "地址", "类别明细",
                               "热度", "扩展信息", "经度", "纬度"]].copy())
    df_hot.columns = ["metric_level", "ranking", "poi_name", "city", "address",
                      "category_detail", "popularity", "ext_info", "longitude", "latitude"]

    # ---- 客源省/市 ----
    city_split = city.copy()
    city_split["省份"] = city_split["标签值"].str.split("-").str[0]
    city_split["城市"] = city_split["标签值"].str.split("-").str[-1]

    prov_src = (city_split.groupby("省份")["数值_num"].sum().sort_values(ascending=False).reset_index())
    prov_src.columns = ["name", "proportion"]
    prov_src["metric_level"] = "客源省份"
    prov_src["ranking"] = prov_src.index + 1
    prov_src["remark"] = "占游客总数比例"
    prov_src["proportion"] = prov_src["proportion"].round(2)

    city_src_clean = (city_split.sort_values("数值_num", ascending=False).reset_index(drop=True)[["城市", "数值_num"]])
    city_src_clean.columns = ["name", "proportion"]
    city_src_clean["metric_level"] = "客源城市"
    city_src_clean["ranking"] = city_src_clean.index + 1
    city_src_clean["remark"] = "占游客总数比例"
    city_src_clean["proportion"] = city_src_clean["proportion"].round(2)

    # 省内客源市: 只看锚点城市所在省份内部的各城市排名 (反映本省辐射范围)
    anchor_province = anchor_city_full.split("-")[0]
    intra_src = (city_split[city_split["省份"] == anchor_province]
                 .sort_values("数值_num", ascending=False)
                 .reset_index(drop=True)[["城市", "数值_num"]])
    intra_src.columns = ["name", "proportion"]
    intra_src["metric_level"] = "省内客源市"
    intra_src["ranking"] = intra_src.index + 1
    intra_src["remark"] = f"{anchor_province}内客源城市占比"
    intra_src["proportion"] = intra_src["proportion"].round(2)

    df_src_rank = pd.concat([
        prov_src[["metric_level", "ranking", "name", "proportion", "remark"]],
        city_src_clean[["metric_level", "ranking", "name", "proportion", "remark"]],
        intra_src[["metric_level", "ranking", "name", "proportion", "remark"]],
    ], ignore_index=True)

    # ---- 热门到访(POI类别 tab) ----
    df_poi_tab = (df_poi.sort_values(["POI类别", "排名"])
                        .groupby("POI类别")
                        .head(10)[["POI类别", "排名", "POI名称", "城市", "热度", "地址"]].copy())
    df_poi_tab.columns = ["metric_level", "ranking", "poi_name", "city", "popularity", "address"]

    tables = {
        "ads_scenic_customer_insight_kpi_mo": with_scenic(df_kpi, scenic_id, scenic_name, period_granularity),
        "ads_scenic_customer_insight_basic_profile_mo": with_scenic(df_profile, scenic_id, scenic_name, period_granularity),
        "ads_scenic_customer_insight_wealth_consume_mo": with_scenic(df_wealth, scenic_id, scenic_name, period_granularity),
        "ads_scenic_customer_insight_travel_behavior_mo": with_scenic(df_travel, scenic_id, scenic_name, period_granularity),
        "ads_scenic_customer_insight_visit_preference_mo": with_scenic(df_pref, scenic_id, scenic_name, period_granularity),
        "ads_scenic_customer_insight_source_distribution_mo": with_scenic(df_src, scenic_id, scenic_name, period_granularity),
        "ads_scenic_customer_insight_work_live_mo": with_scenic(df_wl, scenic_id, scenic_name, period_granularity),
        "ads_scenic_customer_insight_hot_poi_mo": with_scenic(df_hot, scenic_id, scenic_name, period_granularity),
        "ads_scenic_customer_insight_source_ranking_mo": with_scenic(df_src_rank, scenic_id, scenic_name, period_granularity),
        "ads_scenic_customer_insight_hot_visits_mo": with_scenic(df_poi_tab, scenic_id, scenic_name, period_granularity),
    }

    # ---- payload (给对比大屏用) ----
    def to_list(df_part):
        return [{"name": r["标签值"], "value": round(r["数值_num"], 2), "tgi": int(r["TGI"])}
                for _, r in df_part.iterrows()]

    age_sorted = sorted_by_order(age_5, NEW_AGE_ORDER)
    edu_sorted = sorted_by_order(edu_agg, edu_order)
    stage_sorted = sorted_by_order(stage, stage_order)
    month_sorted = sorted_by_order(travel_month, month_order)
    consume_sorted = sorted_by_order(nat_consume, consume_order)

    core_kpi = [r for r in KPI_ROWS if r[0] == "核心"]
    sub_kpi = [r for r in KPI_ROWS if r[0] == "次级"]

    payload = {
        "scenic_id": scenic_id,
        "scenic_name": scenic_name,
        "period_granularity": period_granularity,
        "anchor_city": anchor_city_full,
        "core_kpi": [{"分类": r[1], "名称": r[2], "数值": r[3], "单位": r[4], "tgi": r[5], "解读": r[6]} for r in core_kpi],
        "sub_kpi": [{"分类": r[1], "名称": r[2], "数值": r[3], "单位": r[4], "tgi": r[5], "解读": r[6]} for r in sub_kpi],
        "gender": to_list(gender),
        "age": to_list(age_sorted),
        "education": to_list(edu_sorted),
        "lifestage": to_list(stage_sorted),
        "consume_level": to_list(consume_sorted),
        "travel_dist": to_list(travel_dist),
        "travel_month": to_list(month_sorted),
        "pref_scene": [{"name": r["标签值"], "value": round(r["数值_num"], 2), "tgi": int(r["TGI"])}
                      for _, r in pref_scene.sort_values("数值_num", ascending=False).head(8).iterrows()],
        "source_province": [{"rank": int(r["ranking"]), "name": r["name"], "value": float(r["proportion"])}
                            for _, r in prov_src.head(10).iterrows()],
        "source_city_ranked": [{"rank": int(r["ranking"]), "name": r["name"], "value": float(r["proportion"])}
                               for _, r in city_src_clean.head(10).iterrows()],
        "source_intra_province": [{"rank": int(r["ranking"]), "name": r["name"], "value": float(r["proportion"])}
                                  for _, r in intra_src.head(10).iterrows()],
        "poi_by_category": {
            cat: [{"rank": int(r["ranking"]), "name": r["poi_name"], "city": r["city"], "heat": int(r["popularity"])}
                  for _, r in grp.head(6).iterrows()]
            for cat, grp in df_poi_tab.groupby("metric_level")
        },
    }

    return tables, payload


# ========================================================
# 主流程: 处理两期数据, 合并输出
# ========================================================
if __name__ == "__main__":
    # Step 1: 用锚定周期确定本地城市
    anchor_file = PERIODS[ANCHOR_PERIOD_INDEX]["file"]
    anchor_sheets = pd.read_excel(anchor_file, sheet_name="A10-人群画像分析")
    anchor_sheets["数值_num"] = anchor_sheets["数值"].apply(pct_to_float)
    anchor_city_df = anchor_sheets[anchor_sheets["标签名称"] == "常驻城市V2"]
    anchor_city_full = anchor_city_df.nlargest(1, "数值_num").iloc[0]["标签值"]
    print(f"📍 同比对比锚点城市 (取自 {PERIODS[ANCHOR_PERIOD_INDEX]['label']}): {anchor_city_full}")

    all_tables = {}
    all_payloads = {}

    for p in PERIODS:
        scenic_id = BASE_SCENIC_ID
        scenic_name = BASE_SCENIC_NAME
        tables, payload = process_one_period(
            p["file"], scenic_id, scenic_name, anchor_city_full,
            period_granularity=p["suffix"]
        )
        all_tables[p["suffix"]] = tables
        all_payloads[p["suffix"]] = payload
        print(f"✅ {p['label']} 处理完成 (scenic_id={scenic_id}, period_granularity={p['suffix']})")

    # Step 2: 合并 10 张表 (两期 UNION), 落盘 CSV
    table_names = list(all_tables[PERIODS[0]["suffix"]].keys())

    def calc_mom(base_val, new_val):
        """百分点差值(pp): 26年数值 - 25年数值
        因为 metric_value/proportion 本身就是百分比, 直接相减即代表增长的百分点数,
        比相对增长率更直观, 也天然规避了 base=0 时相对增长率失真的问题"""
        return round(new_val - base_val, 6)

    KPI_TABLE = "ads_scenic_customer_insight_kpi_mo"
    df_kpi_a = all_tables[PERIODS[0]["suffix"]][KPI_TABLE].copy()  # 2025H1 (较早期)
    df_kpi_b = all_tables[PERIODS[1]["suffix"]][KPI_TABLE].copy()  # 2026H1 (较新期)

    # 以 metric_name 为键, 计算 26年相对25年的环比
    val_map_a = dict(zip(df_kpi_a["metric_name"], df_kpi_a["metric_value"]))
    df_kpi_b["mom_growth_rate"] = df_kpi_b["metric_name"].map(
        lambda n: calc_mom(val_map_a.get(n, 0), df_kpi_b.loc[df_kpi_b["metric_name"] == n, "metric_value"].iloc[0])
    )
    # 较早一期没有更早数据可比, 记为 0
    df_kpi_a["mom_growth_rate"] = 0.0

    all_tables[PERIODS[0]["suffix"]][KPI_TABLE] = df_kpi_a
    all_tables[PERIODS[1]["suffix"]][KPI_TABLE] = df_kpi_b

    # ---- source_ranking_mo 新增 yoy_growth_rate (同比增长率) ----
    # 按 (metric_level, name) 联合键匹配两期 (客源省份/客源城市各自内部匹配)
    SRC_TABLE = "ads_scenic_customer_insight_source_ranking_mo"
    df_src_a = all_tables[PERIODS[0]["suffix"]][SRC_TABLE].copy()
    df_src_b = all_tables[PERIODS[1]["suffix"]][SRC_TABLE].copy()

    val_map_src_a = {
        (r["metric_level"], r["name"]): r["proportion"]
        for _, r in df_src_a.iterrows()
    }

    def _calc_yoy_src(row):
        key = (row["metric_level"], row["name"])
        base_val = val_map_src_a.get(key, 0)
        return calc_mom(base_val, row["proportion"])

    df_src_b["yoy_growth_rate"] = df_src_b.apply(_calc_yoy_src, axis=1)
    df_src_a["yoy_growth_rate"] = 0.0  # 较早一期无更早数据可比, 记为 0

    all_tables[PERIODS[0]["suffix"]][SRC_TABLE] = df_src_a
    all_tables[PERIODS[1]["suffix"]][SRC_TABLE] = df_src_b

    # ---- visit_preference_mo 新增 yoy_growth_rate (同比增长率) ----
    # 按 (metric_level, preference_object) 联合键匹配两期 (美食/购物/酒店/景点偏好 各自内部匹配)
    PREF_TABLE = "ads_scenic_customer_insight_visit_preference_mo"
    df_pref_a = all_tables[PERIODS[0]["suffix"]][PREF_TABLE].copy()
    df_pref_b = all_tables[PERIODS[1]["suffix"]][PREF_TABLE].copy()

    val_map_pref_a = {
        (r["metric_level"], r["preference_object"]): r["proportion"]
        for _, r in df_pref_a.iterrows()
    }

    def _calc_yoy_pref(row):
        key = (row["metric_level"], row["preference_object"])
        base_val = val_map_pref_a.get(key, 0)
        return calc_mom(base_val, row["proportion"])

    df_pref_b["yoy_growth_rate"] = df_pref_b.apply(_calc_yoy_pref, axis=1)
    df_pref_a["yoy_growth_rate"] = 0.0  # 较早一期无更早数据可比, 记为 0

    all_tables[PERIODS[0]["suffix"]][PREF_TABLE] = df_pref_a
    all_tables[PERIODS[1]["suffix"]][PREF_TABLE] = df_pref_b

    for tbl in table_names:
        dfs = [all_tables[p["suffix"]][tbl] for p in PERIODS]
        merged = pd.concat(dfs, ignore_index=True)
        merged.to_csv(f"{OUTPUT_DIR}/{tbl}.csv", index=False, encoding="utf-8-sig")

    print(f"\n✅ 已合并输出 {len(table_names)} 张 ADS 表到 ./{OUTPUT_DIR}/ (两期 UNION)")
    print(f"   {KPI_TABLE} 已新增 mom_growth_rate (环比增长率) 字段")
    print(f"   {SRC_TABLE} 已新增 yoy_growth_rate (同比增长率) 字段")
    print(f"   {PREF_TABLE} 已新增 yoy_growth_rate (同比增长率) 字段")

    # Step 3: 生成对比 dashboard.json (含两期 payload + 核心KPI增长率)
    def calc_growth(base_val, new_val):
        """百分点差值(pp): 较新期 - 较早期 (核心KPI都是百分比字段, 直接相减即为增长的百分点数)"""
        return round(new_val - base_val, 1)

    suffix_a, suffix_b = PERIODS[0]["suffix"], PERIODS[1]["suffix"]
    kpi_a = {k["名称"]: k for k in all_payloads[suffix_a]["core_kpi"]}
    kpi_b = {k["名称"]: k for k in all_payloads[suffix_b]["core_kpi"]}
    kpi_compare = []
    for name in kpi_a:
        va, vb = kpi_a[name]["数值"], kpi_b[name]["数值"]
        kpi_compare.append({
            "分类": kpi_a[name]["分类"], "名称": name,
            "value_a": va, "value_b": vb, "unit": kpi_a[name]["单位"],
            "growth": calc_growth(va, vb),
            "tgi_a": kpi_a[name]["tgi"], "tgi_b": kpi_b[name]["tgi"],
        })

    compare_payload = {
        "scenic_base_name": BASE_SCENIC_NAME,
        "period_a": {"suffix": suffix_a, "label": PERIODS[0]["label"], "scenic_id": all_payloads[suffix_a]["scenic_id"]},
        "period_b": {"suffix": suffix_b, "label": PERIODS[1]["label"], "scenic_id": all_payloads[suffix_b]["scenic_id"]},
        "kpi_compare": kpi_compare,
        "data_a": all_payloads[suffix_a],
        "data_b": all_payloads[suffix_b],
    }


    with open(f"{OUTPUT_DIR}/dashboard_compare.json", "w", encoding="utf-8") as fp:
        json.dump(compare_payload, fp, ensure_ascii=False, indent=2)

    print(f"✅ 已生成对比 dashboard_compare.json")
