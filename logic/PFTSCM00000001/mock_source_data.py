#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PFTSCM00000001 (A级景区) — 模拟源数据生成
==================================================
⚠️ 本目录下的数据全部为 MOCK 假数据, 仅用于联调 / 测试加工逻辑和写库流程, 不代表任何真实景区。

生成内容: src_data/PFTSCM00000001/ 下两期 Excel
    A级景区2025-1-1至6-30_900001.xlsx
    A级景区2026-1-1至6-30_900002.xlsx
格式与平台导出的真实文件完全一致 (3 个 sheet、列名、标签大类/标签名称/标签值、值类型、百分比文本格式):
    F61-职住地分析 / F120-热门到访地点分析 / A10-人群画像分析

生成规则:
  - 不出现任何真实地名 / 真实名称: 省市为虚构的 "甲省-甲一市" 体系, 商圈 / POI / 职住地 / 地址
    均为 "示例XX" 占位名, 经纬度为随机数 (不对应任何真实地点)
  - 只从真实文件 PFTSCE01019153 借用平台的标签体系 (标签大类/标签名称/标签值, 如 "性别-男"),
    全国对照值在其基础上随机扰动后重新归一, 不是真实数值;
    景区数值 = 对照值 × 景区特征系数 × 随机扰动, TGI = 景区数值 / 对照值 × 100
  - "占比" 类标签归一到 100%; "人群覆盖度" 类标签不归一 (与真实数据一致, 可加总超过 100%)
  - 模拟一个以 甲省-甲一市 为主要客源地的自然风光类 5A 景区:
    长途客群偏多、亲子家庭偏多、4月/10月出游高峰、国家级景点/风景名胜偏好高
  - 常驻城市中随机 5 个尾部城市数值置为 "-", 模拟平台脱敏
  - 2026 期 = 2025 期基础上小幅随机波动, 便于同比字段有意义
  - 固定随机种子, 重复运行结果一致

运行 (在仓库根目录): python3 logic/PFTSCM00000001/mock_source_data.py
"""

import zlib
from pathlib import Path

import numpy as np
import pandas as pd

SCENIC_ID = "PFTSCM00000001"
SCENIC_NAME = "A级景区"
REPO_ROOT = Path(__file__).resolve().parents[2]
OUT_DIR = REPO_ROOT / "src_data" / SCENIC_ID
# 只借用平台标签体系 (标签大类/名称/值), 取参考景区目录下最新一期文件
REFERENCE_FILE = sorted((REPO_ROOT / "src_data" / "PFTSCE01019153").glob("*.xlsx"))[-1]

PERIODS = [
    {"label": "2025-1-1至6-30", "crowd_id": "900001", "seed": 20250101},
    {"label": "2026-1-1至6-30", "crowd_id": "900002", "seed": 20260101},
]
BASE_SEED = 1001  # 两期共用的 "景区底色" 种子

# ---------- 虚构地理 (天干/地支命名, 不对应任何真实地名) ----------
PROVINCES = [f"{c}省" for c in "甲乙丙丁戊己庚辛壬癸子丑寅卯辰巳午未申酉戌亥"]
CITY_NUM = "一二三四五六七八九十"


def build_fake_cities(rng):
    """每省 6-17 个市: '甲省-甲一市', '甲省-甲十二市' ...; 部分省份带一个 '-其他' """
    cities = []
    for prov in PROVINCES:
        head = prov[0]
        k = int(rng.integers(6, 18))
        for i in range(1, k + 1):
            num = CITY_NUM[i - 1] if i <= 10 else "十" + CITY_NUM[i - 11]
            cities.append(f"{prov}-{head}{num}市")
        if rng.random() < 0.3:
            cities.append(f"{prov}-其他")
    return cities


HOME_PROVINCE = "甲省"
HOME_CITY = "甲省-甲一市"
HOME_CITY_SHORT = "甲一市"
CENTER_LNG, CENTER_LAT = 116.0, 32.0   # 随机坐标中心, 仅为生成数值, 无实际地理含义
FAR_LNG, FAR_LAT = 117.2, 32.9
NEIGHBOR_PROVINCES = {"乙省": 2.5, "丙省": 2.0, "丁省": 1.6, "戊省": 1.3, "己省": 1.3}

# 景区特征系数 (相对全国大盘), 未列出的为 1.0
TILT = {
    ("年龄", "0-17"): 1.2, ("年龄", "31-35"): 1.3, ("年龄", "36-40"): 1.35, ("年龄", "41-45"): 1.3,
    ("年龄", "61以上"): 0.8,
    ("有孩一族", "是"): 1.4,
    ("人生阶段", "上班族"): 1.25, ("人生阶段", "退休"): 0.8,
    ("学历", "本科"): 1.3, ("学历", "硕士"): 1.5, ("学历", "博士"): 1.5,
    ("旅游距离", "长途"): 2.2, ("旅游距离", "中途"): 1.8, ("旅游距离", "无出游"): 0.4,
    ("全国消费水平v2", "次高"): 1.3, ("全国消费水平v2", "高"): 1.45,
    ("收入水平等级", "次高"): 1.25, ("收入水平等级", "高"): 1.35,
    ("是否有车v2", "是"): 1.1,
    ("通勤方式", "自驾"): 1.2,
    ("出游月份", "04月"): 1.55, ("出游月份", "10月"): 1.5, ("出游月份", "07月"): 1.25, ("出游月份", "08月"): 1.2,
    ("旅游景点", "国家级景点"): 2.4, ("旅游景点", "风景名胜"): 2.2, ("旅游景点", "世界遗产"): 2.0,
    ("旅游景点", "公园"): 1.4, ("旅游景点", "寺庙道观"): 1.5,
    ("酒店宾馆", "星级酒店"): 1.6, ("酒店宾馆", "度假村"): 1.8,
}
COVERAGE_LEVEL = 1.2  # 人群覆盖度类标签整体高于大盘的倍数

POI_CATS = {
    "美食": ("餐厅", ["美食:小吃快餐", "美食:中餐厅:地方菜", "美食:火锅", "美食:中餐厅:农家菜", "美食:西餐", "美食:面包甜点"]),
    "购物": ("商场", ["购物:综合商场:购物中心", "购物:商业步行街", "购物:超市"]),
    "生活服务": ("生活服务点", ["生活服务:美容美发:美发", "生活服务:洗衣店", "生活服务:快递"]),
    "生活服务:旅行社": ("旅行社", ["生活服务:旅行社"]),
    "娱乐休闲": ("休闲馆", ["娱乐休闲:ktv", "娱乐休闲:电影院", "娱乐休闲:洗浴推拿"]),
    "酒店宾馆": ("酒店", ["酒店宾馆:星级酒店", "酒店宾馆:经济型酒店", "酒店宾馆:度假村"]),
    "旅游景点": ("景点", ["旅游景点:国家级景点", "旅游景点:风景名胜", "旅游景点:公园"]),
    "文化场馆": ("场馆", ["文化场馆:博物馆", "文化场馆:图书馆", "文化场馆:美术馆"]),
    "教育学校": ("学校", ["教育学校:大学", "教育学校:中学"]),
    "基础设施": ("交通站点", ["基础设施:交通设施:火车站", "基础设施:交通设施:地铁站", "基础设施:交通设施:停车场"]),
}
OTHER_POI_CITIES = ["甲二市", "甲三市", "乙一市", "乙二市", "丙一市"]


# ---------------- 工具 ----------------
def pct(v, nd=2):
    return f"{v:.{nd}f}%"


def pct_trim(v, nd=3):
    s = f"{v:.{nd}f}".rstrip("0").rstrip(".")
    return f"{s}%"


def to_num(s):
    s = str(s).strip().rstrip("%")
    try:
        return float(s)
    except ValueError:
        return 0.0


def normalize_100(values):
    v = np.asarray(values, dtype=float)
    v = v / v.sum() * 100
    r = np.round(v, 2)
    r[np.argmax(r)] += round(100 - r.sum(), 2)  # 尾差并入最大项
    return r


# ---------------- A10 人群画像 ----------------
def load_reference():
    ref = pd.read_excel(REFERENCE_FILE, sheet_name="A10-人群画像分析")
    rng = np.random.default_rng(BASE_SEED + 9)
    dims = []  # [(标签大类, 标签名称, 值类型, [(标签值, 对照值)])]
    for (cat, name), sub in ref.groupby(["标签大类", "标签名称"], sort=False):
        if name in ("常驻城市V2", "活跃商圈v2"):  # 地名类标签不借用, 另行虚构
            dims.append((cat, name, sub["值类型"].iloc[0], []))
            continue
        labels = sub["标签值"].tolist()
        base = np.array([to_num(b) for b in sub["对照地区数值"]]) * rng.lognormal(0, 0.06, len(labels))
        if sub["值类型"].iloc[0] == "占比":
            base = normalize_100(base)
        dims.append((cat, name, sub["值类型"].iloc[0], list(zip(labels, np.round(base, 2)))))
    return dims


def gen_cities(city_names, rng_base, rng_p, masked_n=5):
    """常驻城市: 甲一市为主 (约25%), 省内其它城市次之, 周边省份抬升, 其余长尾"""
    w = []
    for full in city_names:
        prov = full.split("-")[0]
        if full.endswith("-其他"):
            base = 1.5
        elif prov == HOME_PROVINCE:
            base = 25.0
        else:
            base = 6.0 * NEIGHBOR_PROVINCES.get(prov, 1.0)
        w.append(base)
    w = np.array(w) * rng_base.lognormal(0, 0.8, len(w)) * rng_p.lognormal(0, 0.08, len(w))
    # 本地锚点城市固定在约 25% 左右
    home = city_names.index(HOME_CITY)
    w[home] = 0
    w[home] = w.sum() * 0.25 / 0.75 * rng_p.lognormal(0, 0.04)
    vals = w / w.sum() * 99.8
    vals = np.round(vals, 2)
    # 尾部随机 masked_n 个城市数值置为 "-"
    tail = np.argsort(vals)[: max(40, masked_n)]
    masked = set(rng_p.choice(tail, masked_n, replace=False).tolist())
    return [("-" if i in masked else pct(v)) for i, v in enumerate(vals)]


def gen_biz(rng_base, rng_p):
    names = [f"示例商圈{i:02d}-{HOME_CITY_SHORT}" for i in range(1, 81)] + \
            [f"示例商圈{i:02d}-{c}" for i, c in zip(range(81, 101), OTHER_POI_CITIES * 4)]
    cov = 4.0 * np.power(np.arange(1, 101), -0.7) * rng_base.lognormal(0, 0.3, 100) * rng_p.lognormal(0, 0.06, 100)
    return list(zip(names, [pct(max(v, 0.05)) for v in cov]))


def gen_a10(dims, crowd_name, crowd_id, rng_base_seed, rng_p):
    rows = []
    for cat, name, vtype, items in dims:
        rng_base = np.random.default_rng([rng_base_seed, zlib.crc32(name.encode())])  # 两期同底色
        if name == "常驻城市V2":
            city_names = build_fake_cities(np.random.default_rng(BASE_SEED + 3))
            vals = gen_cities(city_names, rng_base, rng_p)
            for full, v in zip(city_names, vals):
                rows.append([cat, name, full, vtype, v, 100, "0.10%"])
            continue
        if name == "活跃商圈v2":
            for biz, v in gen_biz(rng_base, rng_p):
                rows.append([cat, name, biz, vtype, v, 100, "0.10%"])
            continue

        labels = [v for v, _ in items]
        base = np.array([b for _, b in items])
        tilt = np.array([TILT.get((name, v), 1.0) for v in labels])
        noise = rng_base.lognormal(0, 0.15, len(labels)) * rng_p.lognormal(0, 0.06, len(labels))
        if vtype == "占比":
            vals = normalize_100(base * tilt * noise)
        else:  # 人群覆盖度
            vals = np.round(np.minimum(base * tilt * noise * COVERAGE_LEVEL, 95.0), 2)
        for v, val, b in zip(labels, vals, base):
            tgi = int(round(val / b * 100)) if b > 0 else 0
            rows.append([cat, name, v, vtype, pct(val), tgi, pct(b)])

    df = pd.DataFrame(rows, columns=["标签大类", "标签名称", "标签值", "值类型", "数值", "TGI", "对照地区数值"])
    df.insert(0, "人群名称", crowd_name)
    df.insert(1, "人群ID", crowd_id)
    df.insert(2, "人员类型", "全部")
    df.insert(9, "对照地区", "全国")
    return df[["人群名称", "人群ID", "人员类型", "标签大类", "标签名称", "标签值", "值类型", "数值", "TGI", "对照地区", "对照地区数值"]]


# ---------------- F61 职住地 ----------------
def gen_f61(crowd_name, crowd_id, rng_base, rng_p, n=800):
    rows = []
    for ltype, word, top in (("工作地", "示例写字楼", 0.30), ("居住地", "示例小区", 0.55)):
        lng = CENTER_LNG + rng_base.normal(0, 0.12, n)
        lat = CENTER_LAT + rng_base.normal(0, 0.09, n)
        far = rng_base.random(n) < 0.08  # 少量外地点位
        lng[far] = FAR_LNG + rng_base.normal(0, 0.1, far.sum())
        lat[far] = FAR_LAT + rng_base.normal(0, 0.08, far.sum())
        share = top * np.power(np.arange(1, n + 1), -0.45) * rng_p.lognormal(0, 0.05, n)
        order = np.argsort(-share)
        for rank, i in enumerate(order, start=1):
            rows.append([ltype, rank, f"{word}{i + 1:03d}", pct_trim(max(share[i], 0.005)),
                         round(lng[i], 6), round(lat[i], 6)])
    df = pd.DataFrame(rows, columns=["地点类型", "排名", "名称", "占比", "经度", "纬度"])
    df.insert(0, "人群名称", crowd_name)
    df.insert(1, "人群ID", crowd_id)
    df.insert(2, "人员类型", "全部")
    return df


# ---------------- F120 热门到访 ----------------
def gen_f120(crowd_name, crowd_id, rng_base, rng_p, n=30):
    rows = []
    for cat, (word, details) in POI_CATS.items():
        top = rng_base.integers(4500, 6200)
        heat = top * np.power(np.arange(1, n + 1), -0.08) * rng_p.lognormal(0, 0.02, n)
        lng = CENTER_LNG + rng_base.normal(0, 0.08, n)
        lat = CENTER_LAT + rng_base.normal(0, 0.06, n)
        names = [f"示例{word}{i:02d}" for i in range(1, n + 1)]
        if cat == "旅游景点":
            names[0] = f"{SCENIC_NAME}(示例)"  # 景区本身排在景点类第一
        city = [HOME_CITY_SHORT if rng_base.random() > 0.12 else rng_base.choice(OTHER_POI_CITIES) for _ in range(n)]
        detail = [details[0] if i == 0 else rng_base.choice(details) for i in range(n)]
        biz = [f"示例商圈{rng_base.integers(1, 30):02d}" for _ in range(n)]
        ext = []
        for i in range(n):
            if cat == "美食" and rng_base.random() < 0.6:
                ext.append(f"人均消费{rng_base.integers(20, 180)}元")
            elif cat == "酒店宾馆" and rng_base.random() < 0.9:
                ext.append(f"酒店起价{rng_base.integers(99, 900)}元")
            elif cat == "旅游景点":
                ext.append("景区级别aaaaa" if i == 0 else rng_base.choice(["景区级别aaaa", "景区级别aaa", "景区级别其他", "景区级别"]))
            else:
                ext.append(np.nan)
        order = np.argsort(-heat)
        for rank, i in enumerate(order, start=1):
            prov = f"{city[i][0]}省"
            rows.append(["全国", cat, rank, names[i], city[i], f"{prov}{city[i]}示例区示例路{i + 1}号",
                         detail[i], int(heat[i]), ext[i], round(lng[i], 6), round(lat[i], 6), biz[i]])
    df = pd.DataFrame(rows, columns=["分析范围", "POI类别", "排名", "POI名称", "城市", "地址", "类别明细",
                                     "热度", "扩展信息", "经度", "纬度", "商圈"])
    df.insert(0, "人群名称", crowd_name)
    df.insert(1, "人群ID", crowd_id)
    df.insert(2, "人员类型", "全部")
    return df


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    dims = load_reference()
    for p in PERIODS:
        crowd_name = f"{SCENIC_NAME}{p['label']}"
        rng_p = np.random.default_rng(p["seed"])
        sheets = {
            "F61-职住地分析": gen_f61(crowd_name, p["crowd_id"], np.random.default_rng(BASE_SEED), rng_p),
            "F120-热门到访地点分析": gen_f120(crowd_name, p["crowd_id"], np.random.default_rng(BASE_SEED + 1), rng_p),
            "A10-人群画像分析": gen_a10(dims, crowd_name, p["crowd_id"], BASE_SEED + 2, rng_p),
        }
        out = OUT_DIR / f"{crowd_name}_{p['crowd_id']}.xlsx"
        with pd.ExcelWriter(out) as xw:
            for name, df in sheets.items():
                df.to_excel(xw, sheet_name=name, index=False)
        print(f"✅ {out.relative_to(REPO_ROOT)}  " + "  ".join(f"{k}:{len(v)}行" for k, v in sheets.items()))


if __name__ == "__main__":
    main()
