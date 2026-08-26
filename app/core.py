#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
水产日单生成器 · 核心算账逻辑（纯算法，无 UI、无 openpyxl、不联网）。

抽取自桌面版 fish_calc.py，供安卓 App 复用，保证「手机端算的钱」与「桌面端算的钱」
完全一致。本模块只负责：
  - 品种/规格定义与价格（按生效日）
  - 规格识别 + 语音/口语纠错（兆/扎/条/早/招→朝，大头→花鲢，汉字数字→阿拉伯）
  - 客户别名/错别字归一化
  - 源数据解析（parse_text）
  - 算钱（优惠 eff_price + 取整 round_fish ≥0.8进1）
  - 生成结构化「日单模型」（build_model / build_day_models）

数据（价格、客户）由外部 storage 层加载后通过 init_prices / init_customers 注入，
本模块不直接读写文件，便于单测与跨平台复用。
"""
import re
import json
import math
import datetime
from collections import Counter, defaultdict

# ===================== 品种 / 规格主数据 =====================
GRASS = ("草鱼", [("9朝", "9草", 0.10), ("10朝", "10草", 0.15), ("11朝", "11草", 0.20),
                  ("12朝", "12草", 0.30), ("3寸", "3草", 0.45), ("4寸", "4草", 0.70),
                  ("5寸", "5草", 1.00), ("6寸", "6草", 1.70), ("7寸", "7草", 3.00), ("8寸", "8草", 4.00)])
HUA   = ("花鲢", [("9朝", "9花", 0.10), ("10朝", "10花", 0.15), ("11朝", "11花", 0.20),
                  ("12朝", "12花", 0.30), ("3寸", "3花", 0.40), ("4寸", "4花", 0.60),
                  ("5寸", "5花", 1.00), ("6寸", "6花", 1.40)])
CRU   = ("鲫鱼", [("8鲫", "8鲫", 0.10), ("9鲫", "9鲫", 0.10), ("10鲫", "10鲫", 0.10)])
BAI   = ("白鲢", [("10白鲢", "10白鲢", 0.10), ("11白鲢", "11白鲢", 0.15), ("12白鲢", "12白鲢", 0.20)])
OTHERS = [
    ("叉尾鮰", [("无规格", "无规格", 0.30)]),
    ("黄颡鱼", [("无规格", "无规格", 0.10)]),
    ("罗非鱼", [("无规格", "无规格", 0.05)]),
    ("红罗非", [("无规格", "无规格", 0.18)]),
    ("塘鲺",   [("8-9cm", "8-9cm", 0.25)]),
    ("桂花鳜鱼", [("4-5cm", "4-5cm", 0.95), ("5-6cm", "5-6cm", 1.00), ("6-7cm", "6-7cm", 1.10),
                  ("7-8cm", "7-8cm", 1.30), ("8-9cm", "8-9cm", 1.40)]),
]

ITEMS = []
for species, specs in [GRASS, HUA, CRU, BAI] + OTHERS:
    for guige, such_eng, price in specs:
        ITEMS.append({"species": species, "guige": guige, "such_eng": such_eng, "price": price})

# ===================== 别名索引（自动构建） =====================
ALIAS = {}

def norm(s):
    return s.replace(" ", "").replace("　", "").replace("\t", "").lower()

def add(key, item):
    ALIAS[norm(key)] = item

guige_counter = Counter(i["guige"] for i in ITEMS)
for it in ITEMS:
    sp, gu, se, pr = it["species"], it["guige"], it["such_eng"], it["price"]
    if se and se != "无规格":
        add(se, it)
    if guige_counter[gu] == 1 and gu != "无规格":
        add(gu, it)
    if gu != "无规格":
        add(sp + gu, it)
        add(gu + sp, it)
        m = re.match(r"^(\d+)", gu)
        if m:
            add(sp + m.group(1), it)
    if gu == "无规格":
        add(sp, it)
    if sp == "桂花鳜鱼":
        m = re.match(r"(\d+)-(\d+)cm", gu)
        if m:
            add("桂花" + m.group(1) + "-" + m.group(2), it)
    if sp == "花鲢":
        add(gu + "花", it)          # 口语短写：10朝花 / 3寸花 ...
    if sp == "鲫鱼":
        m_ = re.match(r"(\d+)鲫", gu)
        if m_:
            add(m_.group(1) + "朝鲫鱼", it)   # 口误写法：9朝鲫鱼 → 9鲫（价目表记为「9鲫」）

# 语音纠错别名：洗澡草鱼 → 11朝草鱼（用户确认「洗澡」是「11朝」口误）
_G11 = next((it for it in ITEMS if it["species"] == "草鱼" and it["guige"] == "11朝"), None)
if _G11:
    add("洗澡草鱼", _G11)

# ===================== 语音 / 口语纠错 =====================
CN_NUM = {"零": "0", "一": "1", "二": "2", "两": "2", "三": "3", "四": "4", "五": "5",
          "六": "6", "七": "7", "八": "8", "九": "9"}

def cn_to_arabic(s):
    for k, v in {"二十": "20", "三十": "30", "四十": "40", "五十": "50", "六十": "60",
                 "七十": "70", "八十": "80", "九十": "90", "十一": "11", "十二": "12",
                 "十三": "13", "十四": "14", "十五": "15", "十六": "16", "十七": "17",
                 "十八": "18", "十九": "19", "十": "10"}.items():
        s = s.replace(k, v)
    for k, v in CN_NUM.items():
        s = s.replace(k, v)
    return s

def normalize_code(code):
    c = cn_to_arabic(code)
    c = c.replace("兆", "朝").replace("扎", "朝").replace("条", "朝") \
          .replace("早", "朝").replace("招", "朝")
    c = c.replace("大头", "花鲢")
    return c

def lookup_item(code):
    """返回 (item, 假设说明或None)。先精确匹配，再语音纠错，再 朝→寸 兜底，最后无规格草鱼/花鲢默认9朝。"""
    nc0 = norm(code)
    if nc0 in ("空运箱", "箱子", "运费", "运费箱"):
        return {"species": "费用", "guige": "空运箱", "such_eng": "空运箱", "price": AIRBOX_PRICE}, None
    item = ALIAS.get(norm(code))
    if item:
        return item, None
    nc = normalize_code(code)
    item = ALIAS.get(norm(nc))
    if item:
        return item, f"语音折算为「{nc}」"
    m = re.match(r"^(\d+)朝(.+)$", norm(code))
    if m:
        it = ALIAS.get(norm(f"{m.group(1)}寸{m.group(2)}"))
        if it:
            return it, f"「{code}」按「{m.group(1)}寸」计价（表里大规格用寸，请确认）"
    if norm(code) in ("草鱼", "花鲢"):
        item = ALIAS.get(norm(code + "9朝"))
        if item:
            return item, "无规格，已按9朝计价（请确认）"
    return None, None

# ===================== 价格（按生效日） =====================
PRICE_START = "2026-08-01"
AIRBOX_PRICE = 12.0   # 空运箱单价（元/只）

# 运行时由 storage 注入；单测时可用 _seed_prices()
PRICES = {}

def _seed_prices():
    d = {}
    for species, specs in [GRASS, HUA, CRU, BAI] + OTHERS:
        for guige, such_eng, price in specs:
            d.setdefault(species, {})[guige] = [{"from": PRICE_START, "price": round(price, 2)}]
    return d

def init_prices(prices_dict):
    """注入价格表（结构：{species: {guige: [{from, price}, ...]}}）。"""
    global PRICES
    PRICES = prices_dict or _seed_prices()

def price_on(species, guige, date):
    """返回某规格在 date 当天生效的单价（取 ≤date 的最新生效记录）。"""
    hist = PRICES.get(species, {}).get(guige, [])
    cur = None
    for rec in sorted(hist, key=lambda r: r["from"]):
        if rec["from"] <= date:
            cur = rec["price"]
        else:
            break
    return float(cur) if cur is not None else 0.0

# ===================== 客户纠错（别名 / 错别字） =====================
# 种子值：首次启动时写入本地 JSON，之后以 JSON 为准。
SEED_CUST_ALIAS = {
    "劲": "程劲",
    "滔": "程滔",
    "阿滔": "程滔",
    "茂富": "唐茂富",
    "茂": "郑增茂",
    "校良": "张校良",
    "阿强": "庞强强",
    "阿峰": "峰",
    "阿巫": "巫",
    "家良": "张家良",
    "阿亮": "水产亮",
    "亮": "水产亮",
    "阿晓": "晓",
    "阿贤": "贤",
    "水产贤": "贤",
    "阿邱": "邱",
    # 钦 别称（2026-08-20 增补，与桌面引擎同步）
    "阿钦": "钦",
    "阿青": "钦",
    "青": "钦",
    "清": "钦",
    "阿清": "钦",
}
SEED_CUST_FIX = {
    "陈妙珍": "程妙珍",
    "陈汉辉": "程汉辉",
    "曹伟": "朝伟",
    "林益建": "林毅剑",   # 据通用称谓清单推断（清单仅有林毅剑）
    "林义建": "林毅剑",   # 语音误识（义/毅同音 yì；同林益建→林毅剑）
    "张孝良": "张校良",   # 语音误识（孝/校同音 xiào）
    "林培明": "凌培铭",   # 语音/形近误识（铭/明同音、林/凌形近；凌培铭为已知活跃客户）
    "张高义": "张高艺",   # 语音误识（义/艺同音；清单仅有张高艺）
    "庆林": "庆玲",       # 语音误识（林/玲同音 lín/líng；清单仅有庆玲）
    "庆龄": "庆玲",       # 语音误识（龄/玲同音 líng；清单仅有庆玲）
    "崔晋": "崔进",       # 语音误识（晋/进同音 jìn；清单仅有崔进）
    "崔劲": "崔进",       # 语音误识（劲/进近音 jìn/jìng；清单仅有崔进）
    "崔静": "崔进",       # 语音误识（静/进近音 jìng/jìn；清单仅有崔进）
}
SEED_CUST_LIST = {
    "健仔","程劲","程滔","凌培铭","陈宇","君仔","张文栋","唐茂富","郑增茂","朝伟",
    "程汉辉","程妙珍","林毅剑","钦","黄灿","张校良","李志","小杜","袁俊","庞强强",
    "李文杰","廖辉","崔侠","肖顺","金诚","春丰","张高艺","黎迎","邓卫","龙溪",
    "峰","锡富","崔武","幸生","均宝","国良","庆玲","崔进","巫","张家良",
    "华南劲","水产亮","中渔水产","江权","江文","晓","贤","天才","肥三","邱","王通","崔起",
}

CUST_ALIAS, CUST_FIX, CUST_LIST = {}, {}, set()

def init_customers(alias=None, fix=None, lst=None):
    """注入客户映射；缺省时用种子值。"""
    global CUST_ALIAS, CUST_FIX, CUST_LIST
    CUST_ALIAS = dict(alias) if alias is not None else dict(SEED_CUST_ALIAS)
    CUST_FIX = dict(fix) if fix is not None else dict(SEED_CUST_FIX)
    CUST_LIST = set(lst) if lst is not None else set(SEED_CUST_LIST)

def fix_cust(name):
    n = norm(name)
    n = re.sub(r"[（(].*?[)）]", "", n).strip()   # 去掉括号注释，如「程劲（修改后）」→「程劲」
    return CUST_ALIAS.get(n) or CUST_FIX.get(n) or n

def check_customer(name, assumptions):
    """归一化客户名；若结果不在已知客户全集 CUST_LIST，非阻断地记录一条提示（疑似新客户/别称未登记）。"""
    n = fix_cust(name)
    if n not in CUST_LIST:
        assumptions.append(f"客户「{name}」疑似新客户/别称未登记（已按原样保留），请确认")
    return n

# ===================== 解析 =====================
def norm_year(y):
    y = int(y)
    return f"{2000 + y:04d}" if y < 100 else f"{y:04d}"

DATE_RE = re.compile(r"(\d{2,4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})")
CUST_DATE_RE = re.compile(r"^(\S+)\s+(\d{2,4})[-/.](\d{1,2})[-/.](\d{1,2})\s*$")
CUST_RE = re.compile(r"^(客户|买主|姓名|订货人|老板)[\s:：]*(.+)$")
QTY_RE  = re.compile(r"^(.*?)(?:[×x*X]\s*)?(\d+(?:\.\d+)?)\s*(尾|条|个|只)?\s*$")
COLON_RE = re.compile(r"^(\S+?)[:：]\s*(.+)$")
CHN_DATE_RE = re.compile(r"(\d{1,2})\s*月\s*(\d{1,2})\s*日\b")  # 支持「8月13日」中文日期（年取当前年）

def parse_text(text):
    """解析源数据文本，返回 (blocks, unmatched, assumptions)。
    blocks: [{date, customer, entries:[{item, qty}], ts}, ...]
    unmatched: 无法识别的行（规格无匹配 / 缺日期客户 / 无法识别条数）
    assumptions: 折算/纠错/疑似新客户 的说明列表"""
    blocks, unmatched, assumptions = [], [], []
    cur_date = cur_cust = None
    cur = None
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    for raw in text.splitlines():
        line = raw.strip()
        if not line:
            continue
        # 去掉条目前的序号/项目前缀（如「1. 」「2、」「3) 」「- 」「• 」），避免干扰识别
        line = re.sub(r"^\s*(?:\d+[.、)]|[-–—•*·])\s*", "", line)
        # 客户+日期同行（如「张文栋 26-08-08」），优先于单独日期判断
        cd = CUST_DATE_RE.match(line)
        if cd:
            cur_cust = check_customer(cd.group(1).strip(), assumptions)
            cur_date = f"{norm_year(cd.group(2))}-{int(cd.group(3)):02d}-{int(cd.group(4)):02d}"
            cur = {"date": cur_date, "customer": cur_cust, "entries": [], "ts": now}
            blocks.append(cur)
            continue
        dm = DATE_RE.search(line)
        if dm:
            cur_date = f"{norm_year(dm.group(1))}-{int(dm.group(2)):02d}-{int(dm.group(3)):02d}"
            continue
        # 中文日期：X月Y日（如「8月13日」，年取当前年）—— 兼容自然写法
        cm = CHN_DATE_RE.search(line)
        if cm:
            cur_date = f"{datetime.datetime.now().year}-{int(cm.group(1)):02d}-{int(cm.group(2)):02d}"
            continue
        cm = CUST_RE.match(line)
        if cm:
            cur_cust = check_customer(cm.group(2).strip(), assumptions)
            cur = {"date": cur_date, "customer": cur_cust, "entries": [], "ts": now}
            blocks.append(cur)
            continue
        # 紧凑写法：支持两种冒号格式
        #   A) 客户名：代码 数量  → 切换客户并加一条
        #   B) 代码：数量        → 沿用当前客户追加一条（如「9草：110条」）
        col = COLON_RE.match(line)
        if col:
            pre = col.group(1).strip()
            rest = col.group(2).strip()
            qm = QTY_RE.match(rest)
            if qm:
                item, note = lookup_item(qm.group(1).strip())
                if item:   # 情况A：客户名：代码 数量
                    qty = float(qm.group(2))
                    if note:
                        assumptions.append((line, note))
                    cur_cust = pre
                    price = item["price"] if item.get("species") == "费用" else price_on(item["species"], item["guige"], cur_date)
                    _it = dict(item); _it["price"] = price
                    cur = {"date": cur_date, "customer": fix_cust(pre), "entries": [{"item": _it, "qty": qty}], "ts": now}
                    blocks.append(cur)
                    continue
            if cur is not None:
                item, note = lookup_item(pre)
                if item and QTY_RE.match(rest):   # 情况B：代码：数量
                    qty = float(QTY_RE.match(rest).group(2))
                    if note:
                        assumptions.append((line, note))
                    price = item["price"] if item.get("species") == "费用" else price_on(item["species"], item["guige"], cur_date)
                    _it = dict(item); _it["price"] = price
                    cur["entries"].append({"item": _it, "qty": qty})
                    continue
            unmatched.append((line, "冒号写法无法识别（应为「客户：代码 数量」或「代码：数量」）"))
            continue
        # 独立成行的客户名（不含任何数字、非日期）→ 切换客户
        if not re.search(r"\d", line) and not DATE_RE.search(line):
            cur_cust = check_customer(line, assumptions)
            cur = {"date": cur_date, "customer": cur_cust, "entries": [], "ts": now}
            blocks.append(cur)
            continue
        # 普通条目（沿用当前客户）
        if cur is None or cur_date is None or cur_cust is None:
            unmatched.append((line, "缺少日期或客户，已忽略"))
            continue
        qm = QTY_RE.match(line)
        if not qm:
            unmatched.append((line, "无法识别条数"))
            continue
        code = qm.group(1).strip()
        qty = float(qm.group(2))
        item, note = lookup_item(code)
        if item is None:
            unmatched.append((line, f"价目表无匹配：{code}"))
            continue
        if note:
            assumptions.append((line, note))
        _it = dict(item); _it["price"] = price_on(item["species"], item["guige"], cur_date)
        cur["entries"].append({"item": _it, "qty": qty})
    return blocks, unmatched, assumptions

# ===================== 算钱 =====================
def round_fish(value):
    """鱼苗货款取整（按单项计算）：小数 ≥0.8 进一位，<0.8 舍去（例：12.8→13，12.7→12）。"""
    f = math.floor(value)
    frac = value - f
    return f + 1 if frac >= 0.8 - 1e-9 else f

def round_note(raw):
    """取整说明列：仅当原始（未取整）金额含小数时才写出，便于核对取整差异；
    整数金额留空（与约定一致：没小数就空着）。"""
    if abs(raw - round(raw)) < 1e-9:
        return ""
    return fmt_money(raw)

# 特定客户优惠（单位价让利，元/尾）
DISCOUNT_CUSTOMERS = {"程劲", "程滔"}
DISCOUNT_RULES = {
    ("草鱼", "11朝"): 0.02,
    ("草鱼", "12朝"): 0.02,
    ("草鱼", "4寸"): 0.05,
}
def eff_price(item, customer):
    """返回客户专属优惠后的单价；非优惠客户或无关品种原样返回。"""
    if customer in DISCOUNT_CUSTOMERS:
        d = DISCOUNT_RULES.get((item["species"], item["guige"]))
        if d:
            return round(item["price"] - d, 2)
    return item["price"]

# ===================== 文案辅助 =====================
def fmt_qty(q):
    return int(q) if float(q).is_integer() else q

def fmt_money(v):
    """金额显示：最多两位小数，去掉末尾多余的 0（12.10→12.1，12.00→12）。"""
    return f"{v:.2f}".rstrip("0").rstrip(".")

def label_of(it):
    return it["such_eng"] if (it["such_eng"] and it["such_eng"] != "无规格") else it["guige"]

def merged_label(it, qty):
    """合并格式用：把「俗称 + 条数」合成一个单元格，如「12草200条」。
    无俗称品种（罗非鱼等）用品种名，避免「无规格」。"""
    se = it.get("such_eng")
    name = se if (se and se != "无规格") else it["species"]
    return f"{name}{fmt_qty(qty)}条"

# ===================== 日单模型 =====================
def build_model(date_str, day_blocks):
    """把一个日期的客户块渲染成结构化模型（不依赖 openpyxl）。
    返回：
    {
      "date": "2026-08-19",
      "date_label": "26年08月19日",
      "customers": [
        {"name": "健仔",
         "rows": [{"label":"10草400条","price":0.15,"subtotal":60,"note":""}, ...],
         "total_qty": 3800, "subtotal": 1290, "note_raw": ""},
        ...
      ],
      "grand_total": 4679, "grand_note": ""
    }
    """
    y, m, d = date_str.split("-")
    day_label = f"{int(y) % 100:02d}年{int(m):02d}月{int(d):02d}日"
    customers = []
    grand = 0.0
    grand_raw = 0.0
    for b in day_blocks:
        sub = 0.0
        sub_raw = 0.0
        sq = 0.0
        rows = []
        for e in b["entries"]:
            it, qty = e["item"], e["qty"]
            raw = eff_price(it, b["customer"]) * qty
            lt = round_fish(raw)
            sub += lt
            sub_raw += raw
            grand += lt
            grand_raw += raw
            if it.get("species") != "费用":   # 费用项（箱/只）不计入「条数」汇总
                sq += qty
            rows.append({
                "label": merged_label(it, qty),
                "price": round(eff_price(it, b["customer"]), 2),
                "subtotal": lt,
                "note": round_note(raw),
            })
        customers.append({
            "name": b["customer"],
            "rows": rows,
            "total_qty": fmt_qty(sq),
            "subtotal": round(sub, 2),
            "note_raw": round_note(sub_raw),
        })
    return {
        "date": date_str,
        "date_label": day_label,
        "customers": customers,
        "grand_total": round(grand, 2),
        "grand_note": round_note(grand_raw),
    }

def build_day_models(blocks):
    """按日期分组，返回当日单模型列表（每个日期一个）。"""
    by_date = defaultdict(list)
    for b in blocks:
        by_date[b["date"]].append(b)
    return [build_model(dt, bs) for dt, bs in sorted(by_date.items())]
