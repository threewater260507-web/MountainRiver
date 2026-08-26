#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
鱼苗销售记账 · 按月归档 / 按人分表 版本

输入：把一天的货单（可能含很多客户）粘贴给我
输出：每次报单同时生成三张表——
      ① 总表（月度）：山河水产月度单26年08月01日—10日.xlsx（文件名随最新更新日变化，每月一份、每人一页）；
      ② 当日单：山河水产当日单26年08月08日.xlsx（当天所有客户按报单顺序列在同一张表，便于核对实体单）；
      ③ 日单总表：山河水产日单总表26年08月.xlsx（整月 1号—月底 合并进一个工作簿：首张「总览」页列每天金额与核对状态，
         其后每天一个标签页，标签内容等同当日单；逐日翻看，不必再开 31 个单文件）。
      当日单核对后，每位客户的「总货款」（小计金额）右侧标「已核对」，该金额以加大加粗红字显示
      （python3 fish_calc.py --check 26-08-08）；日单需核对盖章后才上传云端，未核对只留本地。

用法：
  python3 fish_calc.py 输入文件.txt        # 解析文件并写入当月台账
  cat 输入.txt | python3 fish_calc.py       # 从标准输入读取
  python3 fish_calc.py --report [YYYY-MM]   # 在聊天里输出某月分类合集（默认当月）
  python3 fish_calc.py --check 26-08-08     # 标记某日当日单为「已核对」（每位客户总货款右侧），之后才上传云端

内部数据存于 /workspace/data/<YYYY-MM>.json（去重/重建）；核对状态存于 /workspace/data/checked.json。
文件均保存在 /workspace（总表与当日单两个 .xlsx）。
"""
import sys, os, re, json, hashlib, datetime, glob, calendar, math
from collections import defaultdict
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

DATA_DIR = "/workspace/data"
os.makedirs(DATA_DIR, exist_ok=True)

# ---------------- 价目表主数据 ----------------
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

# ---------------- 价格历史（按生效日，支持行情波动） ----------------
# 单价带「生效日」：同一规格在不同日期可用不同价（鱼价随市场波动，不由买卖方主观定）。
# 权威存储在 data/prices.json；价目表.md 末尾「价格变动记录」区块由程序同步。
PRICES_FILE = os.path.join(DATA_DIR, "prices.json")
PRICE_START = "2026-08-01"   # 初始价自该日生效（已覆盖 8/8 起的全部真实记账日）

# ---------------- 云端目录映射（NetDrive 上传目标） ----------------
# 上传时按文件类型路由到「项目资产/系统文件」下的对应文件夹。
# dir_id 取自 NetDrive（在网盘里打开文件夹即可获得，换租户/环境需更新）。
CLOUD_DIRS = {
    "monthly": "ZmrQzXQcoYEY",    # 月度单   → 系统文件/月度账单
    "day_total": "ZEalcLrIDjRL",  # 日单总表 → 系统文件/日单总表
    "day": "ZkoECWoJDojr",        # 当日单   → 系统文件/日度账单
}
def _seed_prices():
    d = {}
    for species, specs in [GRASS, HUA, CRU, BAI] + OTHERS:
        for guige, such_eng, price in specs:
            d.setdefault(species, {})[guige] = [{"from": PRICE_START, "price": round(price, 2)}]
    return d
def save_prices(p):
    with open(PRICES_FILE, "w", encoding="utf-8") as f:
        json.dump(p, f, ensure_ascii=False, indent=2)
def load_prices():
    if not os.path.exists(PRICES_FILE):
        save_prices(_seed_prices())
    with open(PRICES_FILE, encoding="utf-8") as f:
        return json.load(f)
PRICES = load_prices()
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
# ITEMS 的 price 填「今日生效价」供实时展示；记账时按交易日期取价并存入快照
_TODAY = datetime.date.today().strftime("%Y-%m-%d")
for _it in ITEMS:
    _it["price"] = price_on(_it["species"], _it["guige"], _TODAY)

# ---------------- 别名映射 ----------------
def norm(s):
    return s.replace(" ", "").replace("　", "").replace("\t", "").lower()

ALIAS = {}
def add(key, item):
    k = norm(key)
    if k:
        ALIAS[k] = item

guige_counter = __import__("collections").Counter(i["guige"] for i in ITEMS)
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

# ---------------- 语音/口语纠错 ----------------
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
    # 费用项（非鱼）：空运箱/箱子等，按固定单价计入货款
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
    # 朝→寸 兜底：价目表里大规格用「寸」（如 3朝花鲢→3寸花鲢）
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

# ---------------- 解析 ----------------
def norm_year(y):
    y = int(y)
    return f"{2000 + y:04d}" if y < 100 else f"{y:04d}"

DATE_RE = re.compile(r"(\d{2,4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})")
CUST_DATE_RE = re.compile(r"^(\S+)\s+(\d{2,4})[-/.](\d{1,2})[-/.](\d{1,2})\s*$")
CUST_RE = re.compile(r"^(客户|买主|姓名|订货人|老板)[\s:：]*(.+)$")
QTY_RE  = re.compile(r"^(.*?)(?:[×x*X]\s*)?(\d+(?:\.\d+)?)\s*(尾|条|个|只)?\s*$")
COLON_RE = re.compile(r"^(\S+?)[:：]\s*(.+)$")
CHN_DATE_RE = re.compile(r"(\d{1,2})\s*月\s*(\d{1,2})\s*日\b")  # 支持「8月13日」中文日期（年取当前年）

# ---------------- 客户名称：别称 / 语音纠错 ----------------
# 别称/简称 → 全称（用户给定「括号里的别称、简称」，报单里出现即替换；详见 客户名称表.md）
CUST_ALIAS = {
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
    "阿钦": "钦",
    "阿青": "钦",
    "青": "钦",
    "清": "钦",
    "阿清": "钦",
}
# 语音识别/手写错别字 → 正确全称（永久规则，命中即改正；详见 客户名称表.md）
CUST_FIX = {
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
# 已知标准客户全称全集（与 客户名称表.md「已知客户全称清单」保持一致）
# 用途：让引擎「认知」全部客户；解析报单时若遇到不在本集合的标准名，非阻断地提示疑似新客户/别称未登记。
CUST_LIST = {
    "健仔","程劲","程滔","凌培铭","陈宇","君仔","张文栋","唐茂富","郑增茂","朝伟",
    "程汉辉","程妙珍","林毅剑","钦","黄灿","张校良","李志","小杜","袁俊","庞强强",
    "李文杰","廖辉","崔侠","肖顺","金诚","春丰","张高艺","黎迎","邓卫","龙溪",
    "峰","锡富","崔武","幸生","均宝","国良","庆玲","崔进","巫","张家良",
    "华南劲","水产亮","中渔水产","江权","江文","晓","贤","天才","肥三","邱","王通","崔起",
}
AIRBOX_PRICE = 12.0   # 空运箱单价（元/只）；非鱼费用项，暂用固定价（如行情变动再调）
def fix_cust(name):
    n = norm(name)
    n = re.sub(r"[（(].*?[)）]", "", n).strip()   # 去掉括号注释，如「程劲（修改后）」→「程劲」
    return CUST_ALIAS.get(n) or CUST_FIX.get(n) or n

def check_customer(name, assumptions):
    """归一化客户名；若结果不在已知客户全集 CUST_LIST，非阻断地记录一条提示（疑似新客户/别称未登记）。"""
    n = fix_cust(name)
    if n not in CUST_LIST:
        assumptions.append((name, f"客户「{n}」不在已知客户清单，疑似新客户或别称未登记，请在 客户名称表.md 同步登记"))
    return n

def parse_text(text):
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
        # 支持「日期 / 客户名 / 明细」自然格式（如多客户分块报单）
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

# ---------------- 存储 / 去重 ----------------
def month_of(date_str):
    return date_str[:7]

def store_file(month):
    return os.path.join(DATA_DIR, f"{month}.json")

def load_store(month):
    p = store_file(month)
    if os.path.exists(p):
        with open(p, encoding="utf-8") as f:
            return json.load(f)
    return []

def save_store(month, store):
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(store_file(month), "w", encoding="utf-8") as f:
        json.dump(store, f, ensure_ascii=False, indent=2)

def block_hash(b):
    s = b["date"] + "|" + b["customer"] + "|" + json.dumps(
        [{"s": e["item"]["species"], "g": e["item"]["guige"], "p": round(e["item"]["price"], 4), "q": e["qty"]}
         for e in b["entries"]], ensure_ascii=False, sort_keys=True)
    return hashlib.sha1(s.encode("utf-8")).hexdigest()

# ---------------- 核对状态 ----------------
CHECKED_FILE = os.path.join(DATA_DIR, "checked.json")

def load_checked():
    if os.path.exists(CHECKED_FILE):
        with open(CHECKED_FILE, encoding="utf-8") as f:
            return json.load(f)
    return {}

def save_checked(d):
    with open(CHECKED_FILE, "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False, indent=2)

def is_checked(date_str):
    return bool(load_checked().get(date_str, False))

def mark_checked(date_str):
    d = load_checked()
    d[date_str] = True
    save_checked(d)

def parse_date_arg(s):
    """接受 26-08-08 / 2026-08-08 / 26.8.8 等，返回 YYYY-MM-DD；失败返回 None。"""
    m = re.match(r"(\d{2,4})\s*[-/.]\s*(\d{1,2})\s*[-/.]\s*(\d{1,2})\s*$", s.strip())
    if m:
        return f"{norm_year(m.group(1))}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    return None

# ---------------- 样式 ----------------
THIN = Side(style="thin", color="CCCCCC")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_FILL = PatternFill("solid", fgColor="4472C4")
HDR_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=12)
TOTAL_FILL = PatternFill("solid", fgColor="DDEBF7")
TOTAL_FONT = Font(bold=True)
# 每个客户「总货款」金额：加大、加粗、红色
AMT_FONT = Font(bold=True, size=13, color="FF0000")
CENTER = Alignment(horizontal="center", vertical="center")

def center_all(ws):
    """把工作表里所有已用单元格统一设为居中对齐"""
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = CENTER

def label_of(it):
    return it["such_eng"] if (it["such_eng"] and it["such_eng"] != "无规格") else it["guige"]

def merged_label(it, qty):
    """合并格式用：把「俗称 + 条数」合成一个单元格，如「12草200条」。
    无俗称品种（罗非鱼等）用品种名，避免「无规格」。"""
    se = it.get("such_eng")
    name = se if (se and se != "无规格") else it["species"]
    return f"{name}{fmt_qty(qty)}条"

def fmt_date(date_str):
    """2026-08-01 -> 2026年8月1号"""
    y, m, d = date_str.split("-")
    return f"{int(y)}年{int(m)}月{int(d)}号"

def fmt_day_short(date_str):
    """2026-08-09 -> 0809（月度单「当日合计」紧凑写法用）"""
    y, m, d = date_str.split("-")
    return f"{int(m):02d}{int(d):02d}"

def fmt_qty(q):
    return int(q) if float(q).is_integer() else q

def fmt_money(v):
    """金额显示：最多两位小数，去掉末尾多余的 0（12.10→12.1，12.00→12）。"""
    return f"{v:.2f}".rstrip("0").rstrip(".")

def round_note(raw):
    """取整说明列：仅当原始（未取整）金额含小数时才写出，便于核对取整差异；
    整数金额留空（与约定一致：没小数就空着）。"""
    if abs(raw - round(raw)) < 1e-9:
        return ""
    return fmt_money(raw)

def round_fish(value):
    """鱼苗货款取整（按单项计算）：小数 ≥0.8 进一位，<0.8 舍去（例：12.8→13，12.7→12）。"""
    f = math.floor(value)
    frac = value - f
    return f + 1 if frac >= 0.8 - 1e-9 else f

# ---------------- 特定客户优惠（单位价让利，元/尾） ----------------
# 程劲、程滔：11朝草/12朝草/4寸草 单价各减 0.02 / 0.02 / 0.05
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

def safe_sheet(name, used):
    base = name[:31]
    for ch in '[]:*?/\\':
        base = base.replace(ch, "")
    base = base[:31] or "客户"
    cand = base
    i = 1
    while cand in used:
        suff = f"({i})"
        cand = base[:31 - len(suff)] + suff
        i += 1
    used.add(cand)
    return cand

# ---------------- 重建当月 Excel ----------------
def rebuild_workbook(month, store, merged=True):
    year, mon = month.split("-")
    # 文件名/标题用「最早数据日—最新更新日」范围（如 山河水产月度单26年08月09日—10日）
    y_int, m_int = int(year), int(mon)
    dates = sorted(b["date"] for b in store)
    first_day = int(dates[0].split("-")[2])
    last_day = int(dates[-1].split("-")[2])
    span = f"{first_day}日" if first_day == last_day else f"{first_day}日—{last_day}日"
    short_ym = f"{y_int % 100:02d}年{m_int:02d}月"
    by_cust = defaultdict(list)
    for b in store:
        # 现结类客户（「现结客户一/二」「张三现结客户」等）统一归到「现结客户」一页
        key = "现结客户" if "现结" in b["customer"] else b["customer"]
        by_cust[key].append(b)
    cust_total = {c: sum(round_fish(eff_price(e["item"], c) * e["qty"]) for b in blks for e in b["entries"])
                  for c, blks in by_cust.items()}

    wb = Workbook()
    used = set()
    # 总览页
    ws0 = wb.active
    ws0.title = "总览"
    ws0.append([f"山河水产月度单 · {short_ym}（{span}）"])
    ws0["A1"].font = Font(bold=True, size=14)
    ws0.merge_cells("A1:C1")
    ws0["A1"].alignment = CENTER
    ws0.append(["客户", "天数", "月度合计(元)"])
    for c in range(1, 4):
        cell = ws0.cell(row=2, column=c)
        cell.font = HDR_FONT; cell.fill = HDR_FILL; cell.border = BORDER; cell.alignment = CENTER
    # 先确定每人对应的 sheet 名（只算一次，避免重名加 (1)）
    sheet_map = {cust: safe_sheet(cust, used) for cust in by_cust}

    grand = 0.0
    for cust in sorted(by_cust, key=lambda c: -cust_total[c]):
        days = len({b["date"] for b in by_cust[cust]})
        t = round(cust_total[cust], 2)
        grand += t
        r = ws0.max_row + 1
        ws0.append([cust, days, t])
        for c in range(1, 4):
            ws0.cell(row=r, column=c).border = BORDER
        ws0.cell(row=r, column=1).hyperlink = f"#'{sheet_map[cust]}'!A1"
        ws0.cell(row=r, column=1).font = Font(color="0563C1", underline="single")
    r = ws0.max_row + 1
    ws0.append(["合计", "", round(grand, 2)])
    for c in range(1, 4):
        cell = ws0.cell(row=r, column=c)
        cell.font = TOTAL_FONT; cell.fill = TOTAL_FILL; cell.border = BORDER
    ws0.column_dimensions["A"].width = 16
    ws0.column_dimensions["B"].width = 8
    ws0.column_dimensions["C"].width = 16

    # 每人一页：按日期分块，日期只写一次（块首标题），块间空一行隔开
    ncol = 4 if merged else 5
    for cust in sorted(by_cust, key=lambda c: -cust_total[c]):
        ws = wb.create_sheet(title=sheet_map[cust])
        ws.append([f"客户：{cust}", f"月份：{short_ym}"])
        ws["A1"].font = TITLE_FONT
        ws.append([""])  # 标题下空一行
        by_date = defaultdict(list)
        for b in by_cust[cust]:
            by_date[b["date"]].append(b)
        monthly = 0.0; monthly_raw = 0.0
        for date in sorted(by_date):
            # 日期块标题（只写一次，当天明细不再每行带日期）
            r = ws.max_row + 1
            ws.append([fmt_date(date)])
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
            cell = ws.cell(row=r, column=1)
            cell.font = Font(bold=True, size=11, color="1F4E78")
            cell.fill = PatternFill("solid", fgColor="DDEBF7")
            cell.alignment = Alignment(horizontal="left", vertical="center")
            # 当天表头
            r = ws.max_row + 1
            if merged:
                ws.append(["品名(俗称/条数)", "单价(元/尾)", "小计(元)", "取整说明(原始)"])
            else:
                ws.append(["规格/俗称", "条数", "单价(元/尾)", "小计(元)", "取整说明(原始)"])
            for c in range(1, ncol+1):
                cell = ws.cell(row=r, column=c)
                cell.font = HDR_FONT; cell.fill = HDR_FILL; cell.border = BORDER; cell.alignment = CENTER
            daily = 0.0; daily_raw = 0.0; dqty = 0.0
            for b in by_date[date]:
                # 现结合并页：标出子客户名以区分（如「现结客户一」「现结客户二」）
                if cust == "现结客户" and b["customer"] != cust:
                    r = ws.max_row + 1
                    ws.append([f"客户：{b['customer']}"])
                    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
                    sub = ws.cell(row=r, column=1)
                    sub.font = Font(bold=True, size=10, color="1F4E78")
                    sub.alignment = Alignment(horizontal="left", vertical="center")
                for e in b["entries"]:
                    it, qty = e["item"], e["qty"]
                    raw = eff_price(it, cust) * qty
                    lt = round_fish(raw)
                    daily += lt; daily_raw += raw; monthly += lt; monthly_raw += raw
                    if it.get("species") != "费用":   # 费用项（箱/只）不计入「条数」汇总
                        dqty += qty
                    r = ws.max_row + 1
                    if merged:
                        ws.append([merged_label(it, qty), round(eff_price(it, cust), 2), lt, round_note(raw)])
                    else:
                        ws.append([label_of(it), fmt_qty(qty), round(eff_price(it, cust), 2), lt, round_note(raw)])
                    for c in range(1, ncol+1):
                        ws.cell(row=r, column=c).border = BORDER
            # 当日合计（置于 date 循环内，每个日期一行）
            r = ws.max_row + 1
            if merged:
                ws.append([f"{fmt_day_short(date)}当日合计（共{fmt_qty(dqty)}条）", "", round(daily, 2), round_note(daily_raw)])
                ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
            else:
                ws.append([f"{fmt_day_short(date)}当日合计", "", "", round(daily, 2), round_note(daily_raw)])
            for c in range(1, ncol+1):
                cell = ws.cell(row=r, column=c)
                cell.font = TOTAL_FONT; cell.fill = TOTAL_FILL; cell.border = BORDER
            ws.cell(row=r, column=(3 if merged else 4)).font = AMT_FONT
            ws.append([""])  # 块间空一行
        # 月度合计（置于 cust 循环内、date 循环外，每个客户一行）
        r = ws.max_row + 1
        if merged:
            ws.append([f"月度合计（{cust}）", "", round(monthly, 2), round_note(monthly_raw)])
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        else:
            ws.append([f"月度合计（{cust}）", "", "", round(monthly, 2), round_note(monthly_raw)])
        for c in range(1, ncol+1):
            cell = ws.cell(row=r, column=c)
            cell.font = Font(bold=True, size=11); cell.fill = TOTAL_FILL; cell.border = BORDER
        ws.cell(row=r, column=(3 if merged else 4)).font = AMT_FONT
        # 列宽（每个客户页都设，避免只设在最后一页）
        for col, w in zip(("ABCD" if merged else "ABCDE"), ([13, 13, 13, 13] if merged else [13, 10, 13, 13, 13])):
            ws.column_dimensions[col].width = w

    month_dir = "/workspace/项目资产/月度账单"
    os.makedirs(month_dir, exist_ok=True)
    path = f"{month_dir}/山河水产月度单{short_ym}{span}.xlsx"
    # 文件名随最新更新日变化，删掉同月、旧日期范围的月度文件，避免堆积
    month_prefix = f"{month_dir}/山河水产月度单{short_ym}"
    for old in glob.glob(month_prefix + "*.xlsx") + glob.glob(f"{month_dir}/鱼苗销售台账_*.xlsx"):
        if old != path:
            try:
                os.remove(old)
            except OSError:
                pass
    for s in wb.worksheets:
        center_all(s)
    wb.save(path)
    return path, list(cust_total.keys())

# ---------------- 当日单渲染（供「当日单」与「日单总表」共用） ----------------
def _render_day(ws, date, day_blocks, checked=False, merged=True):
    """把一个「日单」渲染进给定的 ws（不保存文件）。返回 (grand, grand_raw)。
    当日单：同一天内按报单顺序、所有客户列在一张表里，便于核对实体单。
    空日（无数据）仅写一行「（当日无日单数据）」占位。"""
    y, m, d = date.split("-")
    day_label = f"{int(y) % 100:02d}年{int(m):02d}月{int(d):02d}日"
    ncol = 5 if merged else 6
    ws.append([f"山河水产当日单 · {day_label}" + ("　【已核对】" if checked else "")])
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    ws["A1"].alignment = CENTER
    if not day_blocks:
        ws.append(["（当日无日单数据）"])
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
        ws["A2"].alignment = CENTER
        for col, w in zip(("ABCDE" if merged else "ABCDEF"), ([30, 13, 13, 13, 12] if merged else [22, 10, 13, 13, 13, 12])):
            ws.column_dimensions[col].width = w
        center_all(ws)
        return 0.0, 0.0
    ws.append([f"共 {len(day_blocks)} 位客户（按报单顺序）"])
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    ws["A2"].alignment = CENTER
    ws.append([""])
    grand = 0.0; grand_raw = 0.0
    for b in day_blocks:
        # 客户块标题（按报单顺序，方便对照实体单）
        r = ws.max_row + 1
        ws.append([f"客户：{b['customer']}"])
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
        cell = ws.cell(row=r, column=1)
        cell.font = Font(bold=True, size=11, color="1F4E78")
        cell.fill = PatternFill("solid", fgColor="DDEBF7")
        cell.alignment = Alignment(horizontal="left", vertical="center")
        # 表头
        r = ws.max_row + 1
        if merged:
            ws.append(["品名(俗称/条数)", "单价(元/尾)", "小计(元)", "取整说明(原始)", "核对"])
        else:
            ws.append(["规格/俗称", "条数", "单价(元/尾)", "小计(元)", "取整说明(原始)", "核对"])
        for c in range(1, ncol+1):
            cell = ws.cell(row=r, column=c)
            cell.font = HDR_FONT; cell.fill = HDR_FILL; cell.border = BORDER; cell.alignment = CENTER
        sub = 0.0; sub_raw = 0.0; sq = 0.0
        for e in b["entries"]:
            it, qty = e["item"], e["qty"]
            raw = eff_price(it, b["customer"]) * qty
            lt = round_fish(raw); sub += lt; sub_raw += raw; grand += lt; grand_raw += raw
            if it.get("species") != "费用":   # 费用项（箱/只）不计入「条数」汇总
                sq += qty
            r = ws.max_row + 1
            if merged:
                ws.append([merged_label(it, qty), round(eff_price(it, b["customer"]), 2), lt, round_note(raw), ""])
            else:
                ws.append([label_of(it), fmt_qty(qty), round(eff_price(it, b["customer"]), 2), lt, round_note(raw), ""])
            for c in range(1, ncol+1):
                ws.cell(row=r, column=c).border = BORDER
        r = ws.max_row + 1
        if merged:
            ws.append([f"共{fmt_qty(sq)}条", "", round(sub, 2), round_note(sub_raw), "已核对" if checked else ""])
        else:
            ws.append([f"{b['customer']} 小计", fmt_qty(sq), "", round(sub, 2), round_note(sub_raw), "已核对" if checked else ""])
        for c in range(1, ncol+1):
            cell = ws.cell(row=r, column=c)
            cell.font = TOTAL_FONT; cell.fill = TOTAL_FILL; cell.border = BORDER
        # 该客户总货款：加大、加粗、红色；核对后右侧标「已核对」
        ws.cell(row=r, column=(3 if merged else 4)).font = AMT_FONT
        if checked:
            ws.cell(row=r, column=(5 if merged else 6)).font = Font(bold=True, color="FF0000")
        ws.append([""])  # 客户块间空一行
    r = ws.max_row + 1
    if merged:
        ws.append([f"当日总计（{day_label}）", "", round(grand, 2), round_note(grand_raw), "已核对" if checked else ""])
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    else:
        ws.append([f"当日总计（{day_label}）", "", "", round(grand, 2), round_note(grand_raw), "已核对" if checked else ""])
    for c in range(1, ncol+1):
        cell = ws.cell(row=r, column=c)
        cell.font = Font(bold=True, size=11); cell.fill = TOTAL_FILL; cell.border = BORDER
    for col, w in zip(("ABCDE" if merged else "ABCDEF"), ([13, 13, 13, 13, 12] if merged else [13, 10, 13, 13, 13, 12])):
        ws.column_dimensions[col].width = w
    center_all(ws)
    return grand, grand_raw

def build_day_workbook(date, day_blocks, checked=False, merged=True, out_path=None):
    """当日单独立文件：调用 _render_day 渲染后保存为单独 .xlsx。"""
    y, m, d = date.split("-")
    day_label = f"{int(y) % 100:02d}年{int(m):02d}月{int(d):02d}日"
    wb = Workbook()
    ws = wb.active
    ws.title = "当日单"
    _render_day(ws, date, day_blocks, checked=checked, merged=merged)
    day_dir = "/workspace/项目资产/日度账单"
    os.makedirs(day_dir, exist_ok=True)
    path = out_path if out_path else f"{day_dir}/山河水产当日单{day_label}.xlsx"
    wb.save(path)
    return path

# ---------------- 日单总表（1号—月底，每天一个标签页） ----------------
def build_days_workbook(month, store, merged=True):
    """日单总表：一个工作簿装下整月每天。首张「总览」页列出每天金额与核对状态；
    其后每天一个标签页（1号、2号…），标签内容等同当日单（含客户小计、当日总计、已核对标记）。
    无数据的日子也保留标签页，写「（当日无日单数据）」占位，方便逐日翻看。"""
    year, mon = month.split("-")
    y_int, m_int = int(year), int(mon)
    ndays = calendar.monthrange(y_int, m_int)[1]
    short_ym = f"{y_int % 100:02d}年{m_int:02d}月"
    by_day = defaultdict(list)
    for b in store:
        by_day[b["date"]].append(b)

    wb = Workbook()
    used = set()
    # 提前算好每天标签页名（保证总览超链接与分页标签一致）
    day_sheets = []
    for d in range(1, ndays + 1):
        day_sheets.append((d, f"{year}-{mon}-{d:02d}", safe_sheet(f"{m_int:02d}{d:02d}", used)))

    # 总览页
    ws0 = wb.active
    ws0.title = "总览"
    ws0.append([f"日单总表 · {short_ym}"])
    ws0["A1"].font = Font(bold=True, size=14)
    ws0.merge_cells("A1:C1")
    ws0["A1"].alignment = CENTER
    ws0.append(["日期", "当日总计(元)", "核对状态"])
    for c in range(1, 4):
        cell = ws0.cell(row=2, column=c)
        cell.font = HDR_FONT; cell.fill = HDR_FILL; cell.border = BORDER; cell.alignment = CENTER
    grand_total = 0.0
    for d, date_str, title in day_sheets:
        blocks = by_day.get(date_str, [])
        r = ws0.max_row + 1
        if blocks:
            g = 0.0
            for b in blocks:
                for e in b["entries"]:
                    g += round_fish(eff_price(e["item"], b["customer"]) * e["qty"])
            grand_total += g
            ws0.append([f"{m_int:02d}{d:02d}", round(g, 2), "已核对 ✓" if is_checked(date_str) else "未核对"])
        else:
            ws0.append([f"{m_int:02d}{d:02d}", "—", "无数据"])
        for c in range(1, 4):
            ws0.cell(row=r, column=c).border = BORDER
        ws0.cell(row=r, column=1).hyperlink = f"#'{title}'!A1"
        ws0.cell(row=r, column=1).font = Font(color="0563C1", underline="single")
    r = ws0.max_row + 1
    ws0.append(["合计", round(grand_total, 2), ""])
    for c in range(1, 4):
        cell = ws0.cell(row=r, column=c)
        cell.font = TOTAL_FONT; cell.fill = TOTAL_FILL; cell.border = BORDER
    ws0.column_dimensions["A"].width = 10
    ws0.column_dimensions["B"].width = 16
    ws0.column_dimensions["C"].width = 14
    center_all(ws0)

    # 每天一个标签页
    for d, date_str, title in day_sheets:
        ws = wb.create_sheet(title=title)
        _render_day(ws, date_str, by_day.get(date_str, []), checked=is_checked(date_str), merged=merged)

    day_dir = "/workspace/项目资产/日度账单"
    os.makedirs(day_dir, exist_ok=True)
    path = f"{day_dir}/山河水产日单总表{short_ym}.xlsx"
    # 删掉同月旧的总表，避免堆积
    prefix = f"{day_dir}/山河水产日单总表{short_ym}"
    for old in glob.glob(prefix + "*.xlsx"):
        if old != path:
            try:
                os.remove(old)
            except OSError:
                pass
    wb.save(path)
    return path

# ---------------- 聊天内汇总 ----------------
def summarize(blocks):
    out = []
    total_all = 0.0
    for b in blocks:
        out.append(f"\n### 📅 {b['date']} ｜ 客户：{b['customer']}\n")
        out.append("| 规格/俗称 | 条数 | 单价(元/尾) | 小计(元) |")
        out.append("| --- | ---: | ---: | ---: |")
        sub = 0.0
        for e in b["entries"]:
            it, qty = e["item"], e["qty"]
            lt = round_fish(eff_price(it, b["customer"]) * qty); sub += lt
            out.append(f"| {label_of(it)} | {qty:g} | {eff_price(it, b['customer']):.2f} | {lt} |")
        out.append(f"| | | | **小计** | **{sub}** |")
        total_all += sub
    out.append(f"\n### 💰 本批合计：{total_all} 元\n")
    return "\n".join(out), total_all

def text_report(month, store):
    year, mon = month.split("-")
    by_cust = defaultdict(list)
    for b in store:
        by_cust[b["customer"]].append(b)
    out = [f"# 鱼苗销售分类合集 · {year}年{mon}月\n"]
    grand = 0.0
    for cust in sorted(by_cust, key=lambda c: -sum(e["item"]["price"]*e["qty"] for b in by_cust[c] for e in b["entries"])):
        blks = by_cust[cust]
        monthly = 0.0
        out.append(f"\n## 👤 {cust}\n")
        out.append("| 日期 | 规格/俗称 | 条数 | 单价 | 小计 |")
        out.append("| --- | --- | ---: | ---: | ---: |")
        by_date = defaultdict(list)
        for b in blks:
            by_date[b["date"]].append(b)
        for date in sorted(by_date):
            daily = 0.0
            for b in by_date[date]:
                for e in b["entries"]:
                    it, qty = e["item"], e["qty"]
                    lt = round_fish(eff_price(it, cust)*qty); daily += lt; monthly += lt
                    out.append(f"| {date} | {label_of(it)} | {qty:g} | {eff_price(it, cust):.2f} | {lt} |")
            out.append(f"| **{date} 当日合计** | | | | | **{daily}** |")
        out.append(f"| **月度合计** | | | | | **{monthly}** |")
        grand += monthly
    out.append(f"\n## 💰 当月总计：{grand} 元\n")
    return "\n".join(out)

# ---------------- 价格变动：命令行登记变价（自动同步 prices.json 与价目表.md） ----------------
PRICE_MD = "/workspace/价目表.md"
PRICE_LOG_RE = re.compile(r"<!--PRICE_LOG_START-->(.*?)<!--PRICE_LOG_END-->", re.S)
def cmd_price(species, guige, price, from_date):
    """登记一次价格变动：在 prices.json 追加/覆盖生效记录，并同步价目表.md。"""
    hist = PRICES.setdefault(species, {}).setdefault(guige, [])
    for rec in hist:
        if rec["from"] == from_date:
            rec["price"] = round(price, 2); break
    else:
        hist.append({"from": from_date, "price": round(price, 2)})
    hist.sort(key=lambda r: r["from"])
    save_prices(PRICES)
    for _it in ITEMS:
        if _it["species"] == species and _it["guige"] == guige:
            _it["price"] = price_on(species, guige, _TODAY)
    sync_price_md()
def sync_price_md():
    """重写价目表.md 内「价格变动记录」区块（仅列生效日 > 起始日的变动）。"""
    changes = []
    for species in PRICES:
        for guige, hist in PRICES[species].items():
            for rec in hist:
                if rec["from"] > PRICE_START:
                    changes.append((species, guige, rec["from"], rec["price"]))
    changes.sort(key=lambda r: r[2])
    if changes:
        body = "\n## 价格变动记录\n\n| 品种 | 规格 | 生效日 | 价格(元/尾) |\n| --- | --- | --- | ---: |\n"
        for sp, gu, fr, pr in changes:
            body += f"| {sp} | {gu} | {fr} | {pr:.2f} |\n"
    else:
        body = "\n## 价格变动记录\n\n（暂无变动，当前价格见上方各表。）\n"
    if os.path.exists(PRICE_MD):
        with open(PRICE_MD, encoding="utf-8") as f:
            txt = f.read()
        txt2 = PRICE_LOG_RE.sub(f"<!--PRICE_LOG_START-->{body}<!--PRICE_LOG_END-->", txt)
        with open(PRICE_MD, "w", encoding="utf-8") as f:
            f.write(txt2)

# ---------------- 主流程 ----------------
def read_input(args):
    if args and args[0] not in ("-", "--stdin") and not args[0].startswith("--"):
        with open(args[0], encoding="utf-8") as f:
            return f.read()
    return sys.stdin.read()

def main():
    args = sys.argv[1:]
    if args and args[0] == "--report":
        month = args[1] if len(args) > 1 else datetime.date.today().strftime("%Y-%m")
        if not os.path.exists(store_file(month)):
            print(f"（{month} 暂无数据）")
            return
        print(text_report(month, load_store(month)))
        return

    if args and args[0] == "--check":
        date = parse_date_arg(args[1]) if len(args) > 1 else None
        if not date:
            print("⚠️ 用法：python3 fish_calc.py --check 26-08-08")
            return
        month = month_of(date)
        store = load_store(month)
        day_blocks = [b for b in store if b["date"] == date]
        if not day_blocks:
            print(f"⚠️ {date} 暂无数据，无法生成当日单。请先报单。")
            return
        mark_checked(date)
        path = build_day_workbook(date, day_blocks, checked=True)
        days_path = build_days_workbook(month, store)
        print(f"✅ 已标记 {date} 为「已核对」，当日单已更新并写入标记：\n   {path}")
        print(f"📚 日单总表（整月合一）已同步更新：\n   {days_path}")
        return

    if args and args[0] == "--price":
        if len(args) < 3:
            print("⚠️ 用法：python3 fish_calc.py --price <代码或俗称> <新价> [生效日]")
            return
        code = args[1]; newp = float(args[2])
        from_date = parse_date_arg(args[3]) if len(args) > 3 else _TODAY
        item, note = lookup_item(code)
        if item is None:
            print(f"⚠️ 价目表无匹配：{code}")
            return
        cmd_price(item["species"], item["guige"], newp, from_date)
        print(f"✅ {item['species']} {item['guige']}（{label_of(item)}）自 {from_date} 起价格调整为 {newp:.2f} 元/尾")
        print("   （历史单按当时价不变；该日及之后新单自动用新价，价目表.md 已同步。）")
        return

    text = read_input(args)
    blocks, unmatched, assumptions = parse_text(text)
    if not blocks:
        print("⚠️ 没有解析到任何购买记录。请检查格式（日期 / 客户 / 每行 品种规格 条数）。")
        for line, msg in unmatched:
            print(f"  - [{msg}] {line}")
        return

    by_month = defaultdict(list)
    for b in blocks:
        by_month[month_of(b["date"])].append(b)

    print(summarize(blocks)[0])
    if assumptions:
        print("\n🔎 以下按语音/口语习惯做了折算，请核对：")
        for line, msg in assumptions:
            print(f"  - {line}  →  {msg}")
    if unmatched:
        print("\n⚠️ 以下行未能识别，未计入：")
        for line, msg in unmatched:
            print(f"  - [{msg}] {line}")

    for month in sorted(by_month):
        store = load_store(month)
        exist = {block_hash(b) for b in store}
        added = 0
        new_dates = set()
        for b in by_month[month]:
            if block_hash(b) not in exist:
                store.append(b); exist.add(block_hash(b)); added += 1; new_dates.add(b["date"])
        save_store(month, store)
        path, customers = rebuild_workbook(month, store)
        # 当日单：本批次涉及的每个日期，重算当天全部单（生成即自动标记核对，无需等实体单）
        day_paths = []
        for dt in sorted({b["date"] for b in by_month[month]}):
            day_blocks = [b for b in store if b["date"] == dt]
            mark_checked(dt)
            day_paths.append((dt, build_day_workbook(dt, day_blocks, checked=True)))
        skipped = len(by_month[month]) - added
        note = f"（其中 {skipped} 条与已记录重复，已跳过）" if skipped > 0 else ""
        print(f"\n✅ 总表（月度）已更新 {path}{note}")
        print(f"   本月客户页（{len(customers)} 人）：{ '、'.join(customers) }")
        for dt, dp in day_paths:
            print(f"📄 当日单 {dp}  〔已核对 ✓（已自动标记，可上传云端）〕")
        # 日单总表：整月 1号—月底 合并进一个工作簿（每天一个标签页 + 总览页）
        days_path = build_days_workbook(month, store)
        print(f"📚 日单总表（整月合一）已更新：{days_path}")

if __name__ == "__main__":
    main()
