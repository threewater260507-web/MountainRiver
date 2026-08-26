#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
本地持久化（不联网）：价格、客户、历史日单 存为 App 私有目录下的 JSON。

首次启动用 core 的种子值初始化；之后以本地 JSON 为准，支持用户在 App 内随意改。
"""
import os
import json

import core

BASE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
os.makedirs(BASE_DIR, exist_ok=True)

PRICES_FILE = os.path.join(BASE_DIR, "prices.json")
CUSTOMERS_FILE = os.path.join(BASE_DIR, "customers.json")
HISTORY_FILE = os.path.join(BASE_DIR, "history.json")


# ===================== 价格 =====================
def load_prices():
    """加载价格表；不存在则用种子价初始化并写回。返回 {species:{guige:[{from,price}]}}"""
    if not os.path.exists(PRICES_FILE):
        save_prices(core._seed_prices())
    with open(PRICES_FILE, encoding="utf-8") as f:
        return json.load(f)

def save_prices(prices):
    with open(PRICES_FILE, "w", encoding="utf-8") as f:
        json.dump(prices, f, ensure_ascii=False, indent=2)

def set_price(species, guige, price, from_date=None):
    """设置某规格的生效价（追加一条生效记录）。from_date 缺省用当前日期。"""
    prices = load_prices()
    if from_date is None:
        from_date = __import__("datetime").date.today().strftime("%Y-%m-%d")
    prices.setdefault(species, {}).setdefault(guige, [])
    # 若当天已有一条，则覆盖；否则追加
    recs = prices[species][guige]
    for r in recs:
        if r["from"] == from_date:
            r["price"] = round(float(price), 2)
            break
    else:
        recs.append({"from": from_date, "price": round(float(price), 2)})
    save_prices(prices)
    return prices


# ===================== 客户 =====================
def load_customers():
    """返回 (alias_dict, fix_dict, list_set)。不存在则用种子初始化。"""
    if not os.path.exists(CUSTOMERS_FILE):
        save_customers(dict(core.SEED_CUST_ALIAS), dict(core.SEED_CUST_FIX), list(core.SEED_CUST_LIST))
    with open(CUSTOMERS_FILE, encoding="utf-8") as f:
        d = json.load(f)
    return d.get("aliases", {}), d.get("fixes", {}), d.get("list", [])

def save_customers(alias, fix, lst):
    with open(CUSTOMERS_FILE, "w", encoding="utf-8") as f:
        json.dump({"aliases": alias, "fixes": fix, "list": list(lst)},
                  f, ensure_ascii=False, indent=2)

def add_customer(standard, aliases=None, fixes=None):
    """新增/更新一个标准客户，可带别名(别称)与错别字(→standard 的映射)。
    返回更新后的 (alias, fix, lst)。"""
    alias, fix, lst = load_customers()
    lst = list(lst)
    if standard and standard not in lst:
        lst.append(standard)
    for a in (aliases or []):
        a = (a or "").strip()
        if a:
            alias[a] = standard
    for fx in (fixes or []):
        fx = (fx or "").strip()
        if fx and fx != standard:
            fix[fx] = standard
    save_customers(alias, fix, lst)
    return alias, fix, lst


# ===================== 历史日单 =====================
def load_history():
    if not os.path.exists(HISTORY_FILE):
        return []
    with open(HISTORY_FILE, encoding="utf-8") as f:
        return json.load(f)

def append_history(model):
    hist = load_history()
    # 同日覆盖：保留最新一次生成的该日单
    hist = [h for h in hist if h.get("date") != model.get("date")]
    hist.append(model)
    hist.sort(key=lambda h: h.get("date", ""))
    with open(HISTORY_FILE, "w", encoding="utf-8") as f:
        json.dump(hist, f, ensure_ascii=False, indent=2)
    return hist


if __name__ == "__main__":
    # 自检：初始化并回显
    p = load_prices()
    a, f, l = load_customers()
    print("价格品种数:", len(p))
    print("客户数:", len(l))
    print("别名数:", len(a), "错别字数:", len(f))
