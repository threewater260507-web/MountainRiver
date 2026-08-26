#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""管理屏：自定义加客户（标准名 + 别名/错别字）、随意改鱼价（按生效日）。"""
import datetime

from kivy.uix.screenmanager import Screen
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.gridlayout import GridLayout
from kivy.uix.scrollview import ScrollView

import core
import storage
import ui.common as U


class ManageScreen(Screen):
    def __init__(self, **kw):
        super().__init__(**kw)
        root = BoxLayout(orientation="vertical", padding=10, spacing=8)

        top = BoxLayout(size_hint_y=None, height=46, spacing=10)
        top.add_widget(U.CB("客户管理", on_press=lambda *_: self.show("customer"),
                            background_color=(0.2, 0.4, 0.5, 1)))
        top.add_widget(U.CB("价格管理", on_press=lambda *_: self.show("price"),
                            background_color=(0.2, 0.4, 0.5, 1)))
        top.add_widget(U.CB("← 返回录入", on_press=lambda *_: setattr(self.manager, "current", "input"),
                            background_color=(0.3, 0.3, 0.35, 1)))
        root.add_widget(top)

        self.body = BoxLayout(orientation="vertical")
        root.add_widget(self.body)
        self.add_widget(root)

        self._build_customer()
        self._build_price()
        self.show("customer")

    # ---------------- 切换面板 ----------------
    def show(self, which):
        self.body.clear_widgets()
        if which == "customer":
            self.refresh_customer()
            self.body.add_widget(self.customer_panel)
        else:
            self.refresh_price()
            self.body.add_widget(self.price_panel)

    # ---------------- 客户管理 ----------------
    def _build_customer(self):
        p = BoxLayout(orientation="vertical", spacing=8, padding=6)
        p.add_widget(U.CL("新增 / 修改客户", font_size=16, bold=True, size_hint_y=None, height=28))

        form = GridLayout(cols=2, size_hint_y=None, height=150, spacing=6)
        self.cust_standard = U.CT(hint_text="标准客户名（必填）")
        self.cust_alias = U.CT(hint_text="别名/别称，逗号分隔（可选）")
        self.cust_fix = U.CT(hint_text="错别字→此名，逗号分隔（可选）")
        form.add_widget(U.CL("标准名：", size_hint_y=None, height=44))
        form.add_widget(self.cust_standard)
        form.add_widget(U.CL("别名：", size_hint_y=None, height=44))
        form.add_widget(self.cust_alias)
        form.add_widget(U.CL("错别字：", size_hint_y=None, height=44))
        form.add_widget(self.cust_fix)
        p.add_widget(form)

        p.add_widget(U.CB("添加 / 更新客户", on_press=self.add_customer, size_hint_y=None, height=46,
                          background_color=(0.2, 0.5, 0.3, 1)))
        self.customer_msg = U.CL("", size_hint_y=None, height=28, color=(0.2, 0.5, 0.2, 1))
        p.add_widget(self.customer_msg)

        p.add_widget(U.CL("现有客户：", font_size=14, bold=True, size_hint_y=None, height=26))
        self.customer_list = GridLayout(cols=1, size_hint_y=None, spacing=3, padding=4)
        self.customer_list.bind(minimum_height=self.customer_list.setter("height"))
        sv = ScrollView()
        sv.add_widget(self.customer_list)
        p.add_widget(sv)

        self.customer_panel = p

    def refresh_customer(self):
        a, f, l = storage.load_customers()
        self.customer_list.clear_widgets()
        for name in sorted(l):
            aliases = [k for k, v in a.items() if v == name]
            fixes = [k for k, v in f.items() if v == name]
            info = name
            if aliases:
                info += f"  (别名:{','.join(aliases)})"
            if fixes:
                info += f"  (错别字:{','.join(fixes)})"
            self.customer_list.add_widget(U.CL(info, size_hint_y=None, height=30, font_size=14))

    def add_customer(self, *_):
        std = self.cust_standard.text.strip()
        if not std:
            self.customer_msg.text = "标准名不能为空"
            self.customer_msg.color = (0.8, 0, 0, 1)
            return
        aliases = [x.strip() for x in self.cust_alias.text.split(",") if x.strip()]
        fixes = [x.strip() for x in self.cust_fix.text.split(",") if x.strip()]
        storage.add_customer(std, aliases, fixes)
        core.init_customers(*storage.load_customers())
        self.customer_msg.text = f"已保存：{std}"
        self.customer_msg.color = (0.2, 0.5, 0.2, 1)
        self.cust_standard.text = self.cust_alias.text = self.cust_fix.text = ""
        self.refresh_customer()

    # ---------------- 价格管理 ----------------
    def _build_price(self):
        p = BoxLayout(orientation="vertical", spacing=8, padding=6)
        p.add_widget(U.CL("鱼价管理（修改后即时生效）", font_size=16, bold=True, size_hint_y=None, height=28))

        header = GridLayout(cols=3, size_hint_y=None, height=26, spacing=4)
        for h in ["品种", "规格", "单价(元/尾)"]:
            header.add_widget(U.CL(h, bold=True, size_hint_y=None, height=26))
        p.add_widget(header)

        self.price_grid = GridLayout(cols=3, size_hint_y=None, spacing=4, padding=4)
        self.price_grid.bind(minimum_height=self.price_grid.setter("height"))
        sv = ScrollView()
        sv.add_widget(self.price_grid)
        p.add_widget(sv)

        p.add_widget(U.CB("保存价格", on_press=self.save_price, size_hint_y=None, height=46,
                          background_color=(0.2, 0.5, 0.3, 1)))
        self.price_msg = U.CL("", size_hint_y=None, height=28, color=(0.2, 0.5, 0.2, 1))
        p.add_widget(self.price_msg)

        self.price_panel = p
        self.price_inputs = {}

    def refresh_price(self):
        self.price_grid.clear_widgets()
        self.price_inputs.clear()
        today = datetime.date.today().strftime("%Y-%m-%d")
        prices = storage.load_prices()
        for sp in prices:
            for gu in prices[sp]:
                cur = core.price_on(sp, gu, today)
                row = GridLayout(cols=3, size_hint_y=None, height=30, spacing=4)
                row.add_widget(U.CL(sp, size_hint_y=None, height=30, font_size=13))
                row.add_widget(U.CL(gu, size_hint_y=None, height=30, font_size=13))
                ct = U.CT(text=core.fmt_money(cur), multiline=False, size_hint_y=None, height=30, write_tab=False)
                row.add_widget(ct)
                self.price_grid.add_widget(row)
                self.price_inputs[(sp, gu)] = ct

    def save_price(self, *_):
        ok = 0
        for (sp, gu), ct in self.price_inputs.items():
            try:
                v = float(ct.text)
            except ValueError:
                self.price_msg.text = f"「{sp} {gu}」价格不是数字，已跳过"
                self.price_msg.color = (0.8, 0, 0, 1)
                continue
            storage.set_price(sp, gu, v)
            ok += 1
        core.init_prices(storage.load_prices())
        self.price_msg.text = f"已保存 {ok} 条价格"
        self.price_msg.color = (0.2, 0.5, 0.2, 1)
