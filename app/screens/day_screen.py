#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""日单屏：把生成的日单模型渲染成可滚动表格（复刻桌面当日单样式）。"""
from kivy.uix.screenmanager import Screen
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.gridlayout import GridLayout
from kivy.uix.scrollview import ScrollView

import core
import ui.common as U


def _row(values, height=26, bold=False, color=None, bg=None):
    """4 列一行（品名 / 单价 / 小计 / 取整说明）。"""
    g = GridLayout(cols=4, size_hint_y=None, height=height, spacing=2)
    for i, v in enumerate(values):
        kw = {"text": str(v), "size_hint_y": None, "height": height,
              "halign": "left" if i == 0 else "right", "valign": "middle",
              "padding": (6, 2)}
        if bold:
            kw["bold"] = True
        if color:
            kw["color"] = color
        lbl = U.CL(**kw)
        if bg:
            from kivy.graphics import Color, Rectangle
            lbl.canvas.before.add(Color(*bg))
            lbl.canvas.before.add(Rectangle(pos=lbl.pos, size=lbl.size))
        g.add_widget(lbl)
    return g


class DayScreen(Screen):
    def __init__(self, **kw):
        super().__init__(**kw)
        root = BoxLayout(orientation="vertical", padding=10, spacing=8)

        top = BoxLayout(size_hint_y=None, height=46, spacing=10)
        top.add_widget(U.CB("← 返回录入", on_press=lambda *_: setattr(self.manager, "current", "input"),
                            background_color=(0.3, 0.3, 0.35, 1)))
        self.title_lbl = U.CL("", font_size=18, bold=True, color=(0.12, 0.31, 0.47, 1))
        top.add_widget(self.title_lbl)
        root.add_widget(top)

        self.content = GridLayout(cols=1, size_hint_y=None, padding=6, spacing=12)
        self.content.bind(minimum_height=self.content.setter("height"))

        sv = ScrollView()
        sv.add_widget(self.content)
        root.add_widget(sv)

        self.add_widget(root)

    def show_models(self, models):
        self.content.clear_widgets()
        if not models:
            self.title_lbl.text = "无日单"
            return
        if len(models) == 1:
            self.title_lbl.text = f"山河水产当日单 · {models[0]['date_label']}"
        else:
            self.title_lbl.text = f"共 {len(models)} 个日单"

        for m in models:
            self._render_day(m)

    def _render_day(self, m):
        # 当日标题
        self.content.add_widget(U.CL(f"山河水产当日单 · {m['date_label']}", font_size=17, bold=True,
                                     size_hint_y=None, height=34, color=(0.12, 0.31, 0.47, 1)))
        self.content.add_widget(U.CL(f"共 {len(m['customers'])} 位客户（按报单顺序）", font_size=13,
                                     size_hint_y=None, height=22, color=(0.4, 0.4, 0.4, 1)))

        for c in m["customers"]:
            block = BoxLayout(orientation="vertical", size_hint_y=None, padding=6, spacing=4)
            block.bind(minimum_height=block.setter("height"))

            # 客户标题（蓝底）
            title = U.CL(f"客户：{c['name']}", font_size=15, bold=True, size_hint_y=None, height=32,
                         color=(1, 1, 1, 1))
            U.with_bg(title, (0.12, 0.31, 0.47, 1))
            block.add_widget(title)

            # 表头
            block.add_widget(_row(["品名(俗称/条数)", "单价(元/尾)", "小计(元)", "取整说明(原始)"],
                                  height=26, bold=True, color=(0.2, 0.2, 0.2, 1)))

            # 明细
            for r in c["rows"]:
                block.add_widget(_row([
                    r["label"],
                    core.fmt_money(r["price"]),
                    str(r["subtotal"]),
                    r["note"],
                ], height=26))

            # 客户小计（红字加粗）
            block.add_widget(_row([
                f"共{c['total_qty']}条", "", core.fmt_money(c["subtotal"]), c["note_raw"]
            ], height=28, bold=True, color=(0.8, 0, 0, 1)))

            self.content.add_widget(block)

        # 当日总计
        self.content.add_widget(_row([
            f"当日总计（{m['date_label']}）", "", core.fmt_money(m["grand_total"]), m["grand_note"]
        ], height=32, bold=True, color=(0.8, 0, 0, 1)))
        # 分隔
        self.content.add_widget(U.CL("", size_hint_y=None, height=6))
