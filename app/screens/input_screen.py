#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""录入屏：粘贴源数据 → 生成日单。"""
import datetime
import re

from kivy.uix.screenmanager import Screen
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.scrollview import ScrollView

import core
import storage
import ui.common as U


class InputScreen(Screen):
    def __init__(self, **kw):
        super().__init__(**kw)
        root = BoxLayout(orientation="vertical", padding=12, spacing=10)

        root.add_widget(U.CL("山河水产 · 日单生成器", font_size=22, size_hint_y=None, height=40,
                             bold=True, color=(0.12, 0.31, 0.47, 1)))

        hint = ("格式示例（客户名独立成行；规格:数量，每行一条）：\n"
                "2026-08-19\n郑增茂\n·10花：60条\n·4草：20条\n"
                "也可「客户：规格 数量」紧凑写法。不写日期默认用今天。")
        root.add_widget(U.CL(hint, font_size=13, size_hint_y=None, height=84,
                             color=(0.4, 0.4, 0.4, 1), text_size=(None, None)))

        self.ti = U.CT(hint_text="在此粘贴源数据…", multiline=True, size_hint_y=0.62)
        root.add_widget(self.ti)

        self.info = U.CL("", font_size=13, size_hint_y=None, height=70,
                        color=(0.7, 0.2, 0.2, 1), text_size=(None, None))
        root.add_widget(self.info)

        btn_row = BoxLayout(size_hint_y=None, height=50, spacing=10)
        btn_row.add_widget(U.CB("生成日单", on_press=self.generate, background_color=(0.2, 0.5, 0.3, 1)))
        btn_row.add_widget(U.CB("客户/价格管理", on_press=lambda *_: setattr(self.manager, "current", "manage")))
        btn_row.add_widget(U.CB("清空", on_press=self.clear, background_color=(0.6, 0.3, 0.3, 1)))
        root.add_widget(btn_row)

        self.add_widget(root)

    def clear(self, *_):
        self.ti.text = ""
        self.info.text = ""

    def generate(self, *_):
        text = self.ti.text
        if not text.strip():
            self.info.text = "请先粘贴源数据。"
            return

        # 无日期时默认今天（方便随手记账）
        if not (core.DATE_RE.search(text) or core.CHN_DATE_RE.search(text)):
            today = datetime.date.today().strftime("%Y-%m-%d")
            text = today + "\n" + text

        blocks, unmatched, assumptions = core.parse_text(text)
        if not blocks:
            self.info.text = "没有解析到任何客户块。请检查格式（客户名 / 每行 规格:数量）。"
            return

        models = core.build_day_models(blocks)
        for m in models:
            storage.append_history(m)

        day_screen = self.manager.get_screen("day")
        day_screen.show_models(models)
        self.manager.current = "day"

        lines = [f"解析 {len(blocks)} 个客户块，生成 {len(models)} 个日单。"]
        if unmatched:
            lines.append(f"⚠ 未识别 {len(unmatched)} 行（已忽略，不影响已识别部分）：")
            for ln, why in unmatched[:10]:
                lines.append(f"   · {ln} —— {why}")
        if assumptions:
            lines.append("提示：")
            for a in assumptions[:10]:
                if isinstance(a, tuple):
                    lines.append(f"   · {a[1]}")
                else:
                    lines.append(f"   · {a}")
        self.info.text = "\n".join(lines)
