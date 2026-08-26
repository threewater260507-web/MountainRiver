#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""山河水产 · 日单生成器（安卓 App 入口）。

用法：
  桌面调试：  python main.py
  打包安卓：  buildozer android debug   （见 README.md）

数据：价格 / 客户 / 历史存于本目录 data/（首次启动用 core 种子值初始化）。
"""
import os

from kivy.app import App
from kivy.uix.screenmanager import ScreenManager

import core
import storage
from screens.input_screen import InputScreen
from screens.day_screen import DayScreen
from screens.manage_screen import ManageScreen


class DayApp(App):
    def build(self):
        # 初始化数据：首次用种子值写入本地 JSON，之后以 JSON 为准
        core.init_prices(storage.load_prices())
        core.init_customers(*storage.load_customers())

        sm = ScreenManager()
        sm.add_widget(InputScreen(name="input"))
        sm.add_widget(DayScreen(name="day"))
        sm.add_widget(ManageScreen(name="manage"))
        return sm


if __name__ == "__main__":
    DayApp().run()
