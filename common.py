#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""共享：中文字体路径 + 中文 Label/Button/TextInput（避免 Kivy 默认无中文字体显示方块）。"""
import os

APP_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FONT = os.path.join(APP_DIR, "fonts", "NotoSansSC-Regular.ttf")

from kivy.uix.label import Label
from kivy.uix.button import Button
from kivy.uix.textinput import TextInput
from kivy.graphics import Color, Rectangle


class CL(Label):
    def __init__(self, *args, **kw):
        kw.setdefault("font_name", FONT)
        kw.setdefault("font_size", 15)
        if args:
            kw["text"] = args[0]
        super().__init__(**kw)


class CB(Button):
    def __init__(self, *args, **kw):
        kw.setdefault("font_name", FONT)
        kw.setdefault("font_size", 16)
        if args:
            kw["text"] = args[0]
        super().__init__(**kw)


class CT(TextInput):
    def __init__(self, *args, **kw):
        kw.setdefault("font_name", FONT)
        kw.setdefault("font_size", 15)
        if args:
            kw["text"] = args[0]
        super().__init__(**kw)


def with_bg(widget, color):
    """给 widget 加纯色背景（随布局自适应尺寸）。"""
    with widget.canvas.before:
        Color(*color)
        rect = Rectangle(pos=widget.pos, size=widget.size)
    widget.bind(pos=lambda *_: setattr(rect, "pos", widget.pos))
    widget.bind(size=lambda *_: setattr(rect, "size", widget.size))
