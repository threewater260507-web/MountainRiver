[app]

# (str) 应用标题（手机上显示的名字）
title = 山河水产日单

# (str) 包名（小写，无空格）
package.name = shanshuihuichan

# (str) 包域名（反向域名，随意但需唯一）
package.domain = org.shanshui

# (str) 源码目录（. = 本文件所在目录）
source.dir = .

# (list) 需要打包进 APK 的扩展名
source.include_exts = py,png,jpg,kv,ttf,json,md

# (list) 排除的扩展名
source.exclude_exts = pyc,pyo,log,bak

# (list) 排除的目录
source.exclude_dirs = tests,bin,build,.buildozer,__pycache__

# (str) 版本
version = 1.0

# (list) 依赖（python3 + kivy 即可，纯本地、不联网）
requirements = python3,kivy

# (str) 屏幕方向：portrait 竖屏（适合单手记账）
orientation = portrait

# (bool) 全屏（0 = 显示状态栏）
fullscreen = 0

# (list) 安卓权限：本 App 纯本地、不联网、不访问存储，故留空
android.permissions =

# (bool) 自动接受 Android SDK 许可（必须放在 [app] 段，否则不生效，会卡在 y/n 提问）
android.accept_sdk_license = True

# (int) 目标/最低 API（android.sdk 已废弃，buildozer 按 api 自动选 SDK）
android.api = 33
android.minapi = 21
android.ndk = 25b

# (str) 应用图标（可选，png 144x144；没有则注释掉用默认）
# android.icon.filename = data/icon.png

# (str) 启动图（可选）
# android.presplash.filename = data/presplash.png

[buildozer]

# (str) 日志输出级别（1=INFO，避免日志过大被 GitHub 截断）
log_level = 1
