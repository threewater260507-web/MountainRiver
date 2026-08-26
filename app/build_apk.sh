#!/usr/bin/env bash
# 山河水产日单 · 一键构建安卓 APK（基于官方 kivy/buildozer 镜像）
#
# 前置条件：
#   1. 本机已安装 Docker（https://docs.docker.com/get-docker/）
#   2. 本机可正常访问互联网（首次构建会从 Google 拉取 Android SDK/NDK，约 1.2GB）
#
# 用法：
#   cd app
#   ./build_apk.sh
#
# 产物： bin/山河水产日单-1.0-debug.apk
# 安装： 把 apk 拷到手机 → 允许“未知来源”→ 安装；或 adb install bin/*.apk
#
# 说明：镜像以 root 运行会交互式询问，这里用 `yes` 自动应答。
set -euo pipefail

cd "$(dirname "$0")"          # 切到本脚本所在目录（app/）
APP_DIR="$(pwd)"

echo "==> 使用 kivy/buildozer 镜像构建（首次约 15-30 分钟，需下载 SDK/NDK）..."
docker run --rm --entrypoint bash \
  -v "$APP_DIR":/home/user/src \
  -w /home/user/src \
  kivy/buildozer -c "yes | buildozer android debug"

echo
echo "==> 构建完成！APK 位置："
if ls "$APP_DIR"/bin/*.apk >/dev/null 2>&1; then
  ls -lh "$APP_DIR"/bin/*.apk
else
  echo "（未找到 apk，请检查上方构建日志）"
  exit 1
fi
