# 山河水产 · 日单生成器（安卓 App）

基于桌面版 `fish_calc.py` 工作流的水产日单工具。**纯本地、不联网**：贴源数据 → 自动解析 → 屏幕显示当日单表格，方便照着抄到实体货款单上。

## 功能

- **录入**：文本框粘贴源数据（支持「客户名独立成行 + 规格:数量」自然格式，也支持「客户：规格 数量」紧凑格式；不写日期默认用今天）
- **日单**：自动解析、纠错（错别字/别名/语音口误）、算价（含程劲/程滔优惠、单项取整 ≥0.8 进 1），屏幕显示当日单表格
- **客户管理**：自定义加客户（标准名 + 别名/别称 + 错别字映射）
- **价格管理**：随意改各品种规格单价（按生效日，支持行情波动）
- **本地存储**：价格、客户、历史日单存于本目录 `data/`，不联网

> 砍掉的部分（相比桌面版）：月度单、日单总表、网盘上传、核对盖章流程、导出文件。

## 目录结构

```
app/
  main.py            # 入口
  core.py            # 算账逻辑（解析/价格/客户/取整/日单模型），与桌面版同源
  storage.py         # 本地 JSON 持久化
  screens/           # 三屏：录入 / 日单 / 管理
  ui/common.py       # 中文字体组件
  fonts/NotoSansSC-Regular.ttf   # 开源中文字体（必带，否则方块）
  data/              # 运行时生成：prices.json / customers.json / history.json
  buildozer.spec     # 安卓打包配置
  requirements.txt
```

## 桌面调试

```bash
pip install -r requirements.txt
python main.py
```

## 打包成安卓 APK

> Kivy 构建需要 Android SDK/NDK，首次会从 Google 拉取约 1.2GB 并在本机编译 Python/Kivy，**耗时 15–30 分钟**。构建环境必须有正常互联网访问（能连 `dl.google.com` 与 `github.com`）。
>
> ⚠️ **为什么不在当前沙箱里直接出包**：本工作环境出口网络限制，无法访问 `dl.google.com`（SDK/NDK）、`github.com`（python-for-android 源码）与 `maven.google.com`（AndroidX 依赖），实测构建在第一步 `git clone python-for-android` 即因 TLS 被阻断而失败。因此 APK 需在你自己的机器或 GitHub Actions 上构建——下面两条路线都已配好，照做即可。

### 方式一（推荐，最省事）：本机 Docker 一键构建

只需装好 Docker，无需装 Android SDK/Java/Python-for-android。仓库已附 `build_apk.sh`：

```bash
cd app
chmod +x build_apk.sh
./build_apk.sh                 # 首次自动拉 kivy/buildozer 镜像并构建
```

产物：`app/bin/山河水产日单-1.0-debug.apk`。装到手机：`adb install bin/*.apk`，或把 apk 拷到手机允许“未知来源”后安装。

### 方式二（零本机安装）：GitHub Actions 云构建

仓库已含 `.github/workflows/build-apk.yml`。把代码推到 GitHub 后：

1. 仓库 → **Actions** → 选 **Build Android APK** → **Run workflow**；
2. 跑完后在 **Artifacts** 下载 `shanshuihuichan-apk`（里面是 apk）。

GitHub 的 runner 有正常网络，可正常拉取 SDK/NDK。

### 方式三（可选）：本机直接 Buildozer

```bash
pip install buildozer
# 首次需装系统依赖（Ubuntu/Debian 示例）：
# sudo apt update && sudo apt install -y git zip unzip openjdk-17-jdk python3-pip \
#   autoconf libtool pkg-config zlib1g-dev libncurses5-dev libncursesw5-dev \
#   libsdl2-dev libsdl2-image-dev libsdl2-mixer-dev libsdl2-ttf-dev libgl1-mesa-dev \
#   libgles2-mesa-dev libgstreamer1.0-dev
cd app
buildozer android debug        # 产物：bin/*.apk
```

## 备注

- 算账逻辑 `core.py` 与桌面 `fish_calc.py` 同源，已用 8/19 真实数据逐客户金额比对一致（合计 4679）。
- 中文字体取自 Noto Sans CJK SC（SIL OFL 开源），从系统 TTC 提取为独立 ttf。
- 若想缩小 APK，可对 `fonts/NotoSansSC-Regular.ttf` 做子集化（仅保留常用汉字）。
