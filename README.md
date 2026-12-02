# 2026 个人训练计划 · 日历订阅 + 极简训记 + Excel 自动追踪

> **零后端 · 单仓库闭环**：GitHub Pages 托管日历订阅源与移动端训记网页，练完一键复制纯文本记录，回到电脑双击脚本自动备份并写入 Excel 追踪表与三大项折线图。

---

## 1. 整体工作流

```text
[generate_ics.py] ──▶ training.ics ──▶ 三端日历订阅（手机 / 电脑 / 企业微信）
                                           │ 11:30 提醒准备训练
[tracker.html]（手机浏览器打开，可加主屏幕当 App）
   ├── 查看今日动作顺序、目标组次、发力注意点、热身/拉伸速查
   ├── 录入每组负重与次数（支持 +DROP 递减组、SWAP 替代动作、草稿自动保存）
   └── 点击 COPY LOG ──▶ 输出标准纯文本 (# WORKOUT_LOG v1) 到剪贴板
                                           │
[sync_clipboard.py / 同步剪贴板到表格.bat] ◄──┘
   └── 校验协议 → 自动备份原表到 backup/ → 写入 4-Sheet 追踪表并更新三大项趋势图
```

---

## 2. 核心特性

- **动态日历订阅**：改一次 `generate_ics.py` 重新上传 `training.ics`，所有已订阅设备自动拉取更新，无需重新导入。
- **Nothing Design 极简暗黑 UI**：OLED 纯黑高对比界面，单文件零构建依赖，手机端加到桌面即可当作独立 App 使用。
- **彻底支持变重量、变组数与递减组**：
  - Excel 采用 **「汇总主表 + 明细详表」** 分离架构，同一动作每组不同重量、临时加减组都能完整记录。
  - **纯数字负重编码**：正数 = 外加负重（kg），`0` = 自重，负数 = 助力（如 `-26` 表示助力 26kg，统计吨位时自动记为 `0` 不产生负容量）。
  - **同组递减分段（`+`）**：如 `10x10+6x8`，详表拆成 `4.1`、`4.2` 精确算吨位，汇总表按主组号去重保证有效组数准确。
- **安全防误写**：同步脚本写前必做校验（协议头/动作字典/数值边界），全部通过后先生成时间戳备份再原子落盘，失败时原表零修改。

---

## 3. 同事快速拷贝与部署自己的版本（5 步上手）

### 第 1 步：拷贝本仓库到你自己的 GitHub
1. 点击右上角 **Fork**（或新建一个 **Public** 仓库，将本仓库文件下载后上传进去；注意免费版 GitHub Pages 需要仓库为 `Public`）。
2. 如果你本地也需要用 Excel 自动同步脚本，把仓库克隆或下载到本地电脑（Windows 需安装 Python 3.10+）。

---

### 第 2 步：按你的作息与课表修改 3 处配置

1. **修改日历排期（`generate_ics.py`）**：
   打开 `generate_ics.py`，按需修改顶部参数与 `DAYS` 课表内容：
   - `START_DATE`：你的第 1 天训练日期（如 `datetime(2026, 12, 1)`）
   - `CYCLES`：生成多少个循环（默认 `21` 个 4 天循环 = 12 周）
   - `WORKOUT_START_HOUR` / `WORKOUT_START_MIN` / `WORKOUT_DURATION_MIN`：每天训练时间窗口与时长
   - `REMINDER_MINUTES`：提前多少分钟提醒（默认 `30`）
   - `DAYS`：每个循环日（包含休息日占位 `None`）的标题与热身/训练/拉伸说明

   修改后运行生成新的 `.ics`：
   ```bash
   python generate_ics.py
   ```

2. **修改训记网页课表（`tracker.html`）**：
   打开 `tracker.html`，找到脚本里的 `PLAN` 对象，修改每个训练日（`Day1` / `Day2` / `Day3`）的动作名称、默认组数 `sets`、目标参考 `target`、发力提示 `cue` 以及热身拉伸文本 `prep`（`options` 数组里放 2 个元素即可启用 `SWAP` 二选一按钮）。

3. **同步修改动作字典（`sync_clipboard.py`）**：
   如果你在 `tracker.html` 里新增或改了动作名称，务必把对应动作名及归属 `(训练日, 部位)` 加入 `sync_clipboard.py` 的 `P0_EXERCISES` 字典（若三大项名称有变，同步修改 `BIG3_EXERCISES`）。

---

### 第 3 步：开启 GitHub Pages 上线
1. 将改好的 `training.ics`、`index.html`、`tracker.html` 等文件提交推送到你的仓库 `main` 分支。
2. 进入仓库 **Settings → Pages**：
   - **Source**：选择 `Deploy from a branch`
   - **Branch**：选择 `main`，文件夹保持 `/ (root)`，点击 **Save**
3. 等待约 1 分钟刷新页面，即可获得你的专属地址：
   - **引导主页**：`https://<你的用户名>.github.io/<你的仓库名>/`
   - **手机训记页**：`https://<你的用户名>.github.io/<你的仓库名>/tracker.html`
   - **日历订阅源**：`https://<你的用户名>.github.io/<你的仓库名>/training.ics`

---

### 第 4 步：各端订阅训练日历
- **iPhone / Mac**：Safari 打开你的引导主页，点击「一键订阅」即可（开启 iCloud 同步后 Mac 自动同步）。
- **企业微信**（企业微信仅支持添加邮箱日历账户时）：
  - *方案 A（推荐）*：先在 **Outlook.com** 或 **QQ 邮箱**网页版日历中通过 URL 订阅你的 `training.ics`，然后在企业微信「日历 → 添加邮箱日历账户」绑定该邮箱即可三端同步。
  - *方案 B*：手机系统日历订阅后，在手机企业微信「日历 → 设置」中开启同步手机系统日历。
- **Windows / Outlook / 安卓**：在日历中选择「添加日历 → 从网络 / 通过 URL 订阅」，粘贴 `training.ics` 链接。

---

### 第 5 步：本地初始化追踪表并日常同步（Windows）
1. 安装 Python 依赖：
   ```bash
   pip install openpyxl
   ```
2. 初始化空白追踪表（首次运行一次，生成 `训练追踪_2026_12月版.xlsx`）：
   ```bash
   python init_workbook.py
   ```
3. **日常使用循环**：
   - 在手机或电脑打开你的 `tracker.html` 记录每组数据 → 点击 **COPY LOG**（若跨设备可用微信/备忘录把文本复制到电脑剪贴板）。
   - 回到电脑双击 **`同步剪贴板到表格.bat`**（或在终端运行 `python sync_clipboard.py`），脚本会自动在 `backup/` 备份并更新 Excel 的 4 张工作表（`每日动作汇总`、`三大项趋势`、`训练明细`、`使用说明`）。

---

## 4. 纯文本剪贴板协议（`# WORKOUT_LOG v1`）

```text
# WORKOUT_LOG v1
DATE: 2026-12-01
DAY: Day1
- 高位下拉 | 37.5x12, 37.5x11, 37.5x10, 37.5x10
- 宽距划船 | 37.5x12, 37.5x12, 40x10, 40x10
- 哑铃侧平举 | 10x12, 10x12, 10x12, 10x10+6x8
- 助力双杠臂屈伸 | -26x12, -26x10
- 负重卷腹 | 0x20, 0x20
```

- 常用命令参数：
  - `python sync_clipboard.py --file log.txt`：从文件读取而非剪贴板
  - `python sync_clipboard.py --force`：跳过同日期覆写时的交互确认

---

## 5. 仓库文件清单

| 文件 | 用途 |
| :--- | :--- |
| `index.html` | 引导主页（含训记跳转与日历订阅链接） |
| `tracker.html` | 移动端/桌面端训记网页（Nothing Design 风格） |
| `generate_ics.py` | 根据课表生成 `training.ics` 日历订阅文件 |
| `training.ics` | 已生成的 iCalendar 订阅源 |
| `init_workbook.py` | 初始化 4-Sheet 暗黑风格 Excel 工作簿与三大项双折线图 |
| `sync_clipboard.py` | 读取剪贴板 `# WORKOUT_LOG v1` 并原子备份写入 Excel |
| `同步剪贴板到表格.bat` | Windows 一键双击同步脚本 |
| `test_p0.py` / `test_p1.py` | 自动化正反验收测试脚本 |
| `manifest.json` & 图标文件 | PWA 主屏幕图标与多尺寸 favicon（由矢量 `favicon.svg` 经 `resvg` 渲染） |
