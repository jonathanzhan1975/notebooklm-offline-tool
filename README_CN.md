# NotebookLM离线工具（NotebookLM Offline Tool）

[English](./README.md) | 简体中文

[![Platform: Windows 10/11](https://img.shields.io/badge/Platform-Windows%2010%2F11-0078D6)](#)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB)](#第-2-步安装-python-310)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](./LICENSE)
[![Tests: 20/20](https://img.shields.io/badge/Tests-20%2F20%20Passing-brightgreen)](#自动化测试与工程文档)

专为 **Windows 10/11** 打造的 **Google NotebookLM 整本批量下载与完全离线化归档工具**（基于开源异步接口库 [`teng-lin/notebooklm-py`](https://github.com/teng-lin/notebooklm-py)）。

不用在网页上一个一个手动点开下载！**NotebookLM离线工具** 可以一次性把整本笔记本的 11 类资产全量抓回本地，自动把报告（Report）和笔记（Note）里内嵌的 `notebooklm.google.com` 网址与交互卡片改写成**本地相对路径**，并生成**100% 离线可浏览、可直接播视频/音频/翻闪卡/做测验的网页门户**和 **Word（`.docx`）文档**。就算断网、换电脑、拷贝到 U 盘或同步到 Google Drive，所有链接依然全部有效。

---

## 为什么做这个工具？

1. **解决官方无法整本打包导出的痛点**：NotebookLM 网页端与 Google Takeout 都不支持一键打包导出单个笔记本的全部 Studio 产物（例如测验 Quizzes 连导出按钮都没有，视频/PPT/闪卡也要逐个点击保存）。
2. **拒绝脆弱的网页 DOM 抓取**：直接通过协议接口批量拉取，不依赖网页渲染与人工点击，轻松应对单本数百到上千个文件。
3. **彻底消除离线“断链”**：自动扫描 Report/Note 中的线上链接、资产 ID、原位嵌入卡片（`node[12]`）及正文中提到的资产标题，统一改写为**本地相对路径**（如 `../04_Videos/xxx.mp4`、`../03_Slides_PPT/xxx.pptx`）。
4. **交互式报告无损解析**：内置 `type=11` 交互式报告富文本 AST 解析器，完整保留 LaTeX 公式、多级列表、短数字列表和原位嵌入卡片，不泄漏原始来源 UUID 或用户 Prompt。
5. **开箱即用的离线交互体验**：自动生成 `00_离线浏览总入口.html`，支持关键词实时搜索、分类筛选、内联视频 `<video>`/音频 `<audio>` 播放、知识图解预览、交互式做题、翻面闪卡、可折叠思维导图，以及零 CDN 依赖的原生 MathML 数学公式渲染。
6. **针对 Windows 深度加固**：控制台强制 UTF-8（告别 GBK 报错）、CSV 采用 `utf-8-sig`（Excel 双击不乱码）、自动清洗非法字符与系统保留名（`CON`/`NUL` 等）、路径截断防超长、`*.part` 原子写入、并发限流、指数退避重试与断点续传。
7. **100% 本地运行，保护隐私**：所有操作均在你自己的 Windows 电脑上完成，凭据与下载文件不会经过任何第三方服务器。

---

## 支持下载与生成的资产类型

| 文件夹 | 内容说明 | 生成文件格式 |
| :--- | :--- | :--- |
| `00_Sources/` | 笔记本全部参考来源清单（网址、标题、ID） | `.json`、`.md` |
| `01_Reports/` | 全部报告与交互式报告 | `.md`（本地化链接）、`.docx`（可 `Ctrl+单击` 打开本地文件 + 嵌入图解 + 原生公式）、`.html`（含内联播放器与交互组件） |
| `02_Notes/` | 手动/保存的笔记 | `.md`、`.docx`、`.html` |
| `03_Slides_PPT/` | PPT 幻灯片 | `.pptx` + `.pdf`（可通过 `--slide-format` 单独指定） |
| `04_Videos/` | 视频概览 / 电影化视频 | `.mp4` |
| `05_Audio/` | 音频播客 | `.m4a` |
| `06_Infographics/` | 知识图解 | `.png` |
| `07_MindMaps/` | 思维导图（含普通与 `type=4, variant=4` 交互式导图） | `.json`、`.md`、可折叠交互 `.html` |
| `08_Quizzes/` | 测验题库 | `.md`、`.json`、交互式做题 `.html` |
| `09_Flashcards/` | 闪卡 | `.md`、`.json`、`.csv`（`utf-8-sig`，可直接导入 Excel / Anki）、翻面交互 `.html` |
| `10_DataTables/` | 数据表格 | `.csv`（`utf-8-sig`） |
| `99_Raw_Metadata/` | 原始 API 元数据、`raw_markdown/` 备份、`interactive_raw/`、下载清单与改写日志 | `.json`、`.md` |

每个笔记本根目录还会生成 3 个总控文件：
- **`00_离线浏览总入口.html`** — 整个笔记本的离线浏览门户（**直接双击即可浏览**）
- **`00_总目录清单.md`** — Markdown 格式全量目录清单
- **`00_下载结果报告.csv`** — 每个文件的下载与生成审计报表（可用 Excel 直接打开核对 `downloaded` / `generated` / `skipped_existing` / `incomplete` / `failed`）

---

## 一步一步使用教程（Windows 零基础指南）

### 第 1 步：下载工具包

**方式 A：直接下载压缩包（推荐大多数用户）**
1. 打开本项目的 [Releases 发布页](https://github.com/jonathanzhan1975/notebooklm-offline-tool/releases)，下载 **`NotebookLM-Offline-Tool-v2.0.1-Windows.zip`**（也可以在仓库首页点绿色按钮 **`Code` -> `Download ZIP`**）。
2. 将压缩包解压到一个**路径较短、硬盘空间充足**的目录（例如 `D:\NotebookLM-Offline-Tool`）。
   > 提示：如果笔记本里包含大量视频，通常需要预留数 GB 到十几 GB 的空间，建议放在 D 盘等非系统盘，不要放在桌面或路径过深的文件夹中。

**方式 B：使用 Git 克隆**
```powershell
git clone https://github.com/jonathanzhan1975/notebooklm-offline-tool.git
cd notebooklm-offline-tool
```

---

### 第 2 步：安装 Python 3.10+

如果电脑已经安装过 Python 3.10 或更高版本，可以跳过这一步。

1. 打开 Windows **PowerShell**，运行以下命令一键安装 Python 3.12：
   ```powershell
   winget install Python.Python.3.12
   ```
   或者前往 [python.org/downloads](https://www.python.org/downloads/) 下载安装程序。**安装界面最下方务必勾选 `Add python.exe to PATH`**，再点击安装。
2. 安装完成后，**关闭并重新打开 PowerShell**，输入以下命令确认安装成功：
   ```powershell
   python --version
   ```

---

### 第 3 步：启动菜单并安装运行依赖

1. 打开刚才解压的文件夹，双击运行 **`Start_NotebookLM.bat`**（或中文名称的 **`一键运行_Windows.bat`**，两者功能完全相同）。
   > 提示：如果 Windows SmartScreen 弹出“Windows 已保护你的电脑”，点击 **`更多信息`** -> **`仍要运行`** 即可（批处理脚本为纯文本，可右键记事本查看源码）。
2. 在弹出的菜单中输入 **`1`** 并按回车，执行 **`[1] 安装 / 更新运行依赖`**，自动安装 `notebooklm-py[browser]`、`python-docx` 和 Playwright Chromium 浏览器组件。
3. 看到提示 **`依赖安装完成！`** 后，按任意键返回主菜单。

*(如果习惯在 PowerShell 中手动安装，也可在项目目录执行)*：
```powershell
pip install -r requirements.txt
playwright install chromium
```

---

### 第 4 步：设置网络代理（如需要）

如果你的网络环境需要通过代理访问 Google：
- **方式 A（推荐）**：直接开启代理软件（如 Clash / v2rayN）的 **TUN 模式**，无需在工具里单独填写代理。
- **方式 B**：在批处理菜单中输入 **`7`** 并按回车，填入本地 HTTP 代理地址（例如 `http://127.0.0.1:7890`）。
- **方式 C（命令行）**：在命令末尾加上 `--proxy http://127.0.0.1:7890`。

---

### 第 5 步：登录 Google 账号（只需登录一次）

1. 在批处理菜单中输入 **`2`** 并按回车，选择 **`[2] 登录 Google 账号`**。
2. 根据提示选择 3 种登录方式之一：
   - **`[1]` 默认浏览器弹窗登录（`notebooklm login`）[推荐]**：会自动弹出内置浏览器窗口，登录你的 Google 账号，直到看到 NotebookLM 首页完全加载出来，再按终端提示回车确认。
   - **`[2]` 使用 Windows 自带 Edge 登录（`notebooklm login --browser msedge`）**
   - **`[3]` 读取本机 Chrome 已登录 Cookie（`notebooklm login --browser-cookies chrome`）**
3. 登录状态会保存在本机，后续使用无需重复登录（直到 Google Cookie 过期）。

---

### 第 6 步：扫描盘点文件数量（`--dry-run`）

1. （可选）如果想修改默认保存路径（默认保存在工具目录下的 `NotebookLM_Downloads`），在菜单选 **`[8]`** 修改本地保存目录。
2. 选 **`[3]`** 查看账号下的全部笔记本列表，确认连接与登录正常。
3. 选 **`[4]`** 运行 **`仅扫描统计文件数量不下载 (--dry-run)`**。工具会列出每类资产的数量，方便你提前确认硬盘空间，不会实际下载文件。

---

### 第 7 步：一键下载并自动离线化

1. 在菜单中选择：
   - **`[5]` 选择单个笔记本一键下载 + 自动离线化链接/HTML/Word**：列出笔记本后输入序号（如 `1`，多个用逗号隔开 `1,2`，或输入 `all`）。
   - **`[6]` 批量下载全部笔记本**：一次性备份账号下的所有笔记本。
2. 下载过程中可以随时按 **`Ctrl+C`** 暂停；下次重新运行会自动跳过已完整下载的文件（**断点续传**），并在补齐文件后自动刷新所有报告中的本地链接与 HTML/Word。
3. 完成后可打开笔记本根目录的 **`00_下载结果报告.csv`** 核对状态；若有极少数因网络波动导致的 `failed`，再跑一次下载即可自动补全。

---

### 第 8 步：开始 100% 离线浏览

1. 在菜单选 **`[9]`** 直接打开输出目录，进入对应的笔记本文件夹（例如 `你的笔记本名称_12345678`）。
2. **直接双击打开 `00_离线浏览总入口.html`**（用 Edge 或 Chrome 打开即可，全程无需联网）：
   - 顶部支持按关键词实时搜索，以及按 **报告 / 笔记 / PPT / 视频 / 音频 / 知识图解 / 思维导图 / 测验 / 闪卡 / 表格 / 来源** 一键筛选。
   - 点开任意报告的离线网页版，文章中所有关联资源链接均已本地化，且文末及原位内嵌了可直接播放的视频/音频播放器、大图预览、可交互测验与翻面闪卡。
3. **习惯用 Word 或 Markdown？** 打开 `01_Reports/` 或 `02_Notes/` 下的 `.docx`（在 Word 中按住 **`Ctrl + 单击`** 链接即可直接调用本机播放器或 PowerPoint 打开本地文件）或 `.md` 文件。
4. **纯离线重建（`[10]` / `--rebuild-offline`）**：如果以后不联网时想重新生成排版或修复离线页面/Word，可在菜单选 **`[10]`** 纯离线重建，无需联网或登录。

---

### 第 9 步（可选）：无损同步到 Google Drive 或拷入移动硬盘

因为所有本地链接、HTML 播放器路径、Word 超链接均使用**相对路径**，把整个笔记本文件夹复制到其他盘符、U 盘或另一台电脑后，双击 `00_离线浏览总入口.html` 依然全部有效。

如需同步到 Google Drive，建议安装官方 **[Google Drive 桌面版（Google Drive for Desktop）](https://www.google.com/drive/download/)** 进行同步，不要用网页端直接拖拽几百个大文件（容易漏传或中断）。

---

## 输出目录结构示例

```text
NotebookLM_Downloads/
└── 笔记本名称_xxxxxxxx/
    ├── 00_离线浏览总入口.html         # 离线浏览总门户（双击即可使用）
    ├── 00_总目录清单.md               # Markdown 总目录
    ├── 00_下载结果报告.csv            # Excel 兼容审计报告（utf-8-sig）
    ├── 00_Sources/                    # 参考来源（.json / .md）
    ├── 01_Reports/                    # 报告（.md / .docx / .html）
    ├── 02_Notes/                      # 笔记（.md / .docx / .html）
    ├── 03_Slides_PPT/                 # 幻灯片（.pptx / .pdf）
    ├── 04_Videos/                     # 视频（.mp4）
    ├── 05_Audio/                      # 音频播客（.m4a）
    ├── 06_Infographics/               # 知识图解（.png）
    ├── 07_MindMaps/                   # 思维导图（.json / .md / .html）
    ├── 08_Quizzes/                    # 测验题库（.md / .json / .html）
    ├── 09_Flashcards/                 # 闪卡（.md / .json / .csv / .html）
    ├── 10_DataTables/                 # 数据表格（.csv）
    └── 99_Raw_Metadata/               # 原始 API 数据、raw_markdown/、interactive_raw/、日志
```

---

## 命令行常用参数速查（PowerShell）

除双击 `.bat` 菜单外，也可以直接在 PowerShell 运行 `notebooklm_win_bulk_download.py`：

| 使用场景 | 命令示例 |
| :--- | :--- |
| 列出账号下所有笔记本 ID | `python notebooklm_win_bulk_download.py --list` |
| 仅扫描盘点不下载 | `python notebooklm_win_bulk_download.py --dry-run --output D:\NotebookLM_Backup` |
| 交互选择笔记本下载 | `python notebooklm_win_bulk_download.py --output D:\NotebookLM_Backup` |
| 指定笔记本 ID 下载 | `python notebooklm_win_bulk_download.py --notebook <笔记本ID> --output D:\NotebookLM_Backup` |
| 带代理批量下载全部笔记本 | `python notebooklm_win_bulk_download.py --all --proxy http://127.0.0.1:7890 --output D:\NotebookLM_Backup` |
| 只下载指定类型（如报告和 PPT） | `python notebooklm_win_bulk_download.py --types report,slides` |
| PPT 只下载 PPTX（不下 PDF） | `python notebooklm_win_bulk_download.py --slide-format pptx` |
| 降低并发数防止限流 | `python notebooklm_win_bulk_download.py --concurrency 2 --retries 5` |
| 关闭自动转 Word（`.docx`） | `python notebooklm_win_bulk_download.py --no-convert-docx` |
| 关闭内嵌链接本地化 | `python notebooklm_win_bulk_download.py --no-rewrite-links` |
| 关闭生成离线 HTML | `python notebooklm_win_bulk_download.py --no-offline-html` |
| 强制覆盖已存在文件 | `python notebooklm_win_bulk_download.py --force` |
| 纯离线重建（无需联网或登录） | `python notebooklm_win_bulk_download.py --rebuild-offline --output D:\NotebookLM_Backup` |
| 指定登录凭据路径 | `python notebooklm_win_bulk_download.py --storage path\to\storage_state.json` |

---

## 常见问题排查

1. **提示未登录或登录态失效**：重新选择菜单 `[2]`（或执行 `python -m notebooklm login`）刷新登录，再重跑下载即可，已下载文件会自动跳过。
2. **下载出现超时或 `429 Too Many Requests`**：稍等几分钟后，在命令行加上 `--concurrency 1` 或 `--concurrency 2` 重跑补齐。
3. **部分早期幻灯片只有 PDF 没有 PPTX**：NotebookLM 早期生成的幻灯片在服务端 `raw_row[16]` 仅提供 PDF 源，工具会自动识别并跳过无意义重试，在审计表中标记为 `not_available`。
4. **提示路径过长**：把工具文件夹和 `--output` 设置在磁盘根目录较短路径下（例如 `D:\NLM_Out`）。
5. **双击 `.bat` 被 SmartScreen 拦截**：点击“更多信息” -> “仍要运行”。

---

## 自动化测试与工程文档

项目内置 20 项标准 `unittest` 自动化测试（覆盖 Windows 路径清洗、AST 交互式报告解析、MathML/OOXML 公式转换、链接本地化改写、`.part` 原子下载、离线重建与端到端流程）：

```powershell
python -m unittest discover -s tests -v
```

完整工程与操作文档：
- [CHANGELOG.md](./CHANGELOG.md) — 版本更新日志（`v1.1.0` ~ `v2.0.1`）
- [Windows完整使用方案.md](./Windows完整使用方案.md) — 完整中文操作手册与 Google Drive 同步说明
- [01_项目背景与用户需求规格说明书_URD.md](./docs/01_项目背景与用户需求规格说明书_URD.md) — 需求规格说明书（URD）
- [02_系统架构与详细设计说明书_SAD.md](./docs/02_系统架构与详细设计说明书_SAD.md) — 系统架构与详细设计（SAD）
- [03_测试方案与测试结果报告_TestReport.md](./docs/03_测试方案与测试结果报告_TestReport.md) — 测试方案与测试结果报告

---

## 免责声明与开源协议

- 本项目基于开源项目 [`teng-lin/notebooklm-py`](https://github.com/teng-lin/notebooklm-py) 与 [`python-docx`](https://python-docx.readthedocs.io/) 构建。
- 本工具为非官方社区开源工具，与 Google 无任何关联。请遵守 Google 服务条款，仅备份归档你自己拥有或有权访问的笔记本内容。
- 本项目采用 [MIT License](./LICENSE) 开源。
