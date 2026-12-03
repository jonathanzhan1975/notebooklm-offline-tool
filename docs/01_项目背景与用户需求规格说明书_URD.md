# 01. 项目背景与用户需求规格说明书（URD）

**文档版本**：v1.0  
**适用软件**：NotebookLM Windows 批量下载与完全离线化归档工具（`notebooklm_win_bulk_download.py`）  

---

## 1. 项目背景与痛点分析（为什么开发本软件）

Google NotebookLM（Gemini Notebook）在知识研究与学习场景下会产出极高密度的 Studio 资产，单一笔记本内往往累计包含**几十篇深度报告（Reports）**以及**上百乃至上千个关联产物**——包括 PPT 幻灯片（Slide Decks）、讲解视频（Video Overviews）、音频播客（Audio）、知识图解（Infographics）、思维导图（Mind Maps）、测验题库（Quizzes）、闪卡（Flashcards）、数据表格（Data Tables）和用户笔记（Notes）。

在实际备份与离线归档时，现有官方机制和浏览器插件存在以下根本性痛点：

1. **官方无整本打包导出能力**：
   - NotebookLM 官方网页端与 Google Takeout 均**不支持一键打包导出单个笔记本内的全部 Studio 产物**。
   - **Quizzes（测验）**在网页端根本没有原生导出按钮；**Reports** 与 **Notes** 只能单篇手动导出到 Google 文档；**Flashcards / PPT / 视频** 也需要逐个卡片点击保存。
2. **浏览器 DOM 抓取扩展（如 `NotebookLM-ExportKit`）存在规模与稳定性瓶颈**：
   - **必须手动逐篇点开可见后抓取**：浏览器扩展依赖当前标签页已渲染的 DOM 元素（例如实测中出现 Report 正文与 Note 容器共用而导致识别失败，需切到 Note 入口才能抓取），面对成百上千个文件时人工点击成本极高，且浏览器极易卡顿崩溃。
   - **无法递归抓取关联资源**：导出一篇 Report 成 Word 后，Report 内部引用或关联的**视频、PPT、图解、闪卡、测验**不会随 Report 自动下载。
   - **易受前端改版影响**：Google 频繁调整前端类名与组件树，DOM 选择器容易失效。
3. **离线后的“断链”与查找困难问题**：
   - 即便勉强把几百个文件单独下载到本地，Report 正文中内嵌的仍然是 `https://notebooklm.google.com/...` 线上网址；一旦离线、账号变更或迁移到硬盘/Google Drive，这些链接全部失效，使用者不得不在不同文件夹里人工翻找对应视频和 PPT。
4. **Windows 环境特有的兼容障碍**：
   - Windows 默认控制台编码（GBK/CP936）在输出中文或特殊符号时容易报 `UnicodeEncodeError`。
   - Windows Excel 直接打开无 BOM 的 UTF-8 CSV 会乱码。
   - Windows 文件系统禁止 `<>:"/\|?*`、系统保留设备名（`CON`、`NUL`、`COM1` 等），且存在 260 字符 `MAX_PATH` 路径长度限制及重名覆盖风险。

**因此，本软件的立项目标非常明确**：在 **Windows** 上提供一个**不依赖网页 DOM 点选、支持成百上千个资产全自动批量下载、具备并发限流与断点续传、并能自动将 Report 内嵌链接本地化及生成全离线浏览版本**的可靠归档软件。

---

## 2. 目标用户与运行环境

- **目标用户**：需要在 Windows 10/11 环境下将大型 NotebookLM 笔记本完整备份到本地硬盘并同步至 Google Drive 的研究/学习/知识管理用户。
- **典型数据规模**：单笔记本数百至数千个 Studio 产物、GB 级以上视频与图解文件。
- **目标运行环境**：
  - 操作系统：Windows 10 / Windows 11（64 位）
  - 运行时：Python 3.10+（配套 `notebooklm-py[browser]`、`python-docx`、`playwright`）
  - 网络：支持直连、系统 TUN 代理或显式 `--proxy` HTTP/HTTPS 代理
  - 云同步伴侣：Google Drive 桌面端（Google Drive for Desktop）

---

## 3. 功能性需求规格（Functional Requirements）

| 需求编号 | 需求名称 | 详细规格描述 | 优先级 |
| :--- | :--- | :--- | :--- |
| **FR-01** | **全类型资产批量发现与下载** | 通过协议接口自动枚举并下载指定或全部笔记本下的 11 类数据：`Sources`（JSON+MD）、`Reports`（MD）、`Notes`（MD）、`Slides/PPT`（同时支持 PPTX 与 PDF）、`Videos`（标准/电影化 MP4）、`Audio`（M4A）、`Infographics`（PNG）、`MindMaps`（含常规与 note-backed 导图 JSON）、`Quizzes`（MD+JSON）、`Flashcards`（MD+JSON+Excel/Anki CSV）、`DataTables`（CSV），并保存原始 API JSON 快照。 | P0 |
| **FR-02** | **下载前盘点（Dry-Run）与类型过滤** | 支持 `--dry-run` 仅扫描统计各类资产数量不触发下载；支持 `--list` 查看笔记本清单；支持 `--types` 按类别过滤下载；支持 `--slide-format` 选择导出 PPTX/PDF/双格式。 | P1 |
| **FR-03** | **并发控制、指数退避与断点续传** | 支持可配置并发数（默认 `3` + `0.2~0.6s` 随机微延迟）、失败自动指数退避重试（默认 `4` 次）；重跑时自动跳过已存在且非空的文件（`--force` 可强制覆盖）。 | P0 |
| **FR-04** | **Report/Note 内嵌链接自动本地化** | 默认开启 `--rewrite-links`：自动扫描每篇 Report 与 Note 中的 NotebookLM URL、包含资产 ID 的链接、匹配标题的链接，以及正文中提及的已下载 Studio 资产标题，将其改写为 POSIX 相对本地路径（如 `../04_Videos/xxx.mp4`），并在文末附加 `📎 本报告关联的本地离线资源` 汇总区与返回入口链接。同时在 `99_Raw_Metadata/raw_markdown/` 保留原始未改写备份。 | P0 |
| **FR-05** | **Word（`.docx`）离线增强转换** | 默认开启 `--convert-docx`（当安装 `python-docx` 时）：将改写后的 Report/Note Markdown 自动转为微软雅黑/Calibri 排版的 `.docx` 文档，将 Markdown 相对链接渲染为 Word 中可 `Ctrl+Click` 打开本地文件的真实超链接，并将本地 PNG/JPG 图片直接嵌入 Word 正文。 | P1 |
| **FR-06** | **独立离线 HTML 与总门户生成** | 默认开启 `--offline-html`：为每篇 Report/Note 生成零外部依赖的独立 `.html`（正文中链接可点击，文末直接内嵌 `<video>`、`<audio>` 播放器、图解预览图与 PPT/闪卡/测验跳转卡片）；在笔记本根目录生成 `00_离线浏览总入口.html`，支持分类标签过滤与关键词实时搜索。 | P0 |
| **FR-07** | **全流程可审计报表输出** | 每次执行结束在笔记本根目录生成 `00_下载结果报告.csv`（`utf-8-sig` 编码）、`00_总目录清单.md`、以及 `99_Raw_Metadata/download_manifest.json` 和 `link_rewrite_log.json`，明确区分 `downloaded`、`generated`、`skipped_existing`、`incomplete`（服务端未完成）、`failed`。 | P0 |
| **FR-08** | **Windows 一键交互式批处理封装** | 提供 `一键运行_Windows.bat`，屏蔽命令行门槛，提供依赖安装、多种方式登录（默认/Edge/Chrome Cookies）、列笔记本、Dry-Run、单本下载、全量下载、代理配置、修改输出目录、一键打开资源管理器功能。 | P1 |

---

## 4. 非功能性需求（Non-Functional Requirements）

| 需求编号 | 维度 | 具体要求 |
| :--- | :--- | :--- |
| **NFR-01** | **Windows 编码与文件系统安全** | 控制台强制 UTF-8；CSV 采用 `utf-8-sig` BOM；文件名清洗所有 Windows 非法字符及控制字符，规避系统保留设备名，主干截断并追加 8 位短 ID 后缀防止重名覆盖及超过 260 字符 `MAX_PATH` 限制。 |
| **NFR-02** | **幂等性与可恢复性** | 任意阶段中断后重新执行，均能基于磁盘文件检查与 `raw_markdown/` 原始备份重新完成全量关联改写，不重复追加离线资源块，不覆盖或损坏原始笔记正文。 |
| **NFR-03** | **可迁移性（本地 & Google Drive）** | 所有内部链接、HTML 播放器路径、Word 超链接均采用**相对路径**；整个笔记本目录移动到任意盘符、U 盘或通过 Google Drive 桌面端同步后，离线跳转仍 100% 有效。 |
| **NFR-04** | **数据隐私与本地运行** | 工具直接在用户本机执行，通过本地浏览器登录 Cookie 与 Google 通信，不向任何第三方中转服务器上传文档、凭据或笔记内容。 |
| **NFR-05** | **可维护性与容错** | 对底层 `notebooklm-py` SDK 版本差异（如 `from_storage` 同步/异步返回、`Artifact.kind` 枚举或字符串、`list()` 可能返回 `None`、`cinematic_video` 方法是否存在）提供防御性兼容。 |

---

## 5. 假设、依赖与约束边界

1. **非官方接口依赖**：软件底层依赖社区开源库 `teng-lin/notebooklm-py` 对接 Google 内部 RPC 协议；若 Google 大幅变更后端接口，需同步升级 `notebooklm-py`。
2. **登录态有效期**：Google 会话 Cookie 会随时间失效，失效后需通过 `notebooklm login` 重新授权，之后可断点续传继续下载。
3. **服务端未完成资产**：在 NotebookLM 网页端尚处于生成中（`PROCESSING`/`PENDING`）或生成失败（`FAILED`）的资产无法下载，软件会将其安全标记为 `incomplete` 记录到审计报表，不阻塞其余几百个资产。
4. **本地磁盘与云同步建议**：含大量视频时需预留充足硬盘空间；同步至 Google Drive 建议使用官方 **Google Drive for Desktop** 客户端而非网页拖拽上传。
