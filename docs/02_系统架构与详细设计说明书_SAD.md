# 02. 系统架构与详细设计说明书（SAD）

**文档版本**：v2.0  
**对应实现**：[notebooklm_win_bulk_download.py](../notebooklm_win_bulk_download.py)、[Start_NotebookLM.bat](../Start_NotebookLM.bat)、[一键运行_Windows.bat](../一键运行_Windows.bat)

---

## 1. 总体系统架构

本软件采用**分层流水线架构（Layered Pipeline Architecture）**，将「Windows 交互入口」「异步并发抓取」「本地资产索引与链接改写」「多格式离线渲染（MD / Word / HTML）」「可审计报表归档」解耦为独立阶段：

```mermaid
flowchart TB
    subgraph UI["1. Windows 交互层"]
        BAT["一键运行_Windows.bat (chcp 65001 / PYTHONUTF8=1)"]
        CLI["PowerShell / CLI 参数解析 (build_arg_parser)"]
    end

    subgraph CORE["2. 调度与协议传输层 (Asyncio)"]
        AUTH["会话初始化 (open_client / from_storage)"]
        SCAN["资产枚举 (sources.list / notes.list / artifacts.list / list_mind_maps)"]
        POOL["并发下载池 (asyncio.Semaphore + 抖动延迟 + retry_async 指数退避)"]
    end

    subgraph PIPE["3. 离线化处理流水线 (Post-Processing)"]
        CSV["闪卡转换 (export_flashcards_csv -> utf-8-sig)"]
        IDX["全局资产索引 (build_local_asset_index)"]
        RAW["原始备份保护 (99_Raw_Metadata/raw_markdown/)"]
        RWR["链接本地化引擎 (rewrite_markdown_links_to_local)"]
        DOCX["Word 转换器 (convert_markdown_to_docx + 超链接/图片嵌入)"]
        HTML["离线网页渲染 (generate_report_offline_html + generate_notebook_offline_portal)"]
    end

    subgraph STORE["4. 本地归档与云同步层"]
        DIR["分类目录树 (00_Sources .. 10_DataTables + 00_离线浏览总入口.html)"]
        AUDIT["审计输出 (00_下载结果报告.csv / 00_总目录清单.md / link_rewrite_log.json)"]
        GDRIVE["Google Drive 桌面端同步 (本地 + 云端双备份)"]
    end

    BAT --> CLI --> AUTH --> SCAN --> POOL
    POOL --> CSV --> IDX --> RAW --> RWR
    RWR --> DOCX --> HTML --> DIR
    HTML --> AUDIT
    DIR --> GDRIVE
```

---

## 2. 端到端执行与幂等性流水线

为了解决**“先下完 Report、中途断网后再补下视频，Report 里的链接如何自动更新且不重复追加内容”**这一关键问题，系统在 `process_notebook()` 中严格按以下 6 个顺序阶段执行：

```mermaid
flowchart LR
    S1["1. 并发下载全部原始资产\n(Sources/Notes/Reports/PPT/Video/Audio/Img/Quiz/Flashcards/Table)"] --> S2["2. 闪卡 JSON 转 CSV\n(utf-8-sig)"]
    S2 --> S3["3. 构建 LocalAssetIndex\n(按 ID 与归一化标题索引所有已就绪文件)"]
    S3 --> S4["4. 读取 raw_markdown 原始备份\n执行链接改写与离线资源块拼接"]
    S4 --> S5["5. 重新生成 Word (.docx)\n写入可点击超链接与内嵌图片"]
    S5 --> S6["6. 生成单篇离线 .html 与总入口\n并输出 CSV/MD/JSON 审计报表"]
```

**关键机制说明**：
- 每次重跑（如断点续传）时，即便 Report `.md` 已被标注为 `skipped_existing`，它依然会被纳入 `md_doc_items` 列表；
- 改写步骤永远从 `99_Raw_Metadata/raw_markdown/` 读取未改写的原始文本重新匹配 `LocalAssetIndex`，再覆盖写出改写版 `.md`、`.docx` 和 `.html`；
- 因此**任意补下载完成后，所有 Report 的关联链接和离线播放器都会自动更新到最新完整状态，且幂等不重复**。

---

## 3. 软件代码结构与核心模块说明

### 3.1 核心数据结构（Dataclasses）

| 数据类 | 字段与职责 |
| :--- | :--- |
| **`AuditRecord`** | 记录单个产物的文件级审计状态：`category`、`title`、`artifact_id`、`file_format`、`status`（`downloaded` / `generated` / `skipped_existing` / `incomplete` / `failed` / `dry_run`）、`relative_path`、`error`。 |
| **`AssetGroup`** | 将同一 `artifact_id` 的多格式文件聚合为一个逻辑资产（如同一份幻灯片同时包含 `.pptx` 与 `.pdf`；同一套闪卡包含 `.csv`、`.md`、`.json`），通过 `PREFERRED_FORMAT_ORDER` 决定主链接格式（`.primary`）。 |
| **`LocalAssetIndex`** | 本地资产检索索引：`by_id`（完整 ID 与唯一 8 位前缀映射）、`by_id_keys_desc`（按长度降序，优先精确匹配长 ID）、`by_norm_title`（去标点空白小写化后的标题映射）、`media_assets`（待正文标题提及检测的非报告类媒体清单）。 |

### 3.2 功能模块划分（`notebooklm_win_bulk_download.py`）

1. **Windows 平台适配模块**
   - `configure_windows_console()`：启动时重配置 `sys.stdout`/`sys.stderr` 为 `utf-8`（`errors="replace"`），杜绝 Windows GBK 编码崩溃。
   - `sanitize_windows_name()` / `build_unique_stem()`：清除 Windows 非法字符 `[<>:"/\\|?*\x00-\x1f]`、剥离尾部空格与句点、对 `CON`/`PRN`/`AUX`/`NUL`/`COM1-9`/`LPT1-9` 添加前缀 `_`、截断主干至 65 字符并拼接 `_{id[:8]}`。
2. **SDK 适配与资产归一化模块**
   - `open_client()`：兼容不同版本 `notebooklm-py` 的 `NotebookLMClient.from_storage()`（无论是同步返回上下文管理器还是返回 awaitable）。
   - `normalize_artifact_kind()`：统一映射 `Artifact.kind` / `Artifact.type` 枚举或字符串（兼容 `SLIDE_DECK`/`SLIDES`、`CINEMATIC_VIDEO`/`VIDEO`、`STUDY_GUIDE`/`BRIEFING`/`REPORT`、`DATA_TABLE`/`TABLE` 等）。
   - `is_artifact_ready()`：识别服务端仍在生成或失败的资产并安全隔离为 `incomplete`。
3. **并发传输与容错模块**
   - `download_single_job()`：执行磁盘存在且非空检查（断点续传跳过）→ 获取 `asyncio.Semaphore` 信号量 → `0.2~0.6s` 随机防突发抖动 → 先写入临时 `.part` 文件并调用 `retry_async()`（`2^(attempt+1)` 秒指数退避 + 随机抖动）→ 校验临时文件非空后通过 `os.replace()` 原子落盘（失败/取消时清理 `.part`，避免半截损坏文件被误判为已完成）。
   - `schedule_artifact_jobs()` 与 `run_offline_postprocessing()`：将任务编排与六阶段离线后处理从 `process_notebook()` 中拆解为独立函数；同时为 `notebooks.list()`、`artifacts.list()` 与 note-backed 思维导图下载接入重试，并在 `--all` 模式下对单本异常做隔离保护。
4. **内嵌链接本地化引擎**
   - `encode_md_url()`：通过 `urllib.parse.quote(..., safe="/-_.~")` 对相对路径做完整百分号编码，防止文件名中的 `#`、`%`、`(`、`)` 与空格破坏 Markdown/HTML 链接。
   - `rewrite_markdown_links_to_local()`：先按正则 `FENCED_CODE_SPLIT_RE` 切分围栏代码块（代码块内链接保持原样不破坏），对正文段落执行四级匹配规则：
     - **规则 A（Markdown 链接/图片 `[label](url)` / `![alt](url)`）**：优先检查 URL 是否含已知 `artifact_id`；若无，且 URL 属于 Google/NotebookLM 域名或占位符，则按 `normalize_title_key(label)` 精确匹配本地资产；重写为 POSIX 相对路径并附带同组其他格式链接（如 `[PDF](...)`）。
     - **规则 B（裸网址 `https://...`）**：匹配包含已知 `artifact_id` 的裸链接，替换为 `[<标题> (本地离线文件)](<相对路径>)`。
     - **规则 C（正文标题自动关联）**：通过 `title_mentioned_in_text()` 扫描非代码块、非已有链接的文本（纯 ASCII 英文标题要求长度 `>= 6` 且满足词边界，中文/混合标题要求长度 `>= 4`），防止短词误匹配。
     - **规则 D（离线资源汇总区）**：在 `<!-- OFFLINE_ASSETS_START -->` 与 `<!-- OFFLINE_ASSETS_END -->` 标记间附加分类资源列表及返回 `../00_离线浏览总入口.html` 链接。
5. **离线多格式渲染模块**
   - `convert_markdown_to_docx()` + `add_docx_hyperlink()` + `append_inline_markdown_runs()`：在 `python-docx` 中通过 `RELATIONSHIP_TYPE.HYPERLINK` 与 `w:hyperlink` 写入蓝色下划线可点击超链接，独立行本地图片尝试 `doc.add_picture()` 嵌入正文，行内图片规范化为 `[图片: alt]` 超链接避免残留 `!`。
   - `markdown_to_html_body()` + `generate_report_offline_html()`：零外部依赖自包含 HTML 渲染器，对关联的 `video`/`audio` 统一采用 `preload="none"` 避免大报告同时加载几十个视频头引发卡顿。
   - `generate_notebook_offline_portal()`：生成根目录 `00_离线浏览总入口.html`，内置原生 Vanilla JS 分类筛选器与实时关键词搜索（直接基于 `file://` 协议在 Chrome/Edge 运行，无 CORS 限制）。
6. **审计与批处理封装模块**
   - `write_audit_outputs()`：输出 `00_下载结果报告.csv`（`utf-8-sig`）、`00_总目录清单.md` 与 `99_Raw_Metadata/download_manifest.json`。
   - `一键运行_Windows.bat`：提供菜单式无命令行门槛交互界面。

7. **v2.0 交互式解析与全离线重建扩展**
   - **交互式报告 AST 无损解析**（`parse_interactive_report_ast()`、`extract_interactive_report_content()`、`download_report_smart()`）：直接解析 `type=11` 报告 `doc[34][0][0][0]` AST，保留短数字、LaTeX 公式、多级列表与 `node[12]` 原位嵌卡占位符（`<!-- NLM_EMBED:... -->`），并将原始报文存入 `99_Raw_Metadata/interactive_raw/`。
   - **建议卡片元数据补充**：通过 `gArtLc("")` 拉取 `status=5` 建议资产标题到 `99_Raw_Metadata/artifacts_suggested_raw.json`，使未生成的建议卡片也可在报告原位展示可读标题与状态说明，消除 `notebooklm.google.com/artifact/` 线上链接。
   - **`type=4, variant=4` 思维导图提取与迁移**：通过 `extract_mindmap_tree_from_v9rmvd()` 从 `data-app-data` 提取导图树结构，自动将历史落入 `11_Unknown_Extra/` 的导图迁移至 `07_MindMaps/`，生成 `.json` / `.md` / 交互折叠 `.html`。
   - **离线数学与原位交互渲染**：HTML 通过 `latex_to_mathml()` 输出原生 MathML（零 CDN）并内嵌交互测验、翻面闪卡、折叠导图与 PDF 预览卡片；Word（`.docx`）通过 `append_docx_math()` 输出原生 OOXML `<m:oMath>` 公式，配合 `_add_docx_inline_embed_card()` 实现原位插图与提示卡片。
   - **纯离线重建模式**（`--rebuild-offline` / `rebuild_notebook_offline()` / `discover_local_notebook_dirs()`）：无需联网即可基于本地原始报文、导图数据与资产目录全量重生成 `.md` / `.docx` / `.html` 与 `00_离线浏览总入口.html`，并保留幂等性；同时通过 `is_non_retryable_error()` 与 `load_cached_not_available()` 快速跳过服务端仅提供 PDF 的旧版幻灯片 PPTX 请求。

---

## 4. 工程目录与输出目录结构

### 4.1 软件工程目录结构

```text
notebooklm-windows-bulk-downloader/
├── README.md                                  # 项目总览与索引
├── CHANGELOG.md                               # 版本变更记录（v1.1.0 ~ v2.0.0）
├── Windows完整使用方案.md                        # 用户操作与 Google Drive 同步指南
├── Start_NotebookLM.bat                       # Windows 批处理交互启动器（CRLF，含 [10] 离线重建）
├── 一键运行_Windows.bat                          # 同上（中文别名启动器，CRLF）
├── notebooklm_win_bulk_download.py            # 主程序源码
├── requirements.txt                           # Python 依赖清单
├── docs/                                      # 软件工程标准文档
│   ├── 01_项目背景与用户需求规格说明书_URD.md
│   ├── 02_系统架构与详细设计说明书_SAD.md
│   └── 03_测试方案与测试结果报告_TestReport.md
└── tests/                                     # 自动化测试套件
    └── test_bulk_downloader.py
```

### 4.2 下载生成的单个笔记本离线目录结构

```text
<笔记本名称>_<8位ID>/
├── 00_离线浏览总入口.html                       # 双击进入离线总门户（含搜索/筛选/播放器）
├── 00_总目录清单.md                             # Markdown 版全量文件索引
├── 00_下载结果报告.csv                          # Excel 审计报表（utf-8-sig）
├── 00_Sources/                                # 参考来源清单 (json + md)
├── 01_Reports/                                # 报告 (.md + .docx + 离线 .html)
├── 02_Notes/                                  # 笔记 (.md + .docx + 离线 .html)
├── 03_Slides_PPT/                             # PPT (.pptx + .pdf)
├── 04_Videos/                                 # 视频 (.mp4)
├── 05_Audio/                                  # 音频播客 (.m4a)
├── 06_Infographics/                           # 知识图解 (.png)
├── 07_MindMaps/                               # 思维导图 (.json)
├── 08_Quizzes/                                # 测验题库 (.md + .json)
├── 09_Flashcards/                             # 闪卡 (.md + .json + Excel/Anki .csv)
├── 10_DataTables/                             # 数据表格 (.csv)
└── 99_Raw_Metadata/                           # 原始数据与改写日志
    ├── artifacts_raw.json
    ├── download_manifest.json
    ├── link_rewrite_log.json
    └── raw_markdown/                          # 未改写的原始 Report/Note 备份
```

---

## 5. 关键架构决策记录（ADR）

| 决策编号 | 决策主题 | 选型结果 | 决策理由 |
| :--- | :--- | :--- | :--- |
| **ADR-01** | 抓取方式选型 | 采用 `notebooklm-py` 后台协议接口而非浏览器 DOM 爬虫 | 几百上千个资产时 DOM 爬虫需逐个展开，极慢且易因前端类名变更失效；协议层可直接批量拉取元数据与媒体流。 |
| **ADR-02** | 路径表达方式 | 采用 POSIX 相对路径（`../04_Videos/...`）而非 Windows 盘符绝对路径（`D:\...`） | 保证整个文件夹迁移到其他盘符、其他电脑或同步到 Google Drive 后，HTML/MD/Word 内部链接全部保持有效。 |
| **ADR-03** | 链接改写幂等性 | 保留 `raw_markdown/` 原始备份并每次基于备份重建 | 断网补全后续文件后重跑，报告可重新绑定新下好的视频/PPT 链接，同时不会出现“离线资源区”重复拼接或破坏原正文。 |
| **ADR-04** | 离线呈现载体 | 同时输出 离线 HTML + 带超链接 Word + 本地化 Markdown | Word 无法直接内嵌播放 MP4 视频流，独立 HTML 弥补了内联音视频播放与全文搜索需求，三者互补覆盖全部阅读习惯。 |
