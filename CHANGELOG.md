# Changelog

All notable changes to `notebooklm-offline-tool` (NotebookLM离线工具) are documented in this file.

## [2.0.1] - 2026-12-06

### Added
- Public open-source release as **NotebookLM Offline Tool (NotebookLM离线工具)** (`jonathanzhan1975/notebooklm-offline-tool`).
- Complete step-by-step bilingual documentation: English [`README.md`](./README.md) and Simplified Chinese [`README_CN.md`](./README_CN.md).
- MIT [`LICENSE`](./LICENSE).
- `.gitattributes` (`*.bat -text`) with CRLF line-ending bytes preserved inside Git so GitHub ZIP downloads launch cleanly on Windows without `cmd.exe` crashes.

## [2.0.0] - 2026-12-03

### Added
- **`type=11` 交互式报告富文本 AST 无损解析**（`parse_interactive_report_ast`、`extract_interactive_report_content`、`download_report_smart`）：
  - 直接解析 `doc[34][0][0][0]` 富文本 AST，完整保留短数字、行内/块级 LaTeX 公式、多级有序/无序列表、引用块与分割线，不再泄漏 `doc[3]` 来源 UUID 或用户 Prompt 原文。
  - 将原始交互报文持久保存至 `99_Raw_Metadata/interactive_raw/`，供纯离线重建重复解析。
- **原位内嵌卡片与建议资产标题拉取**（彻底消除 `notebooklm.google.com/artifact/` 线上链接）：
  - 原位保留 `node[12]` 嵌入卡片占位符（`<!-- NLM_EMBED:... -->`），在 `rewrite_markdown_links_to_local()` 中于原位替换为本地相对路径，不再堆积在文末。
  - 通过 `gArtLc("")` 拉取 `status=5` 未生成建议卡片标题至 `99_Raw_Metadata/artifacts_suggested_raw.json`，用于建议类内嵌占位符的本地提示展示。
- **`type=4, variant=4` 交互式思维导图识别、迁移与多格式生成**：
  - 从 `data-app-data` 属性提取思维导图树结构（`extract_mindmap_tree_from_v9rmvd`），自动将旧版落入 `11_Unknown_Extra/` 的导图迁移至 `07_MindMaps/`，并同步生成 `.json`、`.md` 与可折叠交互式 `.html`（`render_mindmap_tree_html`、`generate_mindmap_offline_html`）。
- **离线 HTML 原生数学公式与原位交互组件**：
  - 新增零 CDN 依赖的 `latex_to_mathml()` 转换器，在离线 `.html` 中原生渲染 MathML 数学公式。
  - 报告离线 HTML 支持原位交互式测验（`render_quiz_widget_html`）、翻面闪卡（`render_flashcards_widget_html`）、折叠思维导图与 PDF 预览卡片，并同步生成独立测验/闪卡离线 HTML。
- **Word（`.docx`）公式、缩进与原位卡片增强**：
  - 新增原生 OOXML `<m:oMath>` 公式渲染（`append_docx_math`）、多级列表缩进与原位插图/信息提示卡片（`_add_docx_inline_embed_card`）。
- **纯离线重建模式（`--rebuild-offline`）**：
  - 新增 `--rebuild-offline` 参数（`rebuild_notebook_offline()`、`discover_local_notebook_dirs()`）及 `Start_NotebookLM.bat` / `一键运行_Windows.bat` 菜单项 `[10]`，无需联网或登录即可基于本地元数据与原始报文重建全套 Markdown / Word / HTML / 思维导图与总入口。
- **扩展自动化测试覆盖**：`tests/test_bulk_downloader.py` 由 16 项扩充至 20 项测试（新增 `TC-19 ~ TC-22`）。

### Changed
- **非可重试错误快速跳过与本地缓存**（`is_non_retryable_error`、`load_cached_not_available`）：针对服务端 `raw_row[16]` 仅提供 PDF 而无 PPTX 源的旧版幻灯片，跳过无意义的指数退避重试并记录缓存，避免批量刷错与耗时浪费。

### Fixed
- **闪卡嵌套 JSON 结构 CSV 导出修复**（`_extract_flashcard_text`、`extract_flashcard_pairs`）：兼容 `flashcardContentBlock` 嵌套块结构，修复此前闪卡 CSV 导出空白或字段缺失问题。

### Verification
- Windows Python 3.12 全量单元测试 `python -m unittest discover -s tests -v` **20/20 通过**。
- 已对本地实测笔记本完成 `--rebuild-offline` 离线重建与产物核查（另确认 29 份 2026-01~02 旧幻灯片服务端 `raw_row[16]` 仅提供 PDF、无 PPTX 源）。

## [1.1.1] - 2026-12-03

### Fixed
- **修复 Windows 批处理启动闪退**：原 `一键运行_Windows.bat` 使用 Unix `LF` 换行符，导致 Windows `cmd.exe` 解析批处理时将中文菜单文本误判为命令而瞬间崩溃退出。
- 将 `一键运行_Windows.bat` 统一转换为 Windows `CRLF`（`\r\n`）换行格式，并新增英文命名的 `Start_NotebookLM.bat`（同样采用 `CRLF` 换行）作为主启动器。

## [1.1.0] - 2026-12-03

### Added
- **Windows 批量下载与完全离线化归档基线**（基于 `notebooklm-py`）：
  - 支持枚举并下载 11 类 NotebookLM 资产（`Sources`、`Reports`、`Notes`、`Slides_PPT` 的 `.pptx`/`.pdf`、`Videos`、`Audio`、`Infographics`、`MindMaps`、`Quizzes`、`Flashcards`、`DataTables`）及 `99_Raw_Metadata/` 原始元数据。
  - Windows 深度兼容：控制台强制 UTF-8、CSV 使用 `utf-8-sig`（带 BOM）、清洗非法字符、规避 Windows 保留设备名（`CON`/`PRN`/`AUX`/`NUL`/`COM1-9`/`LPT1-9`）、文件名长度截断与 8 位短 ID 防覆盖后缀。
  - **内嵌链接本地化引擎**（`--rewrite-links`）：自动将 Report/Note 中的 NotebookLM 网址、资产 ID 与标题提及改写为相对本地路径，保留 `99_Raw_Metadata/raw_markdown/` 原始备份以支持幂等重跑。
  - **离线 Word 与离线 HTML 渲染**（`--convert-docx`、`--offline-html`）：生成可 `Ctrl+Click` 打开本地文件的 `.docx` 文档、带内联音视频播放器的独立 `.html` 与 `00_离线浏览总入口.html` 检索门户。
  - **全流程审计与交互批处理**：生成 `00_下载结果报告.csv`、`00_总目录清单.md`、`download_manifest.json`、`link_rewrite_log.json`，提供 `一键运行_Windows.bat`、完整工程文档（URD v1.0 / SAD v1.0 / TestReport v1.1）及 16 项自动化单元测试（`TC-01 ~ TC-18`）。

### Fixed
- **Code Review 缺陷修复（`DEF-01 ~ DEF-11`）**：
  - SDK 列表接口空返回兜底与 `open_client()` 同步/异步 `from_storage()` 兼容。
  - `download_single_job()` 改为先写 `.part` 临时文件再 `os.replace()` 原子落盘，失败/取消时清理残余。
  - `encode_md_url()` 采用 `urllib.parse.quote(..., safe="/-_.~")` 完整百分号编码，防止 `#`/`%`/`(`/`)`/空格截断链接。
  - 规则 C 正文标题匹配增加 `title_mentioned_in_text()` 词边界与最小长度校验，防止短英文词误命中。
  - 为 `notebooks.list()`、`artifacts.list()` 与 note-backed 导图接入 `retry_async()`，并在 `--all` 循环增加单本异常隔离。
  - Word 正文行内图片语法 `![alt](url)` 规范渲染为 `[图片: alt]` 超链接；单篇 HTML 音视频改为 `preload="none"` 防止多视频页卡顿。
