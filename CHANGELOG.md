# Changelog

All notable changes to `notebooklm-windows-bulk-downloader` are documented in this file.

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
