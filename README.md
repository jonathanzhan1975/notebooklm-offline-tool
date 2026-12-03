# NotebookLM Windows 批量下载与完全离线化归档工具

一套专为 **Windows 10/11** 设计的 Google NotebookLM 整本资产批量下载、内嵌链接本地化改写与完全离线浏览解决方案（基于开源异步接口库 `teng-lin/notebooklm-py`）。

---

## 一、快速开始（Windows）

1. 将整个 `NotebookLM_Windows_Bulk_Downloader` 文件夹复制到 Windows 空间充足的盘（例如 `D:\NotebookLM_Windows_Bulk_Downloader`）。
2. 确保已安装 **Python 3.10+**（安装时勾选 `Add python.exe to PATH`）。
3. 双击运行 **`Start_NotebookLM.bat`**（或同内容的 `一键运行_Windows.bat`）：
   - `[1]` 安装运行依赖（`notebooklm-py[browser]`、`python-docx`、`playwright`）
   - `[7]`（如需要）设置本地 HTTP 代理端口（例如 `http://127.0.0.1:7890`）
   - `[2]` 登录 Google 账号
   - `[4]` 先做 `--dry-run` 扫描统计文件总数
   - `[5]` 选择单个笔记本一键下载 + 自动离线化链接 / HTML / Word
   - `[9]` 打开下载目录，直接双击 **`00_离线浏览总入口.html`** 即可全离线浏览
   - `[10]` 仅离线重建本地报告 / Word / HTML / 思维导图（`--rebuild-offline`，无需联网）

---

## 二、项目文件与工程文档索引

### 核心程序与使用手册
- [notebooklm_win_bulk_download.py](./notebooklm_win_bulk_download.py) — 主下载与离线打包引擎（CLI + 异步调度 + 交互式 AST 解析 + 原位链接/组件 + Word/HTML 生成 + 离线重建 + 审计报表）
- [Start_NotebookLM.bat](./Start_NotebookLM.bat) / [一键运行_Windows.bat](./一键运行_Windows.bat) — Windows UTF-8 交互式批处理启动菜单（CRLF 格式）
- [requirements.txt](./requirements.txt) — Python 依赖包列表
- [CHANGELOG.md](./CHANGELOG.md) — 版本演进与变更记录（`v1.1.0` ~ `v2.0.0`）
- [Windows完整使用方案.md](./Windows完整使用方案.md) — 面向最终用户的完整操作手册与 Google Drive 同步指南

### 软件工程文档（`docs/`）
- [01_项目背景与用户需求规格说明书_URD.md](./docs/01_项目背景与用户需求规格说明书_URD.md) — 阐述研发背景、痛点分析、目标场景、功能性需求（FR-01~FR-08）与非功能性需求（NFR-01~NFR-05）
- [02_系统架构与详细设计说明书_SAD.md](./docs/02_系统架构与详细设计说明书_SAD.md) — 总体系统架构、六阶段离线化流水线、交互式 AST 解析与离线重建设计、输出目录规范与架构决策（ADR-01~ADR-04）
- [03_测试方案与测试结果报告_TestReport.md](./docs/03_测试方案与测试结果报告_TestReport.md) — 分层测试策略、20 项自动化测试结果（`TC-01 ~ TC-22`）、Windows 实机用户验收清单（UAT）、缺陷修复记录与已知限制

### 自动化测试套件（`tests/`）
- [test_bulk_downloader.py](./tests/test_bulk_downloader.py) — 标准 `unittest` 自动化测试套件（20 项测试），可在 Windows/macOS 直接运行：
  ```bash
  python -m unittest discover -s tests -v
  ```
