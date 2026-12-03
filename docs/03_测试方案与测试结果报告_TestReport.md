# 03. 测试方案与测试结果报告（Test Plan & Test Report）

**文档版本**：v2.0（AST 无损解析、原位离线组件与纯离线重建复测）  
**测试对象**：[notebooklm_win_bulk_download.py](../notebooklm_win_bulk_download.py)、[Start_NotebookLM.bat](../Start_NotebookLM.bat)、[一键运行_Windows.bat](../一键运行_Windows.bat)  
**自动化测试脚本**：[tests/test_bulk_downloader.py](../tests/test_bulk_downloader.py)

---

## 1. 测试策略与分层范围

为确保软件在面对几百上千个文件与 Windows 复杂文件环境时稳定可靠，测试划分为 4 个层次：

1. **静态语法与 CLI 入口测试（Static & CLI Smoke）**：验证字节码编译与 `--help` 参数解析在无第三方依赖时可正常工作。
2. **核心纯函数单元测试（Unit Tests）**：覆盖 Windows 文件名清洗、保留设备名防护、长度截断、资产类型映射、类型过滤、CLI 默认开关、闪卡 JSON 转 `utf-8-sig` CSV、Word 行内 Markdown 令牌（加粗/代码/超链接/行内图片）解析、HTML 渲染转义、URL 完整百分号编码及词边界标题匹配。
3. **传输容错与模拟端到端集成测试（Fault Tolerance, Mocked Async E2E & Idempotency）**：验证 `.part` 原子下载与中断清理、`retry_async` 退避重试、`open_client` 同步/异步兼容，以及覆盖 11 类资产、内嵌链接本地化、离线 HTML（`preload="none"`）与二次重跑幂等性。
4. **Windows 实机用户验收测试（Windows Live UAT）**：面向最终用户在真实 Windows 10/11、真实 Google 账号及 Google Drive 桌面版环境下执行的手工验收方案。

---

## 2. 测试环境说明（实测范围与边界声明）

- **已执行自动化测试环境**：
  - `v1.1.0` 基线曾在 macOS Python 3.9 沙盒环境完成 16 项测试验证（`Ran 16 tests in 2.926s — OK`）。
  - `v2.0.0` 当前版本已在 **Windows Python 3.12** 本机环境完成全量语法编译、`--help` 参数核查与 **20 项 `unittest` 自动化测试**（涵盖模拟异步流水线、交互式报告 AST 解析、MathML/OOXML 数学渲染、导图迁移、嵌套闪卡 CSV 导出与 `--rebuild-offline` 离线重建幂等性验证），同时在本地已下载笔记本目录实测完成了 `--rebuild-offline` 离线重建与产物核查。
- **待持续实机验证环境（Windows Live UAT）**：
  - 真实 Google 账号全量在线下载及 Google Drive 桌面版跨设备同步需结合具体网络与账号登录态持续验收。

---

## 3. 自动化测试用例与实测结果

### 3.1 静态检查与 CLI 烟雾测试

| 用例编号 | 检查项 | 执行命令 / 条件 | 预期结果 | 实测结果 |
| :--- | :--- | :--- | :--- | :--- |
| **ST-01** | Python 语法编译检查 | `python3 -m py_compile notebooklm_win_bulk_download.py` | 退出码 `0`，无语法/缩进错误 | **PASS**（退出码 `0`） |
| **ST-02** | CLI `--help` 帮助输出 | `python3 notebooklm_win_bulk_download.py --help` | 正常打印全部参数说明（含 `--rewrite-links`、`--no-rewrite-links`、`--offline-html`、`--no-offline-html`），退出码 `0` | **PASS**（退出码 `0`） |

### 3.2 `unittest` 自动化测试套件结果（20 个测试方法覆盖 TC-01 ~ TC-22）

执行命令：`python -m unittest discover -s tests -v`  
实际运行汇总（Windows Python 3.12）：**`Ran 20 tests — OK`**（0 failed, 0 errors）

| 用例编号 | 测试方法 / 模块 | 测试输入与场景 | 预期结果 | 实测结果 |
| :--- | :--- | :--- | :--- | :--- |
| **TC-01** | `test_tc01_illegal_chars_and_whitespace` | 含 `<>:"/\|?*` 及首尾空格/句点字符串 | 非法字符替换为 `_`，首尾空格与句点被剥离 | **PASS** |
| **TC-02** | `test_tc02_reserved_device_names` | `CON`、`prn`、`Aux`、`NUL`、`COM1`、`LPT9` | 统一添加 `_` 前缀防止 Windows 设备名冲突 | **PASS** |
| **TC-03** | `test_tc03_empty_and_max_path_stem_guard` | 空/纯点字符串及 120 字超长中文标题 + 16 位 ID | 空字符串回退为 `untitled`；超长主干截断至 65 字符并附 `_{8位ID}` | **PASS** |
| **TC-04** | `test_tc04_normalize_artifact_kind_variants` | `REPORT`、`STUDY_GUIDE`、`SLIDE_DECK`、`SLIDES`、`CINEMATIC_VIDEO`、`VIDEO`、`AUDIO`、`INFOGRAPHIC`、`MIND_MAP`、`QUIZ`、`FLASHCARDS`、`DATA_TABLE` | 全部归一化映射为对应标准类别键 | **PASS** |
| **TC-05** | `test_tc05_is_artifact_ready` | `COMPLETED`、`PROCESSING`（`is_completed=False`）、`FAILED` | 仅完成态返回 `True`，其余返回 `False` 并携带状态标签 | **PASS** |
| **TC-06** | `test_tc06_parse_types_filter` | `None`、`"report,ppt,quiz,data-table"`、非法类型 `"nonexistent_type"` | 合法别名正确映射；非法类型抛出 `ValueError` | **PASS** |
| **TC-07** | `test_tc07_cli_defaults_and_offline_toggles` | 默认参数 vs `--no-convert-docx --no-rewrite-links --no-offline-html` | 默认全开启，并发 `3`、重试 `4`、PPT 双格式 `both`；禁用开关正确生效 | **PASS** |
| **TC-08** | `test_tc08_flashcards_csv_utf8_sig_bom` | 含中文问答与 `question/answer` 键的闪卡 JSON | 生成带 `\xef\xbb\xbf` BOM 的 CSV，含表头 `Front_问题,Back_答案` | **PASS** |
| **TC-09** | `test_tc09_append_inline_markdown_runs` | 含 `**重点**`、`` `[code]` `` 与 `[视频](../04_Videos/demo.mp4)` 的文本（Mock `add_docx_hyperlink`） | 加粗、等宽代码字体与超链接目标均准确解析 | **PASS** |
| **TC-10** | `test_tc10_inline_image_in_word_runs` | 正文行内 `![图解](../06_Infographics/a.png)` | 渲染为 `[图片: 图解]` 超链接且不残留 `!` 字符 | **PASS** |
| **TC-11** | `test_tc11_markdown_to_html_body_escaping_and_structure` | 含标题、列表链接、引用及含 `<` 符号的代码块 | 正确生成 HTML 结构且代码块中 `<` 被转义为 `&lt;` | **PASS** |
| **TC-12** | `test_tc12_to_tc14_...`（端到端下载与改写） | 模拟笔记本含 11 类资产 + 1 个未完成 Quiz；Report 内含 ID 链接、标题匹配链接、裸网址、正文提及及代码块 URL | 全部完成态资产成功保存，未完成隔离为 `incomplete=1`；6 处内嵌链接/提及本地化并百分号编码；代码块 URL 保持原样；审计文件全生成 | **PASS** |
| **TC-13** | `test_tc12_to_tc14_...`（离线 HTML 校验） | 检查生成的单篇 Report `.html` 与根入口 `00_离线浏览总入口.html` | 单篇 `.html` 使用 `<video controls preload="none"`、`<img>` 与百分号编码相对路径；总入口含 `id="searchInput"` | **PASS** |
| **TC-14** | `test_tc12_to_tc14_...`（二次重跑幂等性） | 不清理目录直接二次调用 `process_notebook()` | 已有文件跳过（`skipped_existing=14`），`failed=0`，改写后 Report 与首次完全一致且资源区仅出现 1 次 | **PASS** |
| **TC-15** | `test_tc15_percent_encoding_special_chars_and_portal` | 路径含 `#`、`%`、`(`、`)` 及空格 | 全部按 RFC 编码为 `%23`、`%25`、`%28`、`%29`、`%20`，不截断链接 | **PASS** |
| **TC-16** | `test_tc16_rule_c_word_boundary_guard` | 英文短词 `"Test"`、`"Overview"` 对 `"Overviews"`，以及中文 `"高频考点闪卡"` | 短英文不误命中（`Test` 拒绝、复数 `Overviews` 拒绝、完整词 `Overview` 命中），中文精确命中 | **PASS** |
| **TC-17** | `test_tc17_atomic_part_download_and_cleanup` | 正常下载 vs 中途抛异常中断 | 成功时从 `.part` 原子替换且无残留 `.part`；失败时清理 `.part` 且目标文件不存在 | **PASS** |
| **TC-18** | `test_tc18_retry_async_and_open_client_variants` | 瞬时异常重连、永久异常耗尽、同步/异步 `from_storage` | 瞬时故障第 2 次成功；耗尽后抛原异常；同步与异步 `from_storage` 均正常返回 | **PASS** |
| **TC-19** | `test_tc19_interactive_ast_preserves_short_math_lists_and_inline_embeds` | `type=11` 报告 AST 含短数字、行内/块级公式、嵌套列表、引用、分割线、`node[12]` 嵌卡与 `doc[3]`/`Prompt` 噪声 | 完整保留短数字/公式与多级列表，原位保留 `<!-- NLM_EMBED:... -->` 顺序，零 UUID/Prompt 泄漏 | **PASS** |
| **TC-20** | `test_tc20_latex_to_mathml_and_docx_math` | LaTeX 转 MathML（含 `\frac`、`\dot`、`\times`、`\ge`）及 Word OOXML `<m:oMath>` 转换 | 输出无 CDN `<math>` 标签；`.docx` XML 含 `oMath` 节点 | **PASS** |
| **TC-21** | `test_tc21_type4_variant4_mindmap_and_flashcards_nested_csv` | `type=4, variant=4` 思维导图 `data-app-data` 提取与嵌套 `flashcardContentBlock` 闪卡 JSON | 正确归一化为 `mindmap` 并导出缩进 Markdown；闪卡 CSV 含 `utf-8-sig` BOM 与正确问答列 | **PASS** |
| **TC-22** | `test_tc22_inplace_embed_no_online_links_and_offline_rebuild` | `--rebuild-offline` 离线重建含交互报文、`11_Unknown_Extra` 导图、`status=5` 建议卡片、测验与图解 | 自动迁移导图至 `07_MindMaps/`，生成 `.md`/`.html` 与交互组件，消除线上链接且二次重跑完全幂等 | **PASS** |

*(注：在 Windows 本机安装依赖后，可直接在该目录运行 `python -m unittest discover -s tests -v` 复测上述全部 20 项用例。)*

---

## 4. Windows 实机用户验收测试方案（UAT 清单）

| 用例编号 | 验收项目 | 操作步骤 | 验收标准 | 当前状态 |
| :--- | :--- | :--- | :--- | :--- |
| **UAT-01** | 一键依赖安装 | 双击 `一键运行_Windows.bat` → 选 `[1]` | `notebooklm-py`、`python-docx`、`playwright chromium` 安装无报错 | **待 Windows 实机执行** |
| **UAT-02** | 代理与账号登录 | 选 `[7]` 配代理（若需要）→ 选 `[2]` 登录 Google → 选 `[3]` 列笔记本 | 能列出你的 NotebookLM 笔记本 ID 与中文标题且不乱码 | **待 Windows 实机执行** |
| **UAT-03** | 大规模盘点 | 选 `[4]` 执行 `--dry-run`，输入目标笔记本序号 | 秒级统计并打印 Report/PPT/视频/图解/闪卡/测验精确数量 | **待 Windows 实机执行** |
| **UAT-04** | 全量下载与断点续传 | 选 `[5]` 开始下载；中途按 `Ctrl+C` 停止后再次选 `[5]` | 再次启动后自动跳过已下载文件，不残留 `.part` 或损坏大文件 | **待 Windows 实机执行** |
| **UAT-05** | 审计报表中文检查 | 用 Windows Microsoft Excel 直接双击 `00_下载结果报告.csv` 与 `09_Flashcards/*.csv` | 中文表头与内容显示正常，无乱码；无异常 `failed` 遗漏 | **待 Windows 实机执行** |
| **UAT-06** | Word 超链接与图解 | 用 Microsoft Word 打开 `01_Reports/*.docx`，按住 `Ctrl + 点击` 链接 | 能正常调用本地播放器/PPT 打开对应文件，本地图解清晰嵌入 | **待 Windows 实机执行** |
| **UAT-07** | 全离线 HTML 浏览 | 断开电脑网络，双击 `00_离线浏览总入口.html` 并点进任意 Report | 搜索筛选响应正常，多视频 Report 页面秒开不卡顿，视频/音频可播放 | **待 Windows 实机执行** |
| **UAT-08** | 迁移与 Google Drive 同步 | 将整个输出目录移动到另一盘符，或用 Google Drive 桌面版同步到另一台设备后打开 | 所有相对路径离线链接依然有效，云端目录结构完整 | **待 Windows 实机执行** |

---

## 5. 开发与 Code Review 缺陷修复记录（Defect Log）

| 缺陷编号 | 发现阶段 | 问题描述 | 根因与修复措施 | 验证结果 |
| :--- | :--- | :--- | :--- | :--- |
| **DEF-01** | 静态代码走查 | SDK 列表接口在空笔记本可能返回 `None` 导致 `TypeError` | 对 `sources.list` / `notes.list` / `artifacts.list` / `list_mind_maps` 统一增加 `or []` 兜底 | 已修复 |
| **DEF-02** | 架构走查 | 不同版本 `from_storage()` 可能同步或异步返回 | 新增 `open_client()` 通过 `inspect.isawaitable()` 兼容 | **TC-18 通过** |
| **DEF-03** | 离线化迭代 | 二次重跑可能导致离线资源块重复拼接 | 增加 `99_Raw_Metadata/raw_markdown/` 原始副本并每次基于副本重建 | **TC-14 通过** |
| **DEF-04** | 单元测试运行 | `Counter` 无失败项时不含 `"failed"` 键 | 测试断言规范改为 `.get("failed", 0)` | 已修复 |
| **DEF-05** | Code Review (P1) | 直接写目标路径导致中断后残余损坏大文件被误判为已完成 | `download_single_job()` 改为写入 `.part` 临时文件，校验非空后 `os.replace()` 原子落盘，失败/取消时清理 `.part` | **TC-17 通过** |
| **DEF-06** | Code Review (P1) | `encode_md_url()` 仅转义空格，标题含 `#`/`%`/`(`/`)` 时离线链接 404 或截断 | 改为 `urllib.parse.quote(..., safe="/-_.~")` 并统一在总入口复用 | **TC-15 通过** |
| **DEF-07** | Code Review (P2) | `.bat` 粘贴带引号路径引发双重引号，代理参数未包裹引号 | 在 `:SET_DIR` / `:SET_PROXY` 中剥离引号并用 `--proxy "%PROXY_URL%"` 传参 | 已修复 |
| **DEF-08** | Code Review (P2) | `notebooks.list` / `artifacts.list` 无重试且 `--all` 单本报错会中止全局任务 | 接入 `retry_async()` 并在 `--all` 循环增加单本异常隔离捕获 | **TC-18 通过** |
| **DEF-09** | Code Review (P2) | 规则 C 子串匹配对英文短词易误命中 | 新增 `title_mentioned_in_text()`，英文要求长度 `>=6` 且词边界匹配 | **TC-16 通过** |
| **DEF-10** | Code Review (P2) | Word 正文行内图片语法会残留 `!` 字符 | `append_inline_markdown_runs()` 增加 `![alt](url)` 解析为 `[图片: alt]` 超链接 | **TC-10 通过** |
| **DEF-11** | Code Review (P2) | 单篇 HTML 使用 `preload="metadata"` 导致多视频报告打开 IO 卡顿 | 统一改为 `preload="none"` | **TC-13 通过** |
| **DEF-12** | 实机运行排查 | 原 `.bat` 使用 LF 换行符导致 Windows `cmd.exe` 启动闪退 | 转为 CRLF 换行并提供 `Start_NotebookLM.bat`（v1.1.1） | 已验证（v1.1.1） |
| **DEF-13** | 实机产物核查 | `type=11` 交互式报告启发式提取丢失短数字/公式/缩进，且泄漏 `doc[3]` UUID 与 Prompt | 改用 `parse_interactive_report_ast()` 无损解析 `doc[34][0][0][0]` 并留存 `interactive_raw` | **TC-19 通过** |
| **DEF-14** | 实机产物核查 | 报告内嵌卡片链接指向 `notebooklm.google.com/artifact/` 或堆积在文末，`status=5` 建议卡片缺失标题 | 原位保留 `node[12]` 占位并在原位本地化替换，结合 `gArtLc("")` 拉取建议标题至 `artifacts_suggested_raw.json` | **TC-22 通过** |
| **DEF-15** | 实机产物核查 | `type=4, variant=4` 交互式思维导图误落入 `11_Unknown_Extra/` | 从 `data-app-data` 提取树结构并自动迁移至 `07_MindMaps/`（`.json`/`.md`/`.html`） | **TC-21 / TC-22 通过** |
| **DEF-16** | 实机产物核查 | 闪卡 JSON 为嵌套 `flashcardContentBlock` 结构时导出 CSV 为空 | `extract_flashcard_pairs()` 兼容嵌套块提取文本并输出 `utf-8-sig` CSV | **TC-21 通过** |
| **DEF-17** | 实机批量下载 | 2026-01~02 旧幻灯片服务端 `raw_row[16]` 仅有 PDF 无 PPTX 源，缺失地址触发无效退避重试 | 新增 `is_non_retryable_error()` 与 `load_cached_not_available()` 快速跳过并缓存不可用项 | 已修复并在实机下载/离线重建验证 |

---

## 6. 已知限制与风险提示

1. **正文链接匹配边界**：如果原 Report 里既没有嵌入带资产 ID 的 URL，也没有使用完整资产名称（例如只写了“见上面那个视频”），规则无法仅凭代词精准匹配，但所有媒体文件依然会完整保存在分类子目录与 `00_离线浏览总入口.html` 中可供检索。
2. **旧版幻灯片服务端格式限制**：实测 2026-01~02 期间生成的 29 份旧幻灯片在服务端 `raw_row[16]` 中仅提供 PDF 导出链接、无 PPTX 源，工具会自动跳过 PPTX 无效重试并完整保留 PDF 版本。
3. **Word 对内嵌 MP4 播放的限制**：`.docx` 格式规范本身不支持直接内嵌通用离线 MP4 播放器，因此 `.docx` 采用本地相对路径超链接（`Ctrl+单击` 调用系统播放器打开），而需要直接内嵌播放视频/音频请打开同步生成的同名 **`.html` 离线网页版**。
4. **Google 限流与 Cookie 过期**：一次性下载上千个文件（尤其视频）时建议保持默认 `--concurrency 3` 或调低至 `2`；若中途 Cookie 失效导致批量报错，重新登录后直接重跑即可从断点恢复。
