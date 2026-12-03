# NotebookLM Windows 大规模一键批量下载与全离线浏览方案

本方案专为 **Windows 电脑**设计，基于开源库 `teng-lin/notebooklm-py`，不仅能将包含**几百到上千个文件**（Reports、PPT、视频、音频、知识图解、思维导图、测验、闪卡、笔记、来源清单）的 NotebookLM 笔记本**一次性完整下载到本地**，还会**自动把 Report/Note 里内嵌的 NotebookLM 链接和关联资源转换成本地相对路径**，生成**可 100% 离线阅读、直接播放视频/图解/PPT 的完整离线版本**，并支持无损同步到 Google Drive。

---

## 一、方案核心亮点（为什么这样设计）

1. **内嵌链接自动本地化 + 全离线版本（核心功能）**
   - 下载完成后，脚本会自动扫描每一篇 `Report` 和 `Note` 里的**内嵌 NotebookLM 网址、资产 ID，以及正文中提到的已下载 PPT/视频/图解/闪卡/测验标题**：
     - 自动把原本指向谷歌网页的链接改写为**本地相对路径**（例如 `../04_Videos/xxx.mp4`、`../03_Slides_PPT/xxx.pptx`），并在 Report 文末自动附上 **`📎 本报告关联的本地离线资源`** 索引区。
     - **离线网页版（推荐体验）**：自动为每篇 Report/Note 生成同名 **`.html`** 离线页面（内嵌视频 `<video>` 播放器、音频 `<audio>` 播放器、知识图解大图预览、以及 PPT/闪卡/测验直接跳转卡片），并在笔记本根目录生成 **`00_离线浏览总入口.html`**（支持按分类筛选与关键词实时搜索）。
     - **离线 Word 版**：生成的 **`.docx`** 文档同步保留**可 `Ctrl+单击` 打开本地视频/PPT/闪卡的真实超链接**，本地 PNG 图解也会自动嵌入 Word 正文。
     - **原始备份不丢失**：原始未改写的 Markdown 会备份在 `99_Raw_Metadata/raw_markdown/`，如果中途断网后重新补下载，脚本会基于原始备份重新绑定所有新下载到的文件，**不会重复追加内容**。
     - **迁移不失效**：所有本地链接均采用**相对路径**，把整个文件夹拷贝到其他盘符、U 盘或同步到 Google Drive 后，离线链接依然全部有效。

2. **全类型一次抓全（不靠点网页）**
   - 直接调用 NotebookLM 后台协议拉取整个笔记本的完整清单，覆盖 10 大类产出 + 来源目录 + 元数据：
     - `00_离线浏览总入口.html`：**双击即可离线浏览整个笔记本的统一门户**
     - `00_Sources/`：所有参考来源的网址、标题、ID 清单（`.json` + `.md`）
     - `01_Reports/`：全部 Report（链接已本地化的 `.md` + 带本地超链接的 `.docx` + 带内联播放器的 `.html`）
     - `02_Notes/`：全部手动/保存的笔记（`.md` + `.docx` + `.html`）
     - `03_Slides_PPT/`：全部 PPT 幻灯片（**同时下载 `.pptx` 和 `.pdf`**，方便编辑与存档）
     - `04_Videos/`：全部视频概览 / 电影化视频（`.mp4`）
     - `05_Audio/`：全部音频播客（`.m4a`）
     - `06_Infographics/`：全部知识图解（`.png`）
     - `07_MindMaps/`：全部思维导图（`.json`）
     - `08_Quizzes/`：全部测验题库（`.md` 人类可读版 + `.json` 原始题库）
     - `09_Flashcards/`：全部闪卡（`.md` + `.json` + **Excel/Anki 可直接导入的 `.csv`**）
     - `10_DataTables/`：全部数据表格（`.csv`）
     - `99_Raw_Metadata/`：原始 API 资产元数据、`raw_markdown/` 原始报告备份、`link_rewrite_log.json`（链接转换明细）、`download_manifest.json`

3. **Windows 深度适配 + 大规模断点续传**
   - 强制控制台 UTF-8 输出，CSV 使用 `utf-8-sig`（带 BOM），Windows 下用 Excel 直接双击打开不乱码。
   - 自动清洗非法字符（`<>:"/\|?*`）、规避系统保留名（`CON`、`NUL` 等），并在标题后附加 8 位短 ID，防止重名覆盖与 260 字符路径限制。
   - 默认并发 3 + 失败指数退避重试，中断后直接重跑自动断点续传，并输出 `00_下载结果报告.csv` 核对 100% 完成。

---

## 二、Windows 准备与安装步骤

### 1. 复制工具包到 Windows 空间充足的盘
把整个 `NotebookLM_Windows_Bulk_Downloader` 文件夹复制到 Windows 空间充足的盘（建议 **D 盘**，例如 `D:\NotebookLM_Windows_Bulk_Downloader`，几百个文件含视频通常需要几 GB 到十几 GB 空间）。

### 2. 安装 Python 3.10+（若已安装可跳过）
1. 在 Windows 打开 PowerShell，运行：
   ```powershell
   winget install Python.Python.3.12
   ```
   *(或前往 [python.org/downloads](https://www.python.org/downloads/) 下载安装，安装界面最下方**务必勾选 `Add python.exe to PATH`**)*。
2. 安装后重开命令行窗口，执行 `python --version`，能显示版本号即可。

### 3. 一键安装依赖
双击文件夹里的 **`Start_NotebookLM.bat`**（或同内容的 `一键运行_Windows.bat`），选择 **`[1] 安装 / 更新运行依赖`**，等待自动完成即可。

*(如果想在 PowerShell 里手动安装，执行下面两行)*：
```powershell
pip install -r requirements.txt
playwright install chromium
```

---

## 三、代理设置与登录 Google 账号

### 1. 代理设置（如果你需要代理访问 Google）
- **方法 A（推荐）**：开启代理软件（如 Clash / v2rayN）的 **TUN 模式**。
- **方法 B**：在 `Start_NotebookLM.bat` 菜单中选择 **`[7] 设置/清除 HTTP 代理端口`**，输入本地端口（例如 `http://127.0.0.1:7890`）。
- **方法 C（PowerShell 手动命令）**：直接加参数 `--proxy http://127.0.0.1:7890`。

### 2. 登录 Google 账号（只需登录一次）
在 `Start_NotebookLM.bat` 菜单选 **`[2] 登录 Google 账号`**（或命令行执行）：
- **方式 1（通用推荐）**：`python -m notebooklm login` —— 弹出内置浏览器登录 Google 账号，直到看到 NotebookLM 首页后按终端提示继续。
- **方式 2（Edge 登录）**：`python -m notebooklm login --browser msedge`
- **方式 3（复用本机 Chrome 已登录态）**：`python -m notebooklm login --browser-cookies chrome`

---

## 四、下载与离线浏览流程

### 第 1 步：先只扫描盘点，不下载（`--dry-run`）
在批处理菜单选 **`[4] 仅扫描统计文件数量不下载`**，或运行：
```powershell
python notebooklm_win_bulk_download.py --dry-run --output D:\NotebookLM_Backup
```
核对各类文件总数及硬盘剩余空间。

### 第 2 步：正式一键下载并自动离线化
在批处理菜单选 **`[5] 选择单个笔记本一键下载 + 自动离线化链接/HTML/Word`**，或运行：
```powershell
python notebooklm_win_bulk_download.py --output D:\NotebookLM_Backup
```
*(若已知笔记本 ID，也可直接指定)*：
```powershell
python notebooklm_win_bulk_download.py --notebook 你的笔记本ID --output D:\NotebookLM_Backup
```

### 第 3 步：打开离线版本（不用再去文件夹一个个找）
下载完成后，在批处理菜单选 **`[9] 打开本地下载输出目录`**，进入对应的笔记本文件夹：
1. **直接双击打开 `00_离线浏览总入口.html`**（用 Edge / Chrome 打开即可，完全不需要联网）：
   - 顶部可输入关键词实时搜索，或点击分类按钮筛选 **Reports / PPT / 视频 / 知识图解 / 闪卡 / 测验**；
   - 点开任意 Report 的 **「离线网页版」**，文章正文中所有关联链接都已变成**本地文件链接**，页面底部还会直接嵌好可播放的视频/音频和图解预览图，点击 PPT/测验/闪卡按钮就能直接打开本地文件。
2. **如果你习惯用 Word / Markdown**：
   - 进入 `01_Reports/` 打开对应的 **`.docx`** 或 **`.md`**，文内的本地超链接同样已经全部自动替换好（Word 中按住 `Ctrl + 点击` 链接即可直接调用本机播放器/PPT 打开对应文件）。
3. **核对完整性**：
   - 用 Excel 打开 **`00_下载结果报告.csv`**，若有少量 `failed`，直接再运行一次下载命令即可断点补齐；补齐后脚本会自动重新刷新所有 Report 里的离线链接和 HTML/Word！

---

## 五、常用高级命令速查（PowerShell）

| 使用场景 | 命令示例 |
| :--- | :--- |
| 列出所有笔记本 ID | `python notebooklm_win_bulk_download.py --list` |
| 仅下载指定类型（如只要报告和PPT） | `python notebooklm_win_bulk_download.py --types report,slides` |
| PPT 只下 PPTX（不下 PDF） | `python notebooklm_win_bulk_download.py --slide-format pptx` |
| 关闭自动转 Word（只留 MD 与 HTML） | `python notebooklm_win_bulk_download.py --no-convert-docx` |
| 关闭内嵌链接改写（仅保留原始报告） | `python notebooklm_win_bulk_download.py --no-rewrite-links` |
| 关闭生成离线 HTML 网页版 | `python notebooklm_win_bulk_download.py --no-offline-html` |
| 带代理下载全部笔记本 | `python notebooklm_win_bulk_download.py --all --proxy http://127.0.0.1:7890 --output D:\NotebookLM_Backup` |
| 调低并发防止触发 Google 限流 | `python notebooklm_win_bulk_download.py --concurrency 2` |
| 强制重新覆盖下载并重建所有离线文件 | `python notebooklm_win_bulk_download.py --force` |
| 仅离线重建报告 / Word / HTML / 思维导图（无需联网） | `python notebooklm_win_bulk_download.py --rebuild-offline --output D:\NotebookLM_Backup` |

---

## 六、完整同步到 Google Drive（谷歌硬盘）

几百个文件且包含体积较大的 MP4 视频，**强烈不建议用浏览器网页版 Google Drive 拖拽上传**（极易断掉或漏传）。

**推荐做法：**
1. 安装官方 **[Google Drive 桌面版（Google Drive for Desktop）](https://www.google.com/drive/download/)** 并登录你的 Google 账号。
2. 将本地整个笔记本备份文件夹（例如 `D:\NotebookLM_Backup\你的笔记本名称_xxxxxxxx`）复制到 Google Drive 盘符，或设为同步文件夹。
3. 同步完成后，云端和本地都会完整保留文件夹结构与相对路径；只要把整个文件夹下载到任意电脑，双击 `00_离线浏览总入口.html` 就能完整离线使用。

---

## 七、常见问题排查

1. **提示找不到 `notebooklm` 或登录态失效**
   - 重新选菜单 **`[2] 登录 Google 账号`** 刷新一次登录状态，再重跑下载即可（已下载文件自动跳过）。
2. **下载中途出现大量超时 / `429 Too Many Requests`**
   - 等几分钟后加上 `--concurrency 1` 或 `--concurrency 2` 重跑继续补齐。
3. **之前先下了报告、后来才补全视频，报告里的链接会更新吗？**
   - **会自动更新**。脚本在 `99_Raw_Metadata/raw_markdown/` 保存了原始报告副本，每次重跑都会根据最新下载好的所有本地文件重新生成离线链接、Word 文档和 HTML 页面。
4. **Windows 提示路径过长（极少见）**
   - 请将 `--output` 设置在磁盘根目录的短路径下（如 `D:\NLM_Out`）。
