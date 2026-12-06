# NotebookLM Offline Tool (NotebookLM离线工具)

English | [简体中文](./README_CN.md)

[![Platform: Windows 10/11](https://img.shields.io/badge/Platform-Windows%2010%2F11-0078D6)](#)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB)](#step-2-install-python-310)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](./LICENSE)
[![Tests: 20/20](https://img.shields.io/badge/Tests-20%2F20%20Passing-brightgreen)](#testing--engineering-docs)

A Windows-optimized bulk downloader and 100% offline archive builder for **Google NotebookLM**, built on the open-source async client [`teng-lin/notebooklm-py`](https://github.com/teng-lin/notebooklm-py).

Instead of clicking through hundreds of Studio items one by one in a browser, **NotebookLM Offline Tool** downloads your entire notebook in one pass, rewrites embedded `notebooklm.google.com` links and interactive report cards into **relative local paths**, and builds a self-contained **offline HTML portal** plus **Word (`.docx`)** documents that keep working even without an internet connection or after moving the folder to another drive or Google Drive.

---

## Why Use This Tool?

- **One-click full notebook backup**: NotebookLM web UI and Google Takeout do not provide a single-click export for all Studio artifacts inside a notebook. This tool fetches all 11 asset categories in bulk.
- **No more broken online links after export**: Reports and Notes exported manually still point to `https://notebooklm.google.com/...`. This tool automatically rewrites embedded links, artifact IDs, and asset mentions into local relative paths (`../04_Videos/xxx.mp4`, `../03_Slides_PPT/xxx.pptx`, etc.).
- **Lossless interactive report parsing**: Uses a direct AST parser for NotebookLM interactive reports (`type=11`)—preserving LaTeX equations, nested lists, short numeric items, and inline embed cards without leaking raw source UUIDs or prompts.
- **100% offline interactive browsing**: Double-click `00_离线浏览总入口.html` to search and filter across all Reports, PPTs, Videos, Audio, Infographics, Mind Maps, Quizzes, and Flashcards offline—with inline `<video>`/`<audio>` players, flip flashcards, interactive quizzes, collapsible mind maps, and zero-CDN native MathML formulas.
- **Built for Windows reliability**: Forces UTF-8 console output, writes `utf-8-sig` CSVs for Excel without garbled Chinese characters, sanitizes Windows reserved names (`CON`, `NUL`, etc.) and `MAX_PATH` limits, and supports atomic `.part` downloads, concurrency throttling, retries, and resume.
- **100% local & private**: Runs directly on your PC using your own browser login cookies. Nothing is sent to any third-party server.

---

## Supported Asset Types

| Folder | Content | Exported Formats |
| :--- | :--- | :--- |
| `00_Sources/` | Notebook source list (URLs, titles, IDs) | `.json`, `.md` |
| `01_Reports/` | Studio Reports & Interactive Reports | `.md` (localized links), `.docx` (`Ctrl+Click` local links + embedded images + `<m:oMath>`), `.html` (inline players & widgets) |
| `02_Notes/` | Saved & manual Notes | `.md`, `.docx`, `.html` |
| `03_Slides_PPT/` | Slide Decks | `.pptx` + `.pdf` (configurable via `--slide-format`) |
| `04_Videos/` | Video Overviews / Cinematic Videos | `.mp4` |
| `05_Audio/` | Audio Overviews (podcasts) | `.m4a` |
| `06_Infographics/` | Infographics | `.png` |
| `07_MindMaps/` | Mind Maps (standard & interactive `type=4, variant=4`) | `.json`, `.md`, interactive collapsible `.html` |
| `08_Quizzes/` | Quizzes | `.md`, `.json`, interactive `.html` |
| `09_Flashcards/` | Flashcards | `.md`, `.json`, `.csv` (Excel/Anki ready, `utf-8-sig`), interactive flip-card `.html` |
| `10_DataTables/` | Data Tables | `.csv` (`utf-8-sig`) |
| `99_Raw_Metadata/` | Raw API JSONs, `raw_markdown/`, `interactive_raw/`, manifests & logs | `.json`, `.md` |

Plus root-level entry files inside each downloaded notebook folder:
- `00_离线浏览总入口.html` — Searchable offline web portal for the entire notebook
- `00_总目录清单.md` — Markdown directory index
- `00_下载结果报告.csv` — Per-item audit report (`downloaded`, `generated`, `skipped_existing`, `incomplete`, `failed`)

---

## Step-by-Step Guide (Windows)

### Step 1: Download the Tool

**Option A — Download ZIP (Recommended for most users)**
1. Open the [Releases page](https://github.com/jonathanzhan1975/notebooklm-offline-tool/releases) and download **`NotebookLM-Offline-Tool-v2.0.1-Windows.zip`** (or click **`Code` -> `Download ZIP`** on the repository home page).
2. Extract the ZIP to a short path on a drive with plenty of free space (for example `D:\NotebookLM-Offline-Tool`).
   > Tip: Notebooks with many videos can take several GB of disk space. Avoid extracting into `Desktop` or very deep folders.

**Option B — Git Clone**
```powershell
git clone https://github.com/jonathanzhan1975/notebooklm-offline-tool.git
cd notebooklm-offline-tool
```

---

### Step 2: Install Python 3.10+

Skip this step if Python 3.10 or newer is already installed.

1. Open **PowerShell** and run:
   ```powershell
   winget install Python.Python.3.12
   ```
   Or download the installer from [python.org/downloads](https://www.python.org/downloads/) and **make sure to check `Add python.exe to PATH`** at the bottom of the installer before clicking Install.
2. Close and reopen PowerShell, then verify Python is available:
   ```powershell
   python --version
   ```

---

### Step 3: Launch the Menu & Install Dependencies

1. Open the extracted folder and double-click **`Start_NotebookLM.bat`** (or **`一键运行_Windows.bat`**).
   > Note: If Windows SmartScreen displays *"Windows protected your PC"*, click **`More info`** -> **`Run anyway`**.
2. In the menu, type **`1`** and press **Enter** to run **`[1] 安装 / 更新运行依赖`** (Installs `notebooklm-py[browser]`, `python-docx`, and Playwright Chromium).
3. Wait until `依赖安装完成！` appears, then press any key to return to the menu.

*(Optional manual installation in PowerShell)*:
```powershell
pip install -r requirements.txt
playwright install chromium
```

---

### Step 4: Configure a Proxy (Optional)

If your network requires a proxy to access Google NotebookLM:
- **Method A (Recommended)**: Turn on **TUN Mode** in your proxy client (e.g., Clash / v2rayN). No extra configuration is needed in the script.
- **Method B**: In the batch menu, select **`[7]`**, enter your local HTTP proxy address (for example `http://127.0.0.1:7890`), and press **Enter**.
- **Method C (CLI)**: Pass `--proxy http://127.0.0.1:7890` when running `notebooklm_win_bulk_download.py`.

---

### Step 5: Sign In to Your Google Account (One-Time Setup)

1. In the batch menu, select **`[2]`** (`登录 Google 账号`).
2. Choose one of the 3 sign-in methods:
   - **`[1]` Default browser popup (`notebooklm login`) [Recommended]** — Opens Playwright Chromium; sign in to Google until the NotebookLM home page finishes loading, then press Enter in the terminal as instructed.
   - **`[2]` Microsoft Edge (`notebooklm login --browser msedge`)** — Uses your local Edge browser.
   - **`[3]` Reuse Chrome cookies (`notebooklm login --browser-cookies chrome`)** — Reads your existing Chrome login session.
3. Once signed in, the session is saved locally and you do not need to log in again until Google expires the cookies.

---

### Step 6: Preview & Count Assets Before Downloading (`--dry-run`)

1. (Optional) Select **`[8]`** in the menu if you want to change the local output directory (default is `./NotebookLM_Downloads`).
2. Select **`[3]`** to list all notebooks in your account and verify connectivity.
3. Select **`[4]`** to run a **`--dry-run`** scan. This counts all Reports, Slides, Videos, Audio, Infographics, Mind Maps, Quizzes, and Flashcards without downloading anything, so you can confirm disk space requirements.

---

### Step 7: Download & Build the Offline Bundle

1. Select **`[5]`** to interactively choose one or more notebooks to download (enter a number like `1`, comma-separated numbers like `1,2`, or `all`), **or** select **`[6]`** to batch-download every notebook in your account (`--all`).
2. Wait for the download and offline post-processing to finish:
   - Need to pause? Press **`Ctrl+C`** anytime. Next time you run the download, already-downloaded files are automatically skipped (resume support), and all Reports/HTML/Word links are refreshed with any newly downloaded files.
   - Want to verify everything succeeded? Open **`00_下载结果报告.csv`** in Excel. If any items show `failed` due to network timeouts, simply run the download again.

---

### Step 8: Browse 100% Offline

1. In the batch menu, select **`[9]`** to open the download output folder in Windows File Explorer, then open your notebook folder (e.g., `MyNotebook_12345678`).
2. **Double-click `00_离线浏览总入口.html`** to open the offline portal in Edge or Chrome:
   - Filter by category (Reports, Notes, Slides, Videos, Audio, Infographics, Mind Maps, Quizzes, Flashcards, Data Tables, Sources).
   - Search by keyword in real time.
   - Open any Report's offline HTML page to read with native math rendering, inline `<video>`/`<audio>` players, image previews, interactive quizzes, and flip flashcards—no internet required.
3. **Prefer Word or Markdown?** Open `01_Reports/` or `02_Notes/` to access `.docx` (hold **`Ctrl + Click`** on any link to open the local video, PPT, or infographic) and `.md` files.
4. **Offline rebuild (`[10]` / `--rebuild-offline`)**: If you later copy or update files locally and want to regenerate `.md` / `.docx` / `.html` / mind maps without going online, select **`[10]`** in the menu.

---

### Step 9 (Optional): Sync to Google Drive or Move to Another Drive

Because all generated links use **relative paths**, you can freely copy the entire notebook folder to an external SSD, USB drive, or another PC and `00_离线浏览总入口.html` will continue working.

If backing up to Google Drive, install **[Google Drive for Desktop](https://www.google.com/drive/download/)** rather than dragging hundreds of files into the web browser.

---

## Output Folder Structure

```text
NotebookLM_Downloads/
└── YourNotebookName_xxxxxxxx/
    ├── 00_离线浏览总入口.html         # Master searchable offline portal (double-click to open)
    ├── 00_总目录清单.md               # Markdown catalog index
    ├── 00_下载结果报告.csv            # Excel-compatible audit report (utf-8-sig)
    ├── 00_Sources/                    # Source URLs, titles & IDs (.json, .md)
    ├── 01_Reports/                    # Reports (.md, .docx, .html)
    ├── 02_Notes/                      # Notes (.md, .docx, .html)
    ├── 03_Slides_PPT/                 # Slide decks (.pptx, .pdf)
    ├── 04_Videos/                     # Video overviews (.mp4)
    ├── 05_Audio/                      # Audio podcasts (.m4a)
    ├── 06_Infographics/               # Infographics (.png)
    ├── 07_MindMaps/                   # Mind maps (.json, .md, .html)
    ├── 08_Quizzes/                    # Quizzes (.md, .json, .html)
    ├── 09_Flashcards/                 # Flashcards (.md, .json, .csv, .html)
    ├── 10_DataTables/                 # Data tables (.csv)
    └── 99_Raw_Metadata/               # API snapshots, raw_markdown/, interactive_raw/, logs
```

---

## CLI Reference (PowerShell)

You can run `notebooklm_win_bulk_download.py` directly from PowerShell for automation or custom workflows:

| Scenario | Command Example |
| :--- | :--- |
| List all notebooks | `python notebooklm_win_bulk_download.py --list` |
| Dry-run inventory scan | `python notebooklm_win_bulk_download.py --dry-run --output D:\NotebookLM_Backup` |
| Interactive notebook picker | `python notebooklm_win_bulk_download.py --output D:\NotebookLM_Backup` |
| Download specific notebook ID(s) | `python notebooklm_win_bulk_download.py --notebook <NOTEBOOK_ID> --output D:\NotebookLM_Backup` |
| Download all notebooks with proxy | `python notebooklm_win_bulk_download.py --all --proxy http://127.0.0.1:7890 --output D:\NotebookLM_Backup` |
| Download only Reports & Slides | `python notebooklm_win_bulk_download.py --types report,slides` |
| Download PPTX only (skip PDF) | `python notebooklm_win_bulk_download.py --slide-format pptx` |
| Lower concurrency (avoid rate limits) | `python notebooklm_win_bulk_download.py --concurrency 2 --retries 5` |
| Skip Word (`.docx`) conversion | `python notebooklm_win_bulk_download.py --no-convert-docx` |
| Skip link localization | `python notebooklm_win_bulk_download.py --no-rewrite-links` |
| Skip offline HTML generation | `python notebooklm_win_bulk_download.py --no-offline-html` |
| Force overwrite existing files | `python notebooklm_win_bulk_download.py --force` |
| Offline-only rebuild (no internet) | `python notebooklm_win_bulk_download.py --rebuild-offline --output D:\NotebookLM_Backup` |
| Custom auth storage file | `python notebooklm_win_bulk_download.py --storage path\to\storage_state.json` |

---

## Troubleshooting

1. **Login failed or session expired**: Run menu `[2]` (`python -m notebooklm login`) again to refresh cookies, then re-run the download. Existing files will be skipped automatically.
2. **Timeouts or `429 Too Many Requests`**: Wait a few minutes and re-run with `--concurrency 1` or `--concurrency 2`.
3. **Some older slides only download `.pdf` without `.pptx`**: Certain legacy NotebookLM slide decks only provide PDF on the server side (`raw_row[16]`). The tool automatically detects this (`not_available`) and skips pointless retries.
4. **Windows path length issues**: Extract the tool and set `--output` near a drive root (e.g., `D:\NLM_Out`).
5. **Windows SmartScreen warning on `.bat` files**: Click `More info` -> `Run anyway` (all batch scripts are plain-text and inspectable).

---

## Testing & Engineering Docs

Run the automated `unittest` suite (20 tests covering Windows path sanitization, AST parsing, MathML/OOXML conversion, link rewriting, atomic downloads, offline rebuild, and end-to-end pipeline):

```powershell
python -m unittest discover -s tests -v
```

Additional documentation included in this repository:
- [CHANGELOG.md](./CHANGELOG.md) — Release history (`v1.1.0` ~ `v2.0.1`)
- [Windows完整使用方案.md](./Windows完整使用方案.md) — Detailed Chinese user guide & Google Drive sync tips
- [01_项目背景与用户需求规格说明书_URD.md](./docs/01_项目背景与用户需求规格说明书_URD.md) — User Requirements Document (URD)
- [02_系统架构与详细设计说明书_SAD.md](./docs/02_系统架构与详细设计说明书_SAD.md) — System Architecture & Detailed Design (SAD)
- [03_测试方案与测试结果报告_TestReport.md](./docs/03_测试方案与测试结果报告_TestReport.md) — Test Plan & Test Report

---

## Disclaimer & License

- Built on top of [`teng-lin/notebooklm-py`](https://github.com/teng-lin/notebooklm-py) and [`python-docx`](https://python-docx.readthedocs.io/).
- This is an unofficial community tool and is not affiliated with or endorsed by Google. Please respect Google's Terms of Service and only back up notebooks you own or have permission to archive.
- Released under the [MIT License](./LICENSE).
