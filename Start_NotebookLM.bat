@echo off
setlocal enabledelayedexpansion
chcp 65001 >nul
set PYTHONUTF8=1
title NotebookLM Windows 批量下载助手

cd /d "%~dp0"

set "PY_CMD=python"
where python >nul 2>nul
if errorlevel 1 (
    where py >nul 2>nul
    if errorlevel 1 (
        echo [错误] 未检测到 Python，请先安装 Python 3.10+ 并勾选 "Add python.exe to PATH"。
        pause
        exit /b 1
    ) else (
        set "PY_CMD=py -3"
    )
)

set "OUT_DIR=%~dp0NotebookLM_Downloads"
set "PROXY_URL="

:MENU
cls
echo ============================================================================
echo                  NotebookLM Windows 一键批量下载助手
echo ============================================================================
echo  当前保存目录: %OUT_DIR%
if defined PROXY_URL (
    echo  当前代理设置: %PROXY_URL%
) else (
    echo  当前代理设置: 未单独设置（使用系统默认/TUN模式）
)
echo ----------------------------------------------------------------------------
echo   [1] 安装 / 更新运行依赖 (notebooklm-py + python-docx + playwright)
echo   [2] 登录 Google 账号 (选择浏览器)
echo   [3] 查看账号下所有笔记本列表 (--list)
echo   [4] 仅扫描统计文件数量不下载 (--dry-run)
echo   [5] 选择单个笔记本一键下载 + 自动离线化链接/HTML/Word (支持断点续传)
echo   [6] 批量下载全部笔记本 + 自动离线化链接/HTML/Word (--all)
echo   [7] 设置/清除 HTTP 代理端口 (如 127.0.0.1:7890)
echo   [8] 修改本地保存目录
echo   [9] 打开本地下载输出目录 (Windows 资源管理器)
echo   [10] 仅离线重建报告/Word/HTML（无需联网，修复排版与内嵌卡片）
echo   [0] 退出
echo ============================================================================
set /p CHOICE="请输入选项编号并回车: "

if "%CHOICE%"=="1" goto INSTALL
if "%CHOICE%"=="2" goto LOGIN
if "%CHOICE%"=="3" goto LIST_NB
if "%CHOICE%"=="4" goto DRY_RUN
if "%CHOICE%"=="5" goto DOWNLOAD_ONE
if "%CHOICE%"=="6" goto DOWNLOAD_ALL
if "%CHOICE%"=="7" goto SET_PROXY
if "%CHOICE%"=="8" goto SET_DIR
if "%CHOICE%"=="9" goto OPEN_DIR
if "%CHOICE%"=="10" goto REBUILD_OFFLINE
if "%CHOICE%"=="0" exit /b 0
goto MENU

:INSTALL
echo.
echo [1/2] 正在安装依赖包...
%PY_CMD% -m pip install --upgrade pip
%PY_CMD% -m pip install -r requirements.txt
echo.
echo [2/2] 正在安装 Playwright Chromium 浏览器组件（用于登录）...
%PY_CMD% -m playwright install chromium
echo.
echo 依赖安装完成！
pause
goto MENU

:LOGIN
echo.
echo 请选择登录方式:
echo   [1] 默认浏览器弹窗登录 (notebooklm login) [推荐]
echo   [2] 使用 Windows 自带 Edge 登录 (notebooklm login --browser msedge)
echo   [3] 读取本机 Chrome 已登录 Cookie (notebooklm login --browser-cookies chrome)
set /p LOGIN_MODE="请输入 1 / 2 / 3: "
if "%LOGIN_MODE%"=="1" (
    %PY_CMD% -m notebooklm login
) else if "%LOGIN_MODE%"=="2" (
    %PY_CMD% -m notebooklm login --browser msedge
) else if "%LOGIN_MODE%"=="3" (
    %PY_CMD% -m notebooklm login --browser-cookies chrome
) else (
    echo 无效选择。
)
echo.
pause
goto MENU

:LIST_NB
echo.
if defined PROXY_URL (
    %PY_CMD% notebooklm_win_bulk_download.py --list --proxy "%PROXY_URL%"
) else (
    %PY_CMD% notebooklm_win_bulk_download.py --list
)
echo.
pause
goto MENU

:DRY_RUN
echo.
if defined PROXY_URL (
    %PY_CMD% notebooklm_win_bulk_download.py --dry-run --output "%OUT_DIR%" --proxy "%PROXY_URL%"
) else (
    %PY_CMD% notebooklm_win_bulk_download.py --dry-run --output "%OUT_DIR%"
)
echo.
pause
goto MENU

:DOWNLOAD_ONE
echo.
if defined PROXY_URL (
    %PY_CMD% notebooklm_win_bulk_download.py --output "%OUT_DIR%" --proxy "%PROXY_URL%"
) else (
    %PY_CMD% notebooklm_win_bulk_download.py --output "%OUT_DIR%"
)
echo.
pause
goto MENU

:DOWNLOAD_ALL
echo.
echo 即将备份账号下的全部笔记本，若包含大量视频可能耗时较长（支持中途 Ctrl+C 暂停及断点续传）。
set /p CONFIRM="确认开始全部下载？(y/n): "
if /i "%CONFIRM%"=="y" (
    if defined PROXY_URL (
        %PY_CMD% notebooklm_win_bulk_download.py --all --output "%OUT_DIR%" --proxy "%PROXY_URL%"
    ) else (
        %PY_CMD% notebooklm_win_bulk_download.py --all --output "%OUT_DIR%"
    )
)
echo.
pause
goto MENU

:SET_PROXY
echo.
set "NEW_PROXY="
set /p NEW_PROXY="请输入代理地址（例如 http://127.0.0.1:7890 ，留空回车则清除代理）: "
if defined NEW_PROXY set "NEW_PROXY=%NEW_PROXY:"=%"
if "%NEW_PROXY%"=="" (
    set "PROXY_URL="
    set "HTTP_PROXY="
    set "HTTPS_PROXY="
    echo 已清除代理设置。
) else (
    set "PROXY_URL=%NEW_PROXY%"
    set "HTTP_PROXY=%NEW_PROXY%"
    set "HTTPS_PROXY=%NEW_PROXY%"
    echo 已设置代理为: %NEW_PROXY%
)
pause
goto MENU

:SET_DIR
echo.
set "NEW_DIR="
set /p NEW_DIR="请输入新的保存目录路径（例如 D:\NotebookLM_Backup）: "
if defined NEW_DIR set "NEW_DIR=%NEW_DIR:"=%"
if not "%NEW_DIR%"=="" (
    set "OUT_DIR=%NEW_DIR%"
    echo 保存目录已更新为: %OUT_DIR%
)
pause
goto MENU

:OPEN_DIR
if not exist "%OUT_DIR%" mkdir "%OUT_DIR%"
explorer "%OUT_DIR%"
goto MENU

:REBUILD_OFFLINE
echo.
%PY_CMD% notebooklm_win_bulk_download.py --rebuild-offline --output "%OUT_DIR%"
echo.
pause
goto MENU
