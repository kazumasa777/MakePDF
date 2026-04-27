@echo off
setlocal EnableExtensions EnableDelayedExpansion

REM ============================================================
REM Document Preview Merger GUI EXE build script for Windows
REM - Builds one-folder EXE with PyInstaller
REM - Aspose.Diagram is optional:
REM     1) If installed in the build Python, it is bundled by --collect-all aspose
REM     2) If not installed, build still continues and plugins\aspose_diagram can be copied later
REM ============================================================

cd /d "%~dp0"

set APP_NAME=DocumentPreviewMerger
set ENTRY=doc_preview_merger_gui.py
set CORE=doc_preview_merger.py
set PLUGIN_DIR=plugins
set ASPOSE_PLUGIN_DIR=plugins\aspose_diagram

if not exist "%ENTRY%" (
    echo [ERROR] %ENTRY% が見つかりません。このbatを %ENTRY% と同じフォルダに置いて実行してください。
    pause
    exit /b 1
)

if not exist "%CORE%" (
    echo [ERROR] %CORE% が見つかりません。このbatを %CORE% と同じフォルダに置いて実行してください。
    pause
    exit /b 1
)

if not exist "%PLUGIN_DIR%" mkdir "%PLUGIN_DIR%"
if not exist "%ASPOSE_PLUGIN_DIR%" mkdir "%ASPOSE_PLUGIN_DIR%"

py -3 --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python が見つかりません。開発PCで Python 3.x をインストールしてから実行してください。
    pause
    exit /b 1
)

py -3 -m pip install -r requirements.txt
if errorlevel 1 (
    echo [ERROR] requirements.txt のインストールに失敗しました。
    pause
    exit /b 1
)

py -3 -m PyInstaller --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] PyInstaller が見つかりません。
    pause
    exit /b 1
)

set ASPOSE_ARGS=
py -3 -c "import aspose.diagram" >nul 2>&1
if errorlevel 1 (
    echo [INFO] aspose.diagram はこのPython環境に未導入です。
    echo [INFO] EXE作成は継続します。Asposeを使う場合は配布フォルダに plugins\aspose_diagram を配置してください。
) else (
    echo [INFO] aspose.diagram を検出しました。EXEに同梱します。
    set ASPOSE_ARGS=--collect-all aspose
)

if exist "build" rmdir /s /q "build"
if exist "dist\%APP_NAME%" rmdir /s /q "dist\%APP_NAME%"
if exist "%APP_NAME%.spec" del /q "%APP_NAME%.spec"

py -3 -m PyInstaller ^
  --noconsole ^
  --onedir ^
  --clean ^
  --name "%APP_NAME%" ^
  --hidden-import doc_preview_merger ^
  --hidden-import openpyxl ^
  --hidden-import fitz ^
  --hidden-import PIL ^
  --hidden-import win32com.client ^
  --hidden-import pythoncom ^
  --add-data "plugins;plugins" ^
  !ASPOSE_ARGS! ^
  "%ENTRY%"

if errorlevel 1 (
    echo [ERROR] EXE化に失敗しました。上記ログを確認してください。
    pause
    exit /b 1
)

if not exist "dist\%APP_NAME%\plugins" mkdir "dist\%APP_NAME%\plugins"
if not exist "dist\%APP_NAME%\plugins\aspose_diagram" mkdir "dist\%APP_NAME%\plugins\aspose_diagram"

echo Put Aspose.Diagram package here. > "dist\%APP_NAME%\plugins\aspose_diagram\PUT_ASPOSE_HERE.txt"
echo Required structure: plugins\aspose_diagram\aspose\diagram\... >> "dist\%APP_NAME%\plugins\aspose_diagram\PUT_ASPOSE_HERE.txt"

if exist "ASPOSE_PLUGIN_README.txt" copy /Y "ASPOSE_PLUGIN_README.txt" "dist\%APP_NAME%\ASPOSE_PLUGIN_README.txt" >nul
if exist "README.txt" copy /Y "README.txt" "dist\%APP_NAME%\README.txt" >nul


echo.
echo [OK] EXE作成が完了しました。
echo     dist\%APP_NAME%\%APP_NAME%.exe
echo.
echo [NOTE] オフライン配布時は dist\%APP_NAME% フォルダ一式をコピーしてください。
echo [NOTE] Asposeを外部プラグインで使う場合は、以下に aspose フォルダ一式を配置してください。
echo     dist\%APP_NAME%\plugins\aspose_diagram\aspose\diagram\...
echo.
pause
exit /b 0
