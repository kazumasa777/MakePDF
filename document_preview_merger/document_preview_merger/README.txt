Document Preview Merger
=======================

目的
----
親フォルダ配下の PDF / Word / PowerPoint / Excel / Visio ファイルを、document一覧の章番号順に並べ、
各ファイルを印刷レイアウト相当でPDF化し、ページをJPEG化したうえで、1つのPDFに結合します。

Windows専用です。
Linux実装は入れていません。

同梱ファイル
------------
- doc_preview_merger.py      : CLI本体
- doc_preview_merger_gui.py  : GUI本体
- requirements.txt           : 開発PC用Python依存ライブラリ
- build_exe.bat              : EXE化用バッチ
- run_cli_sample.bat         : CLI実行サンプル
- ASPOSE_PLUGIN_README.txt   : Aspose.Diagramプラグイン配置説明
- plugins/aspose_diagram/    : Aspose外部プラグイン配置先
- sample_document_list_sample.csv : document一覧サンプル

必要なもの
----------
1. PDFのみ処理する場合
   - Pythonライブラリのみで処理可能

2. Word / PowerPoint / Excel を処理する場合
   - Microsoft Office がインストールされているWindows PCが必要
   - Word / PowerPoint / Excel のCOM自動化を使用します

3. VSD / VSDX を処理する場合
   - 優先: Microsoft Visio がインストールされていること
   - 代替: plugins\aspose_diagram に Aspose.Diagram を配置すること

実行方法 GUI
------------
開発PCでは以下を実行します。

  py -3 doc_preview_merger_gui.py

画面で以下を指定します。
- 親フォルダ
- document一覧.xlsx または csv
- 出力PDF
- DPI
- VSD/VSDX変換方式

VSD/VSDX変換方式
----------------
- auto   : Visio COMを試し、失敗したらAsposeプラグインを試します
- com    : Visio COMのみ使います
- aspose : Aspose.Diagramプラグインのみ使います
- skip   : VSD/VSDXをスキップします

実行方法 CLI
------------

  py -3 doc_preview_merger.py ^
    --root "C:\work\documents" ^
    --list "C:\work\document_list.xlsx" ^
    --out "C:\work\merged_output.pdf" ^
    --dpi 200 ^
    --visio-mode auto

EXE化
-----
開発PCで以下を実行します。

  build_exe.bat

完了後、以下にEXEが作成されます。

  dist\DocumentPreviewMerger\DocumentPreviewMerger.exe

オフラインPCへ配布する場合は、以下フォルダ一式をコピーしてください。

  dist\DocumentPreviewMerger

document一覧の形式
------------------
ExcelまたはCSVの1行目に以下の列を用意してください。

  章番号, ファイル名

例:

  章番号 | ファイル名
  1      | 01_概要.pdf
  2      | 設計書.xlsx
  3.1    | docs\詳細設計.docx
  3.2    | diagram.vsdx

ファイル名は以下のいずれでも指定可能です。
- ファイル名のみ
- 親フォルダからの相対パス
- 絶対パス

注意点
------
- Excelは各シートの印刷範囲、改ページ、倍率、縦横設定に依存します。
- Word/PPT/Excelの印刷プレビュー再現にはOffice COMを使います。
- VSD/VSDXをVisioなしで処理するにはAspose.Diagram等の変換エンジンが必要です。
- Aspose.Diagramの再配布可否はライセンス条件を確認してください。
