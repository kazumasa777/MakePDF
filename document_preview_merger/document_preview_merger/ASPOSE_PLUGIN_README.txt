Aspose.Diagram 外部プラグイン配置手順
====================================

このツールは、Aspose.Diagram を外部プラグインとして読み込める構成です。

配置先
------
EXE配布フォルダの以下に配置してください。

  plugins\aspose_diagram\aspose\diagram\...

正しい配置例
------------

  DocumentPreviewMerger
  ├─ DocumentPreviewMerger.exe
  └─ plugins
     └─ aspose_diagram
        └─ aspose
           └─ diagram
              ├─ __init__.py
              └─ ...

重要
----
Pythonから以下が成立する構成にしてください。

  import aspose.diagram

NG例
----
以下はNGです。

  plugins\aspose_diagram\diagram\...

理由:
  import aspose.diagram が成立しないためです。

動作方式
--------
VSD/VSDX変換方式が auto の場合:
1. Visio COMを試します
2. 失敗した場合、plugins\aspose_diagram から Aspose.Diagram を読み込みます

VSD/VSDX変換方式が aspose の場合:
- 最初からAspose.Diagramのみ使います

注意
----
Aspose.Diagramは商用ライブラリです。
再配布条件、ライセンスファイル配置、利用可能バージョンは、契約・ライセンス条件を確認してください。
