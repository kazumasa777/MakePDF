# -*- coding: utf-8 -*-
"""
Document Preview Merger for Windows
- Input 1: root folder containing PDF/Word/PPT/Excel/Visio documents under subfolders
- Input 2: document list Excel/CSV with chapter order
- Output: each document is converted to print-layout PDF, rendered to JPEG, then merged into one PDF

Supported:
  PDF: PyMuPDF
  Word/PPT/Excel: Microsoft Office COM automation
  VSD/VSDX: Visio COM first, then optional Aspose.Diagram plugin

Plugin structure:
  plugins/aspose_diagram/aspose/diagram/...
"""

from __future__ import annotations

import argparse
import csv
import importlib
import os
import re
import shutil
import sys
import tempfile
import traceback
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Dict, Iterable, List, Optional, Tuple

import fitz  # PyMuPDF
from PIL import Image
from openpyxl import load_workbook

SUPPORTED_EXTS = {
    ".pdf",
    ".doc", ".docx",
    ".ppt", ".pptx",
    ".xls", ".xlsx", ".xlsm",
    ".vsd", ".vsdx",
}

OFFICE_EXTS = {
    ".doc", ".docx", ".ppt", ".pptx", ".xls", ".xlsx", ".xlsm",
}

VISIO_EXTS = {".vsd", ".vsdx"}

LogFn = Callable[[str], None]


@dataclass
class DocItem:
    chapter: str
    file_ref: str


def default_log(message: str) -> None:
    print(message, flush=True)


def get_app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def safe_filename(name: str) -> str:
    name = re.sub(r'[\\/:*?"<>|]+', "_", str(name))
    name = re.sub(r"\s+", " ", name).strip()
    return name[:180] if len(name) > 180 else name


def chapter_sort_key(value: str):
    """Sort values such as 1, 1.1, 1.2, 2, 10 naturally."""
    s = str(value).strip()
    parts = re.split(r"(\d+)", s)
    key = []
    for p in parts:
        if p == "":
            continue
        if p.isdigit():
            key.append((0, int(p)))
        else:
            key.append((1, p.lower()))
    return key


def normalize_header(value: object) -> str:
    return str(value or "").strip().lower().replace(" ", "").replace("_", "")


def detect_column(header: List[str], candidates: Iterable[str]) -> Optional[int]:
    norm_candidates = {normalize_header(c) for c in candidates}
    for idx, h in enumerate(header):
        if normalize_header(h) in norm_candidates:
            return idx
    return None


def load_document_list(list_path: Path) -> List[DocItem]:
    ext = list_path.suffix.lower()

    chapter_candidates = ["章番号", "章", "番号", "No", "no", "chapter", "section"]
    file_candidates = ["ファイル名", "ファイル", "相対パス", "パス", "file", "filename", "path", "relativepath"]

    items: List[DocItem] = []

    if ext in {".xlsx", ".xlsm"}:
        wb = load_workbook(list_path, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            raise ValueError("document一覧が空です。")

        header = [str(c or "").strip() for c in rows[0]]
        chapter_col = detect_column(header, chapter_candidates)
        file_col = detect_column(header, file_candidates)

        if chapter_col is None or file_col is None:
            raise ValueError("document一覧の1行目に『章番号』列と『ファイル名』列を用意してください。")

        for row in rows[1:]:
            chapter = row[chapter_col] if chapter_col < len(row) else None
            file_ref = row[file_col] if file_col < len(row) else None
            if chapter is None or file_ref is None:
                continue
            if str(file_ref).strip() == "":
                continue
            items.append(DocItem(chapter=str(chapter).strip(), file_ref=str(file_ref).strip()))

    elif ext == ".csv":
        with list_path.open("r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            if not reader.fieldnames:
                raise ValueError("CSVのヘッダー行が見つかりません。")
            header_map = {normalize_header(h): h for h in reader.fieldnames}
            chapter_key = next((header_map.get(normalize_header(c)) for c in chapter_candidates if normalize_header(c) in header_map), None)
            file_key = next((header_map.get(normalize_header(c)) for c in file_candidates if normalize_header(c) in header_map), None)
            if chapter_key is None or file_key is None:
                raise ValueError("CSVの1行目に『章番号』列と『ファイル名』列を用意してください。")
            for row in reader:
                chapter = row.get(chapter_key, "")
                file_ref = row.get(file_key, "")
                if chapter and file_ref:
                    items.append(DocItem(chapter=str(chapter).strip(), file_ref=str(file_ref).strip()))
    else:
        raise ValueError("document一覧は .xlsx / .xlsm / .csv に対応しています。")

    return sorted(items, key=lambda x: chapter_sort_key(x.chapter))


def build_file_index(root_dir: Path) -> Dict[str, List[Path]]:
    index: Dict[str, List[Path]] = {}
    for p in root_dir.rglob("*"):
        if p.is_file() and p.suffix.lower() in SUPPORTED_EXTS:
            index.setdefault(p.name.lower(), []).append(p)
    return index


def resolve_file(root_dir: Path, file_index: Dict[str, List[Path]], file_ref: str, log: LogFn) -> Optional[Path]:
    ref = Path(file_ref)
    if ref.is_absolute() and ref.exists():
        return ref.resolve()

    candidate = (root_dir / file_ref)
    if candidate.exists():
        return candidate.resolve()

    matches = file_index.get(ref.name.lower(), [])
    if len(matches) == 1:
        return matches[0].resolve()
    if len(matches) > 1:
        log(f"[WARN] 同名ファイルが複数あります。先頭を使用します: {file_ref}")
        for m in matches:
            log(f"       - {m}")
        return matches[0].resolve()
    return None


def setup_aspose_diagram_plugin_path() -> Path:
    app_dir = get_app_dir()
    plugin_dir = app_dir / "plugins" / "aspose_diagram"
    if plugin_dir.exists():
        plugin_dir_str = str(plugin_dir)
        if plugin_dir_str not in sys.path:
            sys.path.insert(0, plugin_dir_str)
    return plugin_dir


def load_aspose_diagram():
    setup_aspose_diagram_plugin_path()
    try:
        return importlib.import_module("aspose.diagram")
    except Exception as e:
        raise RuntimeError(
            "Aspose.Diagram を読み込めませんでした。\n"
            "以下の配置を確認してください。\n"
            "  plugins\\aspose_diagram\\aspose\\diagram\\...\n"
            f"詳細: {e}"
        )


def convert_visio_by_aspose(input_path: Path, output_pdf: Path) -> None:
    ad = load_aspose_diagram()
    try:
        diagram = ad.Diagram(str(input_path))
        diagram.save(str(output_pdf), ad.SaveFileFormat.PDF)
    except Exception as e:
        raise RuntimeError(
            "Aspose.Diagram によるVisio変換に失敗しました。\n"
            f"input : {input_path}\n"
            f"output: {output_pdf}\n"
            f"詳細: {e}"
        )


def office_to_pdf(input_path: Path, output_pdf: Path) -> None:
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    ext = input_path.suffix.lower()

    if ext in {".doc", ".docx"}:
        app = None
        doc = None
        try:
            app = win32com.client.DispatchEx("Word.Application")
            app.Visible = False
            app.DisplayAlerts = 0
            doc = app.Documents.Open(str(input_path), ReadOnly=True)
            doc.ExportAsFixedFormat(str(output_pdf), 17)  # wdExportFormatPDF
        finally:
            if doc is not None:
                doc.Close(False)
            if app is not None:
                app.Quit()

    elif ext in {".ppt", ".pptx"}:
        app = None
        pres = None
        try:
            app = win32com.client.DispatchEx("PowerPoint.Application")
            pres = app.Presentations.Open(str(input_path), WithWindow=False)
            pres.SaveAs(str(output_pdf), 32)  # ppSaveAsPDF
        finally:
            if pres is not None:
                pres.Close()
            if app is not None:
                app.Quit()

    elif ext in {".xls", ".xlsx", ".xlsm"}:
        app = None
        wb = None
        try:
            app = win32com.client.DispatchEx("Excel.Application")
            app.Visible = False
            app.DisplayAlerts = False
            wb = app.Workbooks.Open(str(input_path), ReadOnly=True)
            wb.ExportAsFixedFormat(
                Type=0,  # xlTypePDF
                Filename=str(output_pdf),
                Quality=0,
                IncludeDocProperties=True,
                IgnorePrintAreas=False,
                OpenAfterPublish=False,
            )
        finally:
            if wb is not None:
                wb.Close(False)
            if app is not None:
                app.Quit()
    else:
        raise ValueError(f"Office変換対象外です: {input_path}")


def visio_to_pdf_by_com(input_path: Path, output_pdf: Path) -> None:
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    app = None
    doc = None
    try:
        app = win32com.client.DispatchEx("Visio.Application")
        app.Visible = False
        app.AlertResponse = 7
        doc = app.Documents.OpenEx(str(input_path), 64)  # visOpenRO
        doc.ExportAsFixedFormat(1, str(output_pdf), 1, 0)  # PDF, print intent, all pages
    finally:
        if doc is not None:
            doc.Close()
        if app is not None:
            app.Quit()


def pdf_to_jpegs(input_pdf: Path, image_dir: Path, prefix: str, dpi: int) -> List[Path]:
    image_dir.mkdir(parents=True, exist_ok=True)
    images: List[Path] = []
    doc = fitz.open(str(input_pdf))
    zoom = dpi / 72.0
    matrix = fitz.Matrix(zoom, zoom)
    try:
        for i, page in enumerate(doc):
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            out = image_dir / f"{safe_filename(prefix)}_p{i + 1:04d}.jpg"
            pix.save(str(out))
            images.append(out)
    finally:
        doc.close()
    return images


def images_to_pdf(image_paths: List[Path], output_pdf: Path) -> None:
    if not image_paths:
        raise ValueError("結合対象のJPEGがありません。")
    output_pdf.parent.mkdir(parents=True, exist_ok=True)
    pdf = fitz.open()
    try:
        for img_path in image_paths:
            with Image.open(img_path) as im:
                width, height = im.size
            page = pdf.new_page(width=width, height=height)
            page.insert_image(fitz.Rect(0, 0, width, height), filename=str(img_path))
        pdf.save(str(output_pdf))
    finally:
        pdf.close()


def convert_file_to_images(
    input_path: Path,
    work_dir: Path,
    chapter: str,
    dpi: int,
    visio_mode: str,
    log: LogFn,
) -> List[Path]:
    ext = input_path.suffix.lower()
    prefix = f"{chapter}_{input_path.stem}"
    pdf_dir = work_dir / "pdf"
    img_dir = work_dir / "jpg"
    pdf_dir.mkdir(parents=True, exist_ok=True)
    img_dir.mkdir(parents=True, exist_ok=True)

    if ext == ".pdf":
        source_pdf = input_path
    elif ext in OFFICE_EXTS:
        source_pdf = pdf_dir / f"{safe_filename(prefix)}.pdf"
        office_to_pdf(input_path, source_pdf)
    elif ext in VISIO_EXTS:
        source_pdf = pdf_dir / f"{safe_filename(prefix)}.pdf"
        if visio_mode == "com":
            visio_to_pdf_by_com(input_path, source_pdf)
        elif visio_mode == "aspose":
            convert_visio_by_aspose(input_path, source_pdf)
        elif visio_mode == "skip":
            log(f"[SKIP] VSD/VSDXをスキップしました: {input_path}")
            return []
        else:
            try:
                log("[INFO] Visio COMでVSD/VSDX変換を試行します。")
                visio_to_pdf_by_com(input_path, source_pdf)
            except Exception as e:
                log(f"[WARN] Visio COM変換に失敗しました。Asposeプラグインを試行します: {e}")
                convert_visio_by_aspose(input_path, source_pdf)
    else:
        raise ValueError(f"未対応ファイル形式です: {input_path}")

    return pdf_to_jpegs(source_pdf, img_dir, prefix, dpi)


def run_merge(
    root_dir: Path,
    list_path: Path,
    output_pdf: Path,
    dpi: int = 200,
    visio_mode: str = "auto",
    keep_work: bool = False,
    log: LogFn = default_log,
) -> Tuple[int, int, List[str]]:
    root_dir = root_dir.resolve()
    list_path = list_path.resolve()
    output_pdf = output_pdf.resolve()

    if not root_dir.exists():
        raise FileNotFoundError(f"親フォルダが見つかりません: {root_dir}")
    if not list_path.exists():
        raise FileNotFoundError(f"document一覧が見つかりません: {list_path}")
    if visio_mode not in {"auto", "com", "aspose", "skip"}:
        raise ValueError("visio_mode は auto / com / aspose / skip のいずれかです。")

    app_dir = get_app_dir()
    work_dir = Path(tempfile.mkdtemp(prefix="doc_preview_merger_", dir=str(app_dir)))
    errors: List[str] = []
    all_images: List[Path] = []

    log(f"[INFO] 親フォルダ: {root_dir}")
    log(f"[INFO] document一覧: {list_path}")
    log(f"[INFO] 出力PDF: {output_pdf}")
    log(f"[INFO] DPI: {dpi}")
    log(f"[INFO] Visio mode: {visio_mode}")
    log(f"[INFO] 作業フォルダ: {work_dir}")

    try:
        doc_items = load_document_list(list_path)
        file_index = build_file_index(root_dir)
        log(f"[INFO] document一覧件数: {len(doc_items)}")

        for idx, item in enumerate(doc_items, start=1):
            log("")
            log(f"[INFO] {idx}/{len(doc_items)} 章番号={item.chapter} file={item.file_ref}")
            input_path = resolve_file(root_dir, file_index, item.file_ref, log)
            if input_path is None:
                msg = f"ファイルが見つかりません: {item.file_ref}"
                log(f"[ERROR] {msg}")
                errors.append(msg)
                continue
            try:
                images = convert_file_to_images(input_path, work_dir, item.chapter, dpi, visio_mode, log)
                all_images.extend(images)
                log(f"[OK] JPEG化完了: {len(images)} ページ")
            except Exception as e:
                msg = f"変換失敗: {input_path} / {e}"
                log(f"[ERROR] {msg}")
                errors.append(msg)
                log(traceback.format_exc())

        if not all_images:
            raise RuntimeError("変換できたページがありません。")

        images_to_pdf(all_images, output_pdf)
        log("")
        log(f"[DONE] PDF結合完了: {output_pdf}")
        if errors:
            log(f"[WARN] エラー件数: {len(errors)}")
        return len(all_images), len(errors), errors
    finally:
        if keep_work:
            log(f"[INFO] 作業フォルダを残しました: {work_dir}")
        else:
            shutil.rmtree(work_dir, ignore_errors=True)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="章番号順に各種ドキュメントをJPEG経由で1つのPDFに結合します。")
    parser.add_argument("--root", required=True, help="親フォルダパス")
    parser.add_argument("--list", required=True, help="document一覧.xlsx / .csv")
    parser.add_argument("--out", required=True, help="出力PDFパス")
    parser.add_argument("--dpi", type=int, default=200, help="JPEG化DPI。既定値: 200")
    parser.add_argument("--visio-mode", choices=["auto", "com", "aspose", "skip"], default="auto", help="VSD/VSDX変換方式")
    parser.add_argument("--keep-work", action="store_true", help="作業フォルダを削除せず残す")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    try:
        run_merge(
            root_dir=Path(args.root),
            list_path=Path(args.list),
            output_pdf=Path(args.out),
            dpi=args.dpi,
            visio_mode=args.visio_mode,
            keep_work=args.keep_work,
        )
        return 0
    except Exception as e:
        default_log(f"[FATAL] {e}")
        default_log(traceback.format_exc())
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
