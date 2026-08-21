# -*- coding: utf-8 -*-
"""
Excel(.xlsx / .xlsm / .xls)とWord(.docx / .docm / .doc)をPDFに変換するスクリプト

変換方式:
  ローカルにインストールされたMicrosoft Excel/Wordを裏で起動し(pywin32のCOM経由)、
  各ファイルを開いて ExportAsFixedFormat でPDFに書き出す。
  実際のExcel/Wordでレンダリングするため、印刷設定・改ページ・結合セルなどを含めて
  画面表示や印刷結果と同じ見た目のPDFになる。
  (Windows専用。実行PCにExcel/Wordがインストールされている必要がある)

  対象フォルダ内にExcelファイルしか無い場合はExcelだけを起動し、Wordファイルが
  無ければWordは起動しない(両方混在する場合のみ両方起動する)。

  ExportAsFixedFormatはアプリの印刷ページ割り(UsedRangeや印刷範囲の設定次第で
  実データの外側まで印刷対象になる)をそのまま使うため、文字も画像も無い
  真っ白なページが混ざることがある。これを避けるため、変換後にPDF側を
  PyMuPDFで解析し、テキスト・画像・図形のいずれも無いページを自動削除する。
  (Excel/Word共通の後処理として適用される)

使い方:
  1ファイルを変換:
    python office_to_pdf.py 対象ファイル.xlsx [出力先フォルダ]
    python office_to_pdf.py 対象ファイル.docx [出力先フォルダ]

  フォルダ内を一括変換(サブフォルダは対象外):
    python office_to_pdf.py 対象フォルダ [出力先フォルダ]
    ※出力先フォルダ省略時は、対象フォルダの直下に "PDF" フォルダを作成する

対応拡張子: .xlsx, .xlsm, .xls, .docx, .docm, .doc
"""

import sys
from pathlib import Path

import pymupdf as fitz
import win32com.client as win32

EXCEL_EXTS = {".xlsx", ".xlsm", ".xls"}
WORD_EXTS = {".docx", ".docm", ".doc"}
TARGET_EXTS = EXCEL_EXTS | WORD_EXTS

XL_TYPE_PDF = 0  # xlTypePDF
WD_EXPORT_FORMAT_PDF = 17  # wdExportFormatPDF
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3  # マクロを一切実行しない


def _page_is_blank(page: "fitz.Page") -> bool:
    """テキスト・画像・図形のいずれも無いページかどうかを判定する"""
    if page.get_text().strip():
        return False
    if page.get_images():
        return False
    if page.get_drawings():
        return False
    return True


def remove_blank_pages(pdf_path: Path) -> int:
    """PDF内の完全に空白なページを削除する。削除したページ数を返す"""
    doc = fitz.open(str(pdf_path))
    try:
        keep = [i for i in range(doc.page_count) if not _page_is_blank(doc[i])]
        removed = doc.page_count - len(keep)
        if removed == 0 or not keep:
            return 0
        doc.select(keep)
        tmp_path = pdf_path.with_suffix(".tmp.pdf")
        doc.save(str(tmp_path))
    finally:
        doc.close()
    tmp_path.replace(pdf_path)
    return removed


def convert_excel_to_pdf(excel_app, src_path: Path, dst_path: Path) -> int:
    """起動済みのExcelアプリケーションを使って1ファイルをPDFに変換する。
    空白ページを削除した件数を返す"""
    wb = excel_app.Workbooks.Open(str(src_path), ReadOnly=True)
    try:
        wb.ExportAsFixedFormat(XL_TYPE_PDF, str(dst_path))
    finally:
        wb.Close(SaveChanges=False)
    return remove_blank_pages(dst_path)


def convert_word_to_pdf(word_app, src_path: Path, dst_path: Path) -> int:
    """起動済みのWordアプリケーションを使って1ファイルをPDFに変換する。
    空白ページを削除した件数を返す"""
    doc = word_app.Documents.Open(str(src_path), ReadOnly=True)
    try:
        doc.ExportAsFixedFormat(str(dst_path), WD_EXPORT_FORMAT_PDF)
    finally:
        doc.Close(SaveChanges=False)
    return remove_blank_pages(dst_path)


CONVERTERS = {
    "excel": convert_excel_to_pdf,
    "word": convert_word_to_pdf,
}


def app_kind(path: Path) -> str:
    return "excel" if path.suffix.lower() in EXCEL_EXTS else "word"


def start_app(kind: str):
    prog_id = "Excel.Application" if kind == "excel" else "Word.Application"
    app = win32.DispatchEx(prog_id)
    app.Visible = False
    if kind == "excel":
        app.DisplayAlerts = False
        app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
    else:
        app.DisplayAlerts = 0  # wdAlertsNone
        app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
    return app


def collect_targets(src: Path) -> list[Path]:
    """変換対象ファイルの一覧を返す(単一ファイル指定/フォルダ指定の両方に対応)"""
    if src.is_file():
        return [src]
    return sorted(
        p for p in src.iterdir()
        if p.is_file() and p.suffix.lower() in TARGET_EXTS and not p.name.startswith("~$")
    )


def run(src: Path, dst_dir: Path) -> None:
    targets = collect_targets(src)
    if not targets:
        print(f"変換対象のExcel/Wordファイルが見つかりません: {src}")
        return

    dst_dir.mkdir(parents=True, exist_ok=True)
    apps = {}
    ok, ng = 0, 0
    try:
        for path in targets:
            kind = app_kind(path)
            pdf_path = dst_dir / (path.stem + ".pdf")
            print(f"変換中: {path.name} -> {pdf_path.name}")
            try:
                if kind not in apps:
                    apps[kind] = start_app(kind)
                removed = CONVERTERS[kind](apps[kind], path, pdf_path)
                if removed:
                    print(f"  空白ページ {removed} 件を削除")
                ok += 1
            except Exception as e:
                print(f"  失敗: {path.name} ({e})")
                ng += 1
    finally:
        for app in apps.values():
            app.Quit()

    print(f"\n完了: 成功 {ok} 件 / 失敗 {ng} 件 -> 出力先: {dst_dir}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("使い方: python office_to_pdf.py 対象ファイルまたはフォルダ [出力先フォルダ]")
        sys.exit(1)

    src = Path(sys.argv[1])
    if not src.exists():
        print(f"指定されたパスが見つかりません: {src}")
        sys.exit(1)
    # Excel/WordのCOM側は相対パスを自身の作業フォルダ基準で解釈するため、絶対パスに変換する
    src = src.resolve()

    if len(sys.argv) >= 3:
        dst_dir = Path(sys.argv[2]).resolve()
    elif src.is_dir():
        dst_dir = src / "PDF"
    else:
        dst_dir = src.parent

    run(src, dst_dir)
