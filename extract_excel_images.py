# -*- coding: utf-8 -*-
"""
Excelファイル(.xlsx / .xlsm)に挿入された画像を一括抽出するスクリプト

対応する画像の挿入方式:
  1. 従来型の図の挿入(DrawingML): xl/drawings/drawingN.xml にアンカーされた画像
     (グループ化された図形の中の画像も再帰的に拾う)
  2. セルに図を挿入(RichData / セル内画像): Excel365以降の「セルに図を挿入」機能で
     挿入された画像。xl/richData 以下と xl/metadata.xml の vm 属性を介してセルに
     紐づいている。openpyxlの画像モデル(ws._images)では一切認識されないため、
     xlsxをZIPとして直接パースして復元する。
  3. 上記いずれにも紐づかない画像: xl/media 配下に残っている画像は、位置不明のまま
     取り漏らさずに抽出する(未知の挿入方式・孤立した画像に対するフォールバック)。

出力:
  1. 画像ファイル: {連番}_{シート名}_{セル位置}.{拡張子}  例: 01_設計書_B5.png
     (設計書に貼り込まれた説明図やスクリーンショットの抽出を想定)
  2. index.xlsx : 連番 / シート名 / セル位置 / 周辺テキスト の4列一覧

周辺テキストの収集ロジック:
  画像が占めるセル範囲(バウンディングボックス)を推定し、
  その範囲を中心に上下・左右に非空セルを探索する。
  同じ行を最優先し、次に近い行を拾う順で連結し、最大200字で切り詰めて格納する。
  (台帳形式のシートでは同じ行の他列が最も関連性の高い情報になりやすいため)

使い方:
  python extract_excel_images.py 対象ファイル.xlsx [出力先フォルダ]
  ※出力先フォルダ省略時は「extracted_images」を作成
"""

import posixpath
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter, column_index_from_string

# ---------------------------------------------------------------
# 設定値(必要に応じて変更してください)
# ---------------------------------------------------------------
TEXT_MAX_LEN = 200      # 周辺テキストの最大文字数
SEARCH_ROWS = 5         # 画像の範囲から上下方向に探索する行数(対称)
SEARCH_COLS = 5         # 画像の範囲から左右方向に探索する列数(対称)
DEFAULT_ROW_PX = 20     # 画像サイズから行数を推定する際の1行の高さ(px)
DEFAULT_COL_PX = 64     # 同じく1列の幅(px)
FILENAME_INVALID = re.compile(r'[\\/:*?"<>|\r\n\t]')  # ファイル名に使えない文字
EMU_PER_PX = 9525  # 1px = 9525 EMU(Office内部単位)
KNOWN_EXTS = {"png", "jpg", "jpeg", "gif", "bmp", "emf", "wmf", "tif", "tiff"}

NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "xlrd": "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata",
    "rvrel": "http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def qn(ns: str, tag: str) -> str:
    """名前空間付きタグ名 '{uri}tag' を返す"""
    return f"{{{NS[ns]}}}{tag}"


def sanitize(name: str, max_len: int = 30) -> str:
    """ファイル名に使えない文字を除去し、長すぎる場合は切り詰める"""
    name = FILENAME_INVALID.sub("", str(name)).strip()
    return name[:max_len] if name else "無題"


def detect_ext(data: bytes) -> str:
    """画像バイナリの先頭バイトから拡張子を判定する(ファイル名から判定できない場合の保険)"""
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return "png"
    if data[:3] == b"\xff\xd8\xff":
        return "jpg"
    if data[:6] in (b"GIF87a", b"GIF89a"):
        return "gif"
    if data[:2] == b"BM":
        return "bmp"
    if data[:4] == b"\x01\x00\x00\x00":
        return "emf"
    if data[:4] == b"II*\x00" or data[:4] == b"MM\x00*":
        return "tif"
    return "png"  # 判定不能時はpng扱い


def guess_ext(media_path: str, data: bytes) -> str:
    """xl/media内の実ファイル名から拡張子を推定し、不明な場合はバイナリを解析する"""
    suffix = Path(media_path).suffix.lstrip(".").lower()
    if suffix == "jpeg":
        suffix = "jpg"
    if suffix in KNOWN_EXTS:
        return suffix
    return detect_ext(data)


# ---------------------------------------------------------------
# OOXMLパッケージ(zip)を直接読み解くためのヘルパー
# ---------------------------------------------------------------

def read_xml(zf: zipfile.ZipFile, path: str) -> ET.Element:
    return ET.fromstring(zf.read(path))


def read_rels(zf: zipfile.ZipFile, rels_path: str) -> dict:
    """.rels ファイルを {Id: Target} の辞書として読む(存在しなければ空辞書)"""
    if rels_path not in zf.namelist():
        return {}
    root = read_xml(zf, rels_path)
    return {rel.get("Id"): rel.get("Target") for rel in root.findall(qn("pr", "Relationship"))}


def rels_path_for(part_path: str) -> str:
    """あるパートの.relsファイルパスを返す
    例: xl/worksheets/sheet1.xml -> xl/worksheets/_rels/sheet1.xml.rels"""
    base = posixpath.dirname(part_path)
    name = posixpath.basename(part_path)
    return posixpath.join(base, "_rels", f"{name}.rels")


def resolve_target(part_path: str, target: str) -> str:
    """.rels内のTarget(パート基準の相対パス)を絶対パートパスに変換する"""
    if target.startswith("/"):
        return target.lstrip("/")
    base = posixpath.dirname(part_path)
    return posixpath.normpath(posixpath.join(base, target))


def build_sheet_paths(zf: zipfile.ZipFile) -> dict:
    """workbook.xml + workbook.xml.rels から {シート名: 'xl/worksheets/sheetN.xml'} を作る"""
    wb_root = read_xml(zf, "xl/workbook.xml")
    rels = read_rels(zf, "xl/_rels/workbook.xml.rels")
    mapping = {}
    for sheet in wb_root.findall(f"{qn('main', 'sheets')}/{qn('main', 'sheet')}"):
        name = sheet.get("name")
        rid = sheet.get(qn("r", "id"))
        target = rels.get(rid)
        if name and target:
            mapping[name] = resolve_target("xl/workbook.xml", target)
    return mapping


# ---------------------------------------------------------------
# 1. 従来型の図の挿入(DrawingML)からの画像抽出
# ---------------------------------------------------------------

def anchor_bounds(anchor_el: ET.Element):
    """twoCellAnchor / oneCellAnchor 要素から (row1, col1, row2, col2) を1始まりで返す。
    absoluteAnchorなどfromを持たない場合は None(位置不明)"""
    frm = anchor_el.find(qn("xdr", "from"))
    if frm is None:
        return None
    row1 = int(frm.find(qn("xdr", "row")).text) + 1
    col1 = int(frm.find(qn("xdr", "col")).text) + 1

    to = anchor_el.find(qn("xdr", "to"))
    if to is not None:  # TwoCellAnchor: 終端セルが記録されている
        row2 = int(to.find(qn("xdr", "row")).text) + 1
        col2 = int(to.find(qn("xdr", "col")).text) + 1
        return row1, col1, row2, col2

    ext = anchor_el.find(qn("xdr", "ext"))  # OneCellAnchor: 画像サイズから占有範囲を推定
    if ext is not None:
        h_px = int(ext.get("cy", 0)) / EMU_PER_PX
        w_px = int(ext.get("cx", 0)) / EMU_PER_PX
        row2 = row1 + max(0, int(h_px / DEFAULT_ROW_PX))
        col2 = col1 + max(0, int(w_px / DEFAULT_COL_PX))
        return row1, col1, row2, col2

    return row1, col1, row1, col1


def extract_drawing_images(zf: zipfile.ZipFile, sheet_path: str) -> list:
    """シートに紐づくdrawingN.xmlから [(bounds, media_path), ...] を返す。
    グループ化された図形(xdr:grpSp)の中の画像も .iter() で再帰的に拾う。"""
    sheet_root = read_xml(zf, sheet_path)
    drawing_el = sheet_root.find(qn("main", "drawing"))
    if drawing_el is None:
        return []

    sheet_rels = read_rels(zf, rels_path_for(sheet_path))
    rid = drawing_el.get(qn("r", "id"))
    target = sheet_rels.get(rid)
    if not target:
        return []
    drawing_path = resolve_target(sheet_path, target)
    if drawing_path not in zf.namelist():
        return []

    drawing_rels = read_rels(zf, rels_path_for(drawing_path))
    drawing_root = read_xml(zf, drawing_path)

    results = []
    for anchor_tag in ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor"):
        for anchor_el in drawing_root.findall(qn("xdr", anchor_tag)):
            bounds = anchor_bounds(anchor_el)
            for blip in anchor_el.iter(qn("a", "blip")):
                embed_rid = blip.get(qn("r", "embed"))
                if not embed_rid:
                    continue
                blip_target = drawing_rels.get(embed_rid)
                if not blip_target:
                    continue
                media_path = resolve_target(drawing_path, blip_target)
                results.append((bounds, media_path))
    return results


# ---------------------------------------------------------------
# 2. セルに図を挿入(RichData / セル内画像)からの画像抽出
# ---------------------------------------------------------------

def build_vm_to_media(zf: zipfile.ZipFile) -> dict:
    """xl/metadata.xml の vm属性(セルの値メタデータ番号, 1始まり) から
    実際の画像パート(xl/media/...)への対応表を作る。
    RichData形式(セルに図を挿入)が使われていないファイルでは空辞書を返す。

    たどる経路:
      cell vm -> valueMetadata/bk[vm-1] の rc(type, value)
              -> futureMetadata(該当type名)/bk[value] の xlrd:rvb i
              -> rdrichvalue.xml の rv[i] (構造が _localImage の場合のみ画像を持つ)
              -> その先頭の値 = richValueRel.xml の rel[N] (0始まり)
              -> r:id -> richValueRel.xml.rels -> xl/media/... のパス
    """
    names = zf.namelist()
    required = (
        "xl/metadata.xml",
        "xl/richData/rdrichvalue.xml",
        "xl/richData/rdrichvaluestructure.xml",
        "xl/richData/richValueRel.xml",
    )
    if not all(p in names for p in required):
        return {}

    meta_root = read_xml(zf, "xl/metadata.xml")

    type_names = {}
    for i, mt in enumerate(meta_root.findall(f"{qn('main', 'metadataTypes')}/{qn('main', 'metadataType')}"), start=1):
        type_names[i] = mt.get("name")

    future_lists = {}  # metadataType名 -> [bkごとの rvb i の値]
    for fm in meta_root.findall(qn("main", "futureMetadata")):
        idx_list = []
        for bk in fm.findall(qn("main", "bk")):
            rvb = bk.find(f".//{qn('xlrd', 'rvb')}")
            idx_list.append(int(rvb.get("i")) if rvb is not None else None)
        future_lists[fm.get("name")] = idx_list

    vm_to_rv = {}  # vm(1始まり) -> rdrichvalue.xml上のインデックス
    value_metadata = meta_root.find(qn("main", "valueMetadata"))
    if value_metadata is not None:
        for vm_pos, bk in enumerate(value_metadata.findall(qn("main", "bk")), start=1):
            rc = bk.find(qn("main", "rc"))
            if rc is None:
                continue
            idx_list = future_lists.get(type_names.get(int(rc.get("t"))))
            v = int(rc.get("v"))
            if idx_list is not None and 0 <= v < len(idx_list) and idx_list[v] is not None:
                vm_to_rv[vm_pos] = idx_list[v]

    if not vm_to_rv:
        return {}

    # 構造インデックス -> 画像を持つ構造(_localImage)かどうか
    struct_root = read_xml(zf, "xl/richData/rdrichvaluestructure.xml")
    local_image_structs = set()
    for s_idx, s in enumerate(struct_root.findall(qn("xlrd", "s"))):
        keys = s.findall(qn("xlrd", "k"))
        if keys and keys[0].get("n") == "_rvRel:LocalImageIdentifier":
            local_image_structs.add(s_idx)

    # rv_index -> LocalImageIdentifier(richValueRel内の0始まりインデックス)
    rv_root = read_xml(zf, "xl/richData/rdrichvalue.xml")
    rv_to_local_img = {}
    for rv_idx, rv in enumerate(rv_root.findall(qn("xlrd", "rv"))):
        if int(rv.get("s")) in local_image_structs:
            vs = rv.findall(qn("xlrd", "v"))
            if vs and vs[0].text is not None:
                rv_to_local_img[rv_idx] = int(vs[0].text)

    # richValueRel.xml: 出現順 = LocalImageIdentifierの並び
    rel_root = read_xml(zf, "xl/richData/richValueRel.xml")
    rel_ids = [rel.get(qn("r", "id")) for rel in rel_root.findall(qn("rvrel", "rel"))]

    rel_rels = read_rels(zf, "xl/richData/_rels/richValueRel.xml.rels")

    vm_to_media = {}
    for vm_pos, rv_idx in vm_to_rv.items():
        local_img_id = rv_to_local_img.get(rv_idx)
        if local_img_id is None or not (0 <= local_img_id < len(rel_ids)):
            continue
        target = rel_rels.get(rel_ids[local_img_id])
        if not target:
            continue
        vm_to_media[vm_pos] = resolve_target("xl/richData/richValueRel.xml", target)
    return vm_to_media


def find_vm_cells(zf: zipfile.ZipFile, sheet_path: str) -> dict:
    """シートXML中の vm属性付きセルを {vm: セル位置文字列} で返す"""
    root = read_xml(zf, sheet_path)
    cells = {}
    for c in root.iter(qn("main", "c")):
        vm = c.get("vm")
        cell_ref = c.get("r")
        if vm is not None and cell_ref:
            cells[int(vm)] = cell_ref
    return cells


# ---------------------------------------------------------------
# 画像収集の統合処理
# ---------------------------------------------------------------

def collect_image_records(xlsx_path: Path, wb: Workbook) -> list:
    """挿入方式に関わらず全画像を収集し、
    [{'sheet': シート名またはNone, 'bounds': (row1,col1,row2,col2)またはNone,
      'media_path': str, 'data': bytes, 'ext': str}, ...] を返す。
    どの方式にも紐づかない画像(xl/media直下に残っているもの)も、
    位置不明として取り漏らさずに末尾へ追加する。"""
    with zipfile.ZipFile(xlsx_path) as zf:
        names = set(zf.namelist())
        sheet_paths = build_sheet_paths(zf)
        vm_to_media = build_vm_to_media(zf)

        used_media = set()
        records = []

        for ws in wb.worksheets:
            sheet_path = sheet_paths.get(ws.title)
            if not sheet_path or sheet_path not in names:
                continue

            for bounds, media_path in extract_drawing_images(zf, sheet_path):
                if media_path not in names or media_path in used_media:
                    continue
                used_media.add(media_path)
                records.append({"sheet": ws.title, "bounds": bounds, "media_path": media_path})

            if vm_to_media:
                for vm, cell_ref in sorted(find_vm_cells(zf, sheet_path).items()):
                    media_path = vm_to_media.get(vm)
                    if not media_path or media_path not in names or media_path in used_media:
                        continue
                    used_media.add(media_path)
                    col_str = re.match(r"[A-Z]+", cell_ref).group()
                    row_num = int(re.search(r"\d+", cell_ref).group())
                    col_num = column_index_from_string(col_str)
                    records.append({
                        "sheet": ws.title,
                        "bounds": (row_num, col_num, row_num, col_num),
                        "media_path": media_path,
                    })

        # どちらの方式にも紐づかなかった画像(未知の挿入方式・孤立画像)を回収
        for media_path in sorted(names):
            if media_path.startswith("xl/media/") and media_path not in used_media:
                records.append({"sheet": None, "bounds": None, "media_path": media_path})

        for rec in records:
            data = zf.read(rec["media_path"])
            rec["data"] = data
            rec["ext"] = guess_ext(rec["media_path"], data)

    return records


def collect_nearby_text(ws, row1: int, col1: int, row2: int, col2: int) -> str:
    """画像の占有範囲(row1:row2, col1:col2)の周辺から非空セルを探索し、連結して返す
    (最大TEXT_MAX_LEN字)。エラー値セル(RichData画像自身が占めるセルなど、実データを
    持たないセル)と数式セルは除外する。

    数式セルは load_workbook(data_only=False) では計算結果ではなく数式文字列
    (例 "=ROW()-3")そのものが cell.value に入る。これを周辺テキストに含めてしまうと、
    "="始まりの文字列としてindex.xlsx側で数式と誤認識される(後述)ため、除外する。

    優先順位は「同じ行を最優先し、次に近い行を拾う」(行差 dr を列差 dc より優先してソート)。
    設計書のような台帳形式のシートでは1行が1レコードであり、同じ行の他列(例:名称・番号
    などの識別情報)が最も関連性が高い。行差と列差を均等に扱うと、隣接する別レコードの
    値が同じ優先度で混ざり込み、TEXT_MAX_LEN字の中で肝心の同一行の情報が埋もれてしまう。"""
    candidates = []
    r_start = max(1, row1 - SEARCH_ROWS)
    r_end = min(ws.max_row, row2 + SEARCH_ROWS)
    c_start = max(1, col1 - SEARCH_COLS)
    c_end = min(ws.max_column, col2 + SEARCH_COLS)

    for r in range(r_start, r_end + 1):
        for c in range(c_start, c_end + 1):
            cell = ws.cell(row=r, column=c)
            if cell.data_type in ("e", "f"):  # エラー値・数式(未計算のため文字列として無意味)は無視
                continue
            val = cell.value
            if val is None:
                continue
            text = str(val).strip()
            if not text:
                continue
            dr = max(row1 - r, 0, r - row2)  # 画像範囲からの行差(範囲内なら0)
            dc = max(col1 - c, 0, c - col2)  # 画像範囲からの列差(範囲内なら0)
            candidates.append((dr, dc, r, c, text))

    candidates.sort(key=lambda x: (x[0], x[1], x[2], x[3]))

    parts, total = [], 0
    for _, _, _, _, text in candidates:
        if total >= TEXT_MAX_LEN:
            break
        parts.append(text)
        total += len(text) + 1
    joined = " / ".join(parts)
    return joined[:TEXT_MAX_LEN]


def extract(xlsx_path: Path, out_dir: Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)

    keep_vba = xlsx_path.suffix.lower() == ".xlsm"
    wb = load_workbook(xlsx_path, keep_vba=keep_vba)

    image_records = collect_image_records(xlsx_path, wb)
    total = len(image_records)
    if total == 0:
        print("画像が見つかりませんでした。")
        return
    pad = max(2, len(str(total)))

    records = []
    seq = 0
    floating_per_sheet = {}
    for rec in image_records:
        seq += 1
        sheet_title = rec["sheet"]
        bounds = rec["bounds"]

        if sheet_title is None:
            sheet_label = "不明"
            floating_per_sheet["不明"] = floating_per_sheet.get("不明", 0) + 1
            cell_ref = f"位置不明{floating_per_sheet['不明']}"
            nearby = ""
        elif bounds is None:
            sheet_label = sanitize(sheet_title)
            floating_per_sheet[sheet_title] = floating_per_sheet.get(sheet_title, 0) + 1
            cell_ref = f"位置不明{floating_per_sheet[sheet_title]}"
            nearby = ""
        else:
            row1, col1, row2, col2 = bounds
            sheet_label = sanitize(sheet_title)
            cell_ref = f"{get_column_letter(col1)}{row1}"
            nearby = collect_nearby_text(wb[sheet_title], row1, col1, row2, col2)

        filename = f"{str(seq).zfill(pad)}_{sheet_label}_{cell_ref}.{rec['ext']}"
        (out_dir / filename).write_bytes(rec["data"])

        records.append((str(seq).zfill(pad), sheet_title if sheet_title is not None else "(不明)", cell_ref, nearby))
        print(f"  抽出: {filename}")

    # --- index.xlsx の作成 ---
    idx = Workbook()
    ws_idx = idx.active
    ws_idx.title = "画像一覧"

    headers = ["連番", "シート名", "セル位置", "周辺テキスト"]
    header_font = Font(name="Arial", bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4472C4")
    body_font = Font(name="Arial")

    for c, h in enumerate(headers, 1):
        cell = ws_idx.cell(row=1, column=c, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    for r, rec in enumerate(records, 2):
        for c, val in enumerate(rec, 1):
            # 空文字列をそのまま書き込むとopenpyxlが <c t="inlineStr"></c>(is要素なし)を
            # 生成し、OOXML仕様違反でExcelが「修復が必要」と判定する。Noneにして回避する。
            cell = ws_idx.cell(row=r, column=c, value=val if val != "" else None)
            if cell.data_type == "f":
                # 周辺テキストが偶然 "=" "+" "-" "@" などで始まると、openpyxlが数式と
                # 誤認識して <f>タグ で書き出してしまう(不正な数式としてExcelが破損と判定
                # し、開いた際に内容が失われる)。値はそのまま、種別だけ文字列に戻して回避する。
                cell.data_type = "s"
            cell.font = body_font
            if c == 4:
                cell.alignment = Alignment(wrap_text=True, vertical="top")

    ws_idx.column_dimensions["A"].width = 8
    ws_idx.column_dimensions["B"].width = 20
    ws_idx.column_dimensions["C"].width = 12
    ws_idx.column_dimensions["D"].width = 80
    ws_idx.freeze_panes = "A2"

    idx_path = out_dir / "index.xlsx"
    idx.save(idx_path)
    print(f"\n完了: 画像 {total} 件を抽出し、{idx_path} を作成しました。")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("使い方: python extract_excel_images.py 対象ファイル.xlsx [出力先フォルダ]")
        sys.exit(1)
    src = Path(sys.argv[1])
    if not src.exists():
        print(f"ファイルが見つかりません: {src}")
        sys.exit(1)
    dst = Path(sys.argv[2]) if len(sys.argv) >= 3 else src.parent / "extracted_images"
    extract(src, dst)
